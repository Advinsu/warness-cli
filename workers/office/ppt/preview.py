"""Template inspection, legacy template editing, and LibreOffice/PyMuPDF slide preview rendering."""
import base64
import io
import os
from pathlib import Path
import subprocess
import tempfile
from typing import Any, Dict, List

from PIL import Image, ImageDraw
from pptx import Presentation

from common.utils import find_soffice
from ppt.theme_dna import extract_template_dna


def _infer_slide_role(s_idx: int, total_slides: int, layout_name: str, texts: List[str]) -> str:
    joined = " ".join(texts)
    lname = (layout_name or "").lower()
    if s_idx == 1 or "标题幻灯片" in lname or "title slide" in lname:
        return "cover"
    if "目录" in joined or "CONTENTS" in joined.upper() or ("01" in joined and "02" in joined and len(texts) <= 12):
        return "section_toc"
    if s_idx == total_slides and (not texts or any(k in joined for k in ("感谢", "谢谢", "THANK", "Q&A"))):
        return "closing"
    return "content"


def handle_ppt_inspect_template(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    prs = Presentation(path)
    dna = extract_template_dna(prs, path)
    layouts = [
        {
            "index": idx,
            "name": layout.name,
            "placeholders": [{"idx": ph.placeholder_format.idx, "name": ph.name, "type": str(ph.placeholder_format.type)} for ph in layout.placeholders],
        }
        for idx, layout in enumerate(prs.slide_layouts)
    ]
    slides = []
    total = len(prs.slides)
    for s_idx, slide in enumerate(prs.slides, start=1):
        shapes, slide_texts = [], []
        for sh_idx, shape in enumerate(slide.shapes):
            text = shape.text_frame.text.strip() if shape.has_text_frame else None
            if text:
                slide_texts.append(text)
            shapes.append({"shapeIndex": sh_idx, "name": shape.name, "hasText": shape.has_text_frame, "hasTable": shape.has_table, "textPreview": text[:120] if text else None})
        slides.append({"slideNumber": s_idx, "layout": slide.slide_layout.name, "roleHint": _infer_slide_role(s_idx, total, slide.slide_layout.name, slide_texts), "shapes": shapes})
    return {"file": os.path.basename(path), "slideCount": len(slides), "detectedAccent": dna["detectedAccent"], "styleProfile": dna, "layouts": layouts, "slides": slides}


def handle_ppt_render(params: Dict[str, Any]) -> Dict[str, Any]:
    prs = Presentation(params["templatePath"])
    touched_slides: List[int] = []
    for edit in params.get("edits") or []:
        slide_num = int(edit["slideNumber"])
        if slide_num < 1 or slide_num > len(prs.slides):
            raise ValueError(f"slideNumber out of range: {slide_num}")
        slide = prs.slides[slide_num - 1]
        touched_slides.append(slide_num)
        if "title" in edit and slide.shapes.title is not None:
            slide.shapes.title.text = str(edit["title"])
        for rep in edit.get("shapeUpdates") or []:
            sh_idx, sh_name = rep.get("shapeIndex"), rep.get("shapeName")
            target = slide.shapes[int(sh_idx)] if (sh_idx is not None and 0 <= int(sh_idx) < len(slide.shapes)) else next((sh for sh in slide.shapes if sh.name == sh_name), None)
            if target is not None and target.has_text_frame:
                target.text_frame.text = str(rep.get("text", ""))
        for old_text, new_text in (edit.get("replaceText") or {}).items():
            for sh in slide.shapes:
                if sh.has_text_frame and old_text in sh.text_frame.text:
                    for para in sh.text_frame.paragraphs:
                        for run in para.runs:
                            if old_text in run.text:
                                run.text = run.text.replace(old_text, str(new_text))

    for spec in params.get("addSlides") or []:
        layout = prs.slide_layouts[min(int(spec.get("layoutIndex", 1)), len(prs.slide_layouts) - 1)]
        slide = prs.slides.add_slide(layout)
        touched_slides.append(len(prs.slides))
        if "title" in spec and slide.shapes.title is not None:
            slide.shapes.title.text = str(spec["title"])
        body_lines = spec.get("bullets") or []
        if body_lines and len(slide.placeholders) > 1 and slide.placeholders[1].has_text_frame:
            body = slide.placeholders[1]
            body.text_frame.text = str(body_lines[0])
            for line in body_lines[1:]:
                body.text_frame.add_paragraph().text = str(line)

    buf = io.BytesIO()
    prs.save(buf)
    return {"slideCount": len(prs.slides), "touchedSlides": sorted(set(touched_slides)), "contentBase64": base64.b64encode(buf.getvalue()).decode("ascii"), "mimeType": "application/vnd.openxmlformats-officedocument.presentationml.presentation"}


def _render_pptx_slides_via_soffice(pptx_path: Path, slide_numbers: List[int], directory: Path):
    # LibreOffice `--convert-to png` 对单个 .pptx 只导出第 1 页；
    # 无 PyMuPDF 走 PDF 光栅化路径时，需将目标页逐页拆成单页临时 .pptx 再批量转换
    base_prs = Presentation(str(pptx_path))
    total = len(base_prs.slides)
    if any(n < 1 or n > total for n in slide_numbers):
        raise ValueError(f"Slide out of bounds: the deck has {total} slides")
    unique_nums = sorted(set(slide_numbers))
    split_files = []
    for num in unique_nums:
        idx = num - 1
        p = Presentation(str(pptx_path))
        sld_id_lst = p.slides._sldIdLst
        for rm_i in range(total - 1, -1, -1):
            if rm_i != idx:
                p.part.drop_rel(sld_id_lst[rm_i].rId)
                del sld_id_lst[rm_i]
        fp = directory / f"_slice_{num:03d}.pptx"
        p.save(str(fp))
        split_files.append(str(fp))

    subprocess.run(
        [find_soffice() or "soffice", "-env:UserInstallation=" + (directory / "profile_png").as_uri(), "--headless", "--convert-to", "png", "--outdir", str(directory), *split_files],
        check=True, capture_output=True, timeout=max(90, len(unique_nums) * 8),
    )
    rendered = {}
    for num in unique_nums:
        with Image.open(directory / f"_slice_{num:03d}.png") as im:
            rendered[num] = im.convert("RGB")
    return total, rendered


def _encode_resized_png(img: Image.Image, target_w: int) -> str:
    w, h = img.size
    if w != target_w and w > 0:
        resample = getattr(getattr(Image, "Resampling", Image), "LANCZOS")
        img = img.resize((target_w, max(1, int(round(h * (target_w / float(w)))))), resample)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _build_contact_sheets(slide_images_by_num: Dict[int, Image.Image], total: int):
    sheets = []
    cols, thumb_w, label_h = 3, 520, 26
    first_im = slide_images_by_num[1]
    thumb_h = max(1, int(round(first_im.size[1] * (thumb_w / float(first_im.size[0])))))
    resample = getattr(getattr(Image, "Resampling", Image), "LANCZOS")
    for start in range(0, total, 12):
        batch = list(range(start + 1, min(total, start + 12) + 1))
        rows_n = (len(batch) + cols - 1) // cols
        canvas = Image.new("RGB", (cols * (thumb_w + 16) + 16, rows_n * (thumb_h + label_h + 14) + 16), "#F1F5F9")
        draw = ImageDraw.Draw(canvas)
        for idx, s_num in enumerate(batch):
            im = slide_images_by_num[s_num].resize((thumb_w, thumb_h), resample)
            gx, gy = 16 + (idx % cols) * (thumb_w + 16), 14 + (idx // cols) * (thumb_h + label_h + 14)
            canvas.paste(im, (gx, gy))
            draw.rectangle((gx, gy, gx + thumb_w, gy + thumb_h), outline="#CBD5E1", width=2)
            draw.text((gx + 6, gy + thumb_h + 4), f"Slide {s_num} / {total}", fill="#1E293B")
        out_buf = io.BytesIO()
        canvas.save(out_buf, format="PNG")
        sheets.append({"range": f"{batch[0]}-{batch[-1]}", "contentBase64": base64.b64encode(out_buf.getvalue()).decode("ascii"), "mimeType": "image/png"})
    return sheets


def preview_deck(params: Dict[str, Any]):
    path = Path(params["path"])
    with tempfile.TemporaryDirectory() as tmp:
        directory = Path(tmp)
        try:
            import pymupdf
            has_pymupdf = True
        except ModuleNotFoundError:
            pymupdf, has_pymupdf = None, False

        if has_pymupdf:
            # 独立 UserInstallation 目录隔离 LibreOffice 用户配置锁，防止并发预览/校验进程互锁失败
            subprocess.run([find_soffice() or "soffice", "-env:UserInstallation=" + (directory / "profile").as_uri(), "--headless", "--convert-to", "pdf", "--outdir", tmp, str(path)], check=True, capture_output=True, timeout=75)
            with pymupdf.open(directory / (path.stem + ".pdf")) as doc:
                total = len(doc)
                if params.get("contactSheet"):
                    all_imgs = {p_i + 1: Image.open(io.BytesIO(doc[p_i].get_pixmap(matrix=pymupdf.Matrix(1100 / doc[p_i].rect.width, 1100 / doc[p_i].rect.width)).tobytes("png"))).convert("RGB") for p_i in range(total)}
                    focus_nums = [n for n in (params.get("slideNumbers") or []) if 1 <= n <= total][:5]
                    return {"totalSlides": total, "sheets": _build_contact_sheets(all_imgs, total), "focusPages": [{"slideNumber": n, "contentBase64": _encode_resized_png(all_imgs[n], 1100), "mimeType": "image/png"} for n in focus_nums]}
                numbers = params.get("slideNumbers") or [params["slideNumber"]]
                if any(number < 1 or number > total for number in numbers):
                    raise ValueError(f"Slide out of bounds: the deck has {total} slides")
                results = [{"slideNumber": n, "contentBase64": base64.b64encode(doc[n - 1].get_pixmap(matrix=pymupdf.Matrix(1100 / doc[n - 1].rect.width, 1100 / doc[n - 1].rect.width)).tobytes("png")).decode("ascii"), "mimeType": "image/png"} for n in numbers]
                return results if "slideNumbers" in params else results[0]

        if params.get("contactSheet"):
            total_count = len(Presentation(str(path)).slides)
            total, rendered = _render_pptx_slides_via_soffice(path, list(range(1, total_count + 1)), directory)
            focus_nums = [n for n in (params.get("slideNumbers") or []) if 1 <= n <= total][:5]
            return {"totalSlides": total, "sheets": _build_contact_sheets(rendered, total), "focusPages": [{"slideNumber": n, "contentBase64": _encode_resized_png(rendered[n], 1100), "mimeType": "image/png"} for n in focus_nums]}

        numbers = params.get("slideNumbers") or [params["slideNumber"]]
        _, rendered = _render_pptx_slides_via_soffice(path, numbers, directory)
        results = [{"slideNumber": n, "contentBase64": _encode_resized_png(rendered[n], 1100), "mimeType": "image/png"} for n in numbers]
        return results if "slideNumbers" in params else results[0]
