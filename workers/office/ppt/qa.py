"""Deterministic geometric, typographic, structural, and rendered-PDF regression checks for PowerPoint decks."""
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from typing import Any, Dict, List
import xml.etree.ElementTree as ET

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from common.utils import find_soffice, visual_em


def _textbox_metrics_pt(shape) -> Dict[str, float]:
    tf = shape.text_frame
    ml, mr = (tf.margin_left or 0) / 12700.0, (tf.margin_right or 0) / 12700.0
    mt, mb = (tf.margin_top or 0) / 12700.0, (tf.margin_bottom or 0) / 12700.0
    w_pt = max(12.0, (shape.width / 12700.0) - ml - mr)
    total_h, max_pt, para_count, first_para_em, first_para_text = mt + mb, 0.0, 0, 0.0, ""

    for idx, para in enumerate(tf.paragraphs):
        txt = para.text or ""
        if not txt.strip():
            continue
        para_count += 1
        pts = [r.font.size.pt for r in para.runs if r.font.size is not None]
        pt = max(pts) if pts else 11.0
        max_pt = max(max_pt, pt)
        em = visual_em(txt.strip())
        if idx == 0:
            first_para_em, first_para_text = em, txt.strip()
        lines = max(1, math.ceil((em * pt) / max(w_pt, pt)))
        ls = float(para.line_spacing) if isinstance(para.line_spacing, (int, float)) and para.line_spacing < 5 else 1.24
        sp_after = para.space_after.pt if para.space_after is not None else 0.0
        total_h += lines * pt * ls + sp_after

    return {"widthPt": w_pt, "heightPt": total_h, "maxFontPt": max_pt, "paraCount": para_count, "firstParaEm": first_para_em, "firstParaText": first_para_text}


def analyze_presentation(prs: Any) -> List[Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    slide_w, slide_h = float(prs.slide_width), float(prs.slide_height)
    toc_total_chapters: List[int] = []
    toc_active_chapters = set()
    takeaway_bar_slides, content_slide_count = 0, 0

    for s_idx, slide in enumerate(prs.slides, start=1):
        annotations, target_rings = [], 0
        pictures_boxes, toc_nums, toc_highlight_boxes, container_boxes, text_boxes = [], [], [], [], []

        for sh_idx, shape in enumerate(slide.shapes):
            lx, ty = shape.left / slide_w, shape.top / slide_h
            rx, by = (shape.left + shape.width) / slide_w, (shape.top + shape.height) / slide_h
            wf, hf = rx - lx, by - ty

            # 允许微小的亚毫米级舍入/描边外扩容差（1 pt = 12700 EMU），只拦截真正的出界元素
            if shape.left < -10000 or shape.top < -10000 or (shape.left + shape.width) > slide_w + 50000 or (shape.top + shape.height) > slide_h + 50000:
                issues.append({"slideNumber": s_idx, "shapeIndex": sh_idx, "kind": "OUT_OF_BOUNDS", "message": f"第 {s_idx} 页元素 {shape.name} 超出页面边界"})
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pictures_boxes.append((lx, ty, rx, by))
            if shape.name == "Canvas takeaway":
                takeaway_bar_slides += 1
            if shape.name == "Canvas rule" and ty < 0.14 and wf > 0.70:
                content_slide_count += 1
            if shape.name.startswith("Image target ring "):
                target_rings += 1
            elif shape.name.startswith("Image annotation "):
                annotations.append((lx + wf / 2, ty + hf / 2, max(wf, hf)))

            if shape.has_text_frame and shape.text_frame.text.strip():
                txt = shape.text_frame.text.strip()
                text_boxes.append((lx, ty, rx, by, shape, txt))
                if re.fullmatch(r"0[1-9]", txt) and 0.35 < lx < 0.52 and wf < 0.12 and _textbox_metrics_pt(shape)["maxFontPt"] >= 18.0:
                    toc_nums.append((int(txt), ty + hf / 2))
            else:
                if 0.35 <= lx <= 0.42 and 0.45 <= wf <= 0.60 and 0.08 <= hf <= 0.18:
                    toc_highlight_boxes.append((ty, by))
                if 0.12 <= wf <= 0.90 and 0.14 <= hf <= 0.80 and shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and not shape.name.startswith("Canvas "):
                    container_boxes.append((lx, ty, rx, by, shape))

        if annotations:
            for i, (ax, ay, ad) in enumerate(annotations):
                if any(math.hypot(ax - bx, ay - by_c) < 1.30 * max(ad, bd) for bx, by_c, bd in annotations[:i]):
                    issues.append({"slideNumber": s_idx, "kind": "MARKER_CROWDING", "message": f"第 {s_idx} 页图片标注点间距过近产生遮挡重叠，请减少打点或取消 imageMarkers"})
                    break
            if len(annotations) >= 3 and pictures_boxes:
                px1, py1, px2, py2 = pictures_boxes[0]
                xs, ys = [a[0] for a in annotations], [a[1] for a in annotations]
                if ((max(xs) - min(xs) + 0.02) * (max(ys) - min(ys) + 0.02)) / max(0.01, (px2 - px1) * (py2 - py1)) < 0.10:
                    issues.append({"slideNumber": s_idx, "kind": "MARKER_CLUSTER_OCCLUSION", "message": f"第 {s_idx} 页多个标注点挤在截图极小区域内遮挡画面，请移除 imageMarkers 或先用 crop 局部放大"})
            if target_rings == 0:
                issues.append({"slideNumber": s_idx, "kind": "OPAQUE_MARKER_OCCLUSION", "message": f"第 {s_idx} 页使用了实心圆中心打点，请改用镂空靶环或取消打点"})

        # 检测单行大标题是否略超框宽（101%–118%）：渲染后末尾 1–2 字会孤立折到第二行，破坏视觉节奏
        for lx, ty, rx, by, sh, txt in text_boxes:
            if ty > 0.70 or "\n" in txt:
                continue
            m = _textbox_metrics_pt(sh)
            if m["maxFontPt"] >= 17.5 and m["paraCount"] == 1:
                line_ratio = (m["firstParaEm"] * m["maxFontPt"]) / max(m["widthPt"], 1.0)
                if 1.01 < line_ratio <= 1.18 and len(txt) >= 10:
                    issues.append({"slideNumber": s_idx, "kind": "ORPHAN_HEADLINE_WRAP", "text": txt[:40], "message": f"第 {s_idx} 页标题宽度略超单行导致末尾 1–2 字孤字换行（“{txt}”），请精简标题字数"})

        sparse_reported, overflow_reported = False, False
        for cx1, cy1, cx2, cy2, c_sh in container_boxes:
            c_w, c_h = cx2 - cx1, cy2 - cy1
            c_h_pt = (c_h * slide_h) / 12700.0
            child_tbs = [(tlx, tty, trx, tby, tsh) for tlx, tty, trx, tby, tsh, _ in text_boxes if tlx >= cx1 - 0.006 and trx <= cx2 + 0.012 and tty >= cy1 - 0.004 and tty < cy2 - 0.01]
            if not child_tbs:
                continue
            max_reach_pt = 0.0
            for tlx, tty, trx, tby, tsh in child_tbs:
                tm = _textbox_metrics_pt(tsh)
                max_reach_pt = max(max_reach_pt, ((tty - cy1) * slide_h) / 12700.0 + tm["heightPt"])
                if not overflow_reported and tm["heightPt"] > ((cy2 - tty) * slide_h) / 12700.0 - 1.5:
                    overflow_reported = True
                    issues.append({"slideNumber": s_idx, "shape": c_sh.name, "kind": "CARD_TEXT_OVERFLOW", "message": f"第 {s_idx} 页卡片文字高度超出卡片下边框，请精简该卡片正文词句"})
            # 窄高卡片（高度 ≥50% 且宽度 ≤45%）若文字只占上半截，下半截大片空洞会显版面失衡
            if not sparse_reported and c_h >= 0.50 and c_w <= 0.45:
                fill_ratio = max_reach_pt / max(c_h_pt, 1.0)
                if fill_ratio < (0.48 if c_h >= 0.60 else 0.36):
                    sparse_reported = True
                    issues.append({"slideNumber": s_idx, "shape": c_sh.name, "kind": "SPARSE_CARD_LAYOUT", "message": f"第 {s_idx} 页高卡片内容仅占卡片高度 {int(fill_ratio * 100)}%（下半截大片空白），请补充具体要点或改用更紧凑版式"})

        if len(toc_nums) >= 2:
            nums_sorted = sorted(n for n, _ in toc_nums)
            if nums_sorted == list(range(1, len(nums_sorted) + 1)):
                toc_total_chapters.append(len(nums_sorted))
                for num_val, num_cy in toc_nums:
                    if any(hy1 - 0.01 <= num_cy <= hy2 + 0.01 for hy1, hy2 in toc_highlight_boxes):
                        toc_active_chapters.add(num_val)

    if content_slide_count >= 6 and takeaway_bar_slides > max(3, int(content_slide_count * 0.45)):
        issues.append({"kind": "TAKEAWAY_BAR_OVERUSE", "count": takeaway_bar_slides, "message": f"全稿 {content_slide_count} 页正文中多达 {takeaway_bar_slides} 页重复堆砌底部 takeaway 横条导致版式单调，请仅在关键切换页保留，其余改为 summaryCard 或融入卡片"})
    if len(toc_total_chapters) >= 2:
        expected = max(toc_total_chapters)
        missing_ch = [ch for ch in range(1, expected + 1) if ch not in toc_active_chapters]
        if missing_ch:
            issues.append({"kind": "SECTION_TOC_INCOMPLETE", "expectedChapters": expected, "missingChapters": missing_ch, "message": f"总目录定义了 {expected} 个章节，但正文中缺少第 {'、'.join(f'{c:02d}' for c in missing_ch)} 章的 section_toc 章节过渡页"})
    return issues


def _rendered_pages(pdf: str):
    try:
        import pymupdf
        with pymupdf.open(pdf) as doc:
            pages = []
            for page in doc:
                recs, full_text = [], []
                for block in page.get_text("dict")["blocks"]:
                    vis = []
                    for line in block.get("lines", []):
                        txt = "".join(span["text"] for span in line.get("spans", []))
                        if txt.strip():
                            vis.append((line["bbox"], txt.strip(), max((float(s.get("size", 0)) for s in line.get("spans", [])), default=0.0)))
                            full_text.append(txt)
                    for idx, (bbox, ltxt, lsz) in enumerate(vis):
                        recs.append({"bbox": bbox, "text": ltxt, "size": lsz, "isBlockTail": (idx == len(vis) - 1 and len(vis) >= 2)})
                pages.append(("".join(full_text), recs, (float(page.rect.width), float(page.rect.height))))
            return pages
    except ImportError:
        pass
    extractor = shutil.which("pdftotext")
    if extractor:
        res = subprocess.run([extractor, "-bbox-layout", pdf, "-"], capture_output=True, timeout=45)
        if res.returncode == 0:
            out = []
            for page in ET.fromstring(res.stdout).findall(".//{*}page"):
                pw, ph = float(page.attrib.get("width", 720)), float(page.attrib.get("height", 405))
                recs, words_all = [], []
                for line in page.findall(".//{*}line"):
                    wtxt = "".join((w.text or "") for w in line.findall(".//{*}word")).strip()
                    if wtxt:
                        words_all.append(wtxt)
                        recs.append({"bbox": tuple(float(line.attrib[k]) for k in ("xMin", "yMin", "xMax", "yMax")), "text": wtxt, "size": 12.0, "isBlockTail": False})
                out.append(("".join(words_all), recs, (pw, ph)))
            return out
    return None


def _review_rendered_text(pdf: str, prs: Any, issues: list) -> str:
    pages = _rendered_pages(pdf) if prs is not None else None
    if pages is None:
        return "unverified"
    before = len(issues)
    if len(pages) != len(prs.slides):
        issues.append({"kind": "RENDER_PAGE_COUNT"})
    for number, (page, slide) in enumerate(zip(pages, prs.slides), 1):
        text, line_records, _ = page
        boxes = [r["bbox"] for r in line_records]
        # 用实际渲染出的 PDF 文本与行 bbox 交叉复核：先查段落漏字/被裁，再查不同行 bbox 重叠压字
        normalize = lambda v: "".join(ch for ch in v if not ch.isspace() and ch not in "→←↔—")
        visible = normalize(text)
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    expected = normalize(paragraph.text)
                    if expected and expected not in visible:
                        issues.append({"kind": "RENDER_TEXT_MISSING", "slideNumber": number, "shape": shape.name})
                        break
        for i, (l, t, r, b) in enumerate(boxes):
            for x1, y1, x2, y2 in boxes[:i]:
                if min(r, x2) - max(l, x1) > 1 and min(b, y2) - max(t, y1) > 0.5 * min(b - t, y2 - y1):
                    issues.append({"kind": "RENDER_TEXT_OVERLAP", "slideNumber": number, "message": f"第 {number} 页存在文字重叠"})
                    break
    return "passed" if len(issues) == before else "failed"


def handle_verify_ppt(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    prs = Presentation(path)
    issues: List[Dict[str, Any]] = analyze_presentation(prs)
    structure_failed = bool(issues)
    rendered_pdf, visual = False, "unverified"
    soffice = find_soffice()
    if soffice and params.get("renderPdf", True):
        with tempfile.TemporaryDirectory() as tmpdir:
            # 独立 UserInstallation 临时目录隔离 LibreOffice 进程锁，避免并发 QA 时静默失败
            profile_uri = (Path(tmpdir) / "profile").as_uri()
            proc = subprocess.run([soffice, "-env:UserInstallation=" + profile_uri, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, path], capture_output=True, text=True, timeout=60)
            pdf = os.path.join(tmpdir, os.path.splitext(os.path.basename(path))[0] + ".pdf")
            rendered_pdf = proc.returncode == 0 and os.path.isfile(pdf) and os.path.getsize(pdf) > 0
            if rendered_pdf:
                visual = _review_rendered_text(pdf, prs, issues)
            else:
                issues.append({"kind": "RENDER_FAILED", "message": proc.stderr.strip() or "LibreOffice 渲染失败"})

    passed = (visual in ("passed", "unverified")) and rendered_pdf and not issues
    return {
        "passed": passed,
        "status": "failed" if issues else ("passed" if passed else "unverified"),
        "checks": {
            "structure": "failed" if structure_failed else "passed",
            "render": "passed" if rendered_pdf else ("failed" if any(i["kind"] == "RENDER_FAILED" for i in issues) else "unverified"),
            "renderedTextReview": visual,
            "humanVisualReview": "unverified",
        },
        "renderedPdf": rendered_pdf,
        "issues": issues,
    }
