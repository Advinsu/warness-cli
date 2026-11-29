"""Word (.docx) extraction (with embedded figures) & executive document composition."""
import base64
import io
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, List

from PIL import Image, ImageOps

try:
    import docx  # type: ignore
except ImportError:
    docx = None


def inspect_or_extract_docx_images(docx_path: str, extract_images: bool = False) -> List[Dict[str, Any]]:
    media_items: List[Dict[str, Any]] = []
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            names = sorted(n for n in zf.namelist() if n.startswith("word/media/"))
            for idx, member in enumerate(names, 1):
                raw = zf.read(member)
                try:
                    with Image.open(io.BytesIO(raw)) as im:
                        # 纠正拍照图 EXIF 方向标签，避免提取后的配图横向倒置
                        im = ImageOps.exif_transpose(im)
                        w, h = im.size
                        # 过滤过小素材（通常是页眉小徽标、分隔线或装饰图标），只保留实质插图
                        if w < 140 or h < 100:
                            continue
                        entry: Dict[str, Any] = {
                            "index": idx,
                            "member": member,
                            "filename": os.path.basename(member),
                            "width": w,
                            "height": h,
                        }
                        if extract_images:
                            buf = io.BytesIO()
                            # 统一转 RGB PNG，规避 CMYK/WebP/WMF 等格式在下游幻灯片或浏览器中渲染异常
                            im.convert("RGB").save(buf, format="PNG")
                            entry["contentBase64"] = base64.b64encode(buf.getvalue()).decode("ascii")
                        media_items.append(entry)
                except Exception:
                    continue
    except Exception:
        pass
    return media_items


def handle_word_extract(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    keywords = [str(k).strip() for k in (params.get("keywords") or []) if str(k).strip()]
    paragraphs: List[Dict[str, Any]] = []
    tables: List[Dict[str, Any]] = []

    if docx is not None:
        document = docx.Document(path)
        for idx, para in enumerate(document.paragraphs, start=1):
            text = para.text.strip()
            if text:
                paragraphs.append({"index": idx, "anchor": f"p{idx}", "style": para.style.name if para.style else "", "text": text})
        for t_idx, table in enumerate(document.tables, start=1):
            tables.append({"index": t_idx, "anchor": f"t{t_idx}", "rows": [[cell.text.strip() for cell in row.cells] for row in table.rows]})
    else:
        # 缺少 python-docx 时降级直读 OOXML 正文；{*} 通配忽略不同 Word 版本的命名空间前缀
        with zipfile.ZipFile(path, "r") as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
        for idx, p_el in enumerate(root.findall(".//{*}body/{*}p"), start=1):
            text = "".join(t.text or "" for t in p_el.findall(".//{*}t")).strip()
            if text:
                p_style = p_el.find(".//{*}pStyle")
                style = p_style.attrib.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "") if p_style is not None else ""
                paragraphs.append({"index": idx, "anchor": f"p{idx}", "style": style, "text": text})
        for t_idx, tbl_el in enumerate(root.findall(".//{*}body/{*}tbl"), start=1):
            tables.append({
                "index": t_idx,
                "anchor": f"t{t_idx}",
                "rows": [["".join(t.text or "" for t in tc.findall(".//{*}t")).strip() for tc in tr.findall("{*}tc")] for tr in tbl_el.findall("{*}tr")],
            })

    embedded_images = inspect_or_extract_docx_images(path, extract_images=bool(params.get("extractImages")))
    matched = [p for p in paragraphs if any(kw.lower() in p["text"].lower() for kw in keywords)] if keywords else paragraphs
    return {
        "file": os.path.basename(path),
        "paragraphCount": len(paragraphs),
        "tableCount": len(tables),
        "embeddedImageCount": len(embedded_images),
        "embeddedImages": embedded_images[:20],
        "matchedParagraphs": matched[:200],
        "tables": tables[:20],
    }


def handle_word_compose(params: Dict[str, Any]) -> Dict[str, Any]:
    """Compose a formal, styled executive Word (.docx) report with headings, tables, figures, and lineage."""
    if docx is None:
        raise RuntimeError("python-docx is required for word.compose")
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor as DocxRGB

    from common.utils import blend, hex_to_rgb

    accent_hex = str(params.get("accent") or "0F3D75").upper().lstrip("#")
    ar, ag, ab = hex_to_rgb(accent_hex)
    accent_rgb = DocxRGB(ar, ag, ab)
    ink_rgb = DocxRGB(0x1E, 0x29, 0x3B)
    muted_rgb = DocxRGB(0x64, 0x74, 0x8B)
    zebra_hex = blend(accent_hex, "FFFFFF", 0.94)

    doc = docx.Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.95)
        sec.right_margin = Inches(0.95)

    def _set_run_font(run, pt_sz: float, color_rgb=ink_rgb, bold=False, font_name="微软雅黑"):
        run.font.size = Pt(pt_sz)
        run.font.bold = bold
        run.font.color.rgb = color_rgb
        run.font.name = font_name
        # OOXML 将西文与东亚字体分槽存储，仅设 run.font.name 时中文会回退宋体，必须补写 w:eastAsia
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:eastAsia"), font_name)

    def _shade_cell(cell, fill_hex: str):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_hex)
        tcPr.append(shd)

    # Title Block
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_after = Pt(4)
    r_ttl = p_title.add_run(params["title"])
    _set_run_font(r_ttl, 20.0, accent_rgb, bold=True)

    if params.get("subtitle"):
        p_sub = doc.add_paragraph()
        p_sub.paragraph_format.space_after = Pt(12)
        r_sub = p_sub.add_run(params["subtitle"])
        _set_run_font(r_sub, 10.5, muted_rgb, bold=False)

    # Sections
    sections = params.get("sections") or []
    for s_idx, sec_spec in enumerate(sections, 1):
        p_h = doc.add_paragraph()
        p_h.paragraph_format.space_before = Pt(12)
        p_h.paragraph_format.space_after = Pt(6)
        r_h = p_h.add_run(f"{s_idx}. {sec_spec['heading']}" if not re.match(r"^[0-9一二三四五六七八九十]+[\.\、\s]", sec_spec["heading"]) else sec_spec["heading"])
        _set_run_font(r_h, 13.5, accent_rgb, bold=True)

        if sec_spec.get("callout"):
            tbl_c = doc.add_table(rows=1, cols=1)
            tbl_c.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell_c = tbl_c.cell(0, 0)
            _shade_cell(cell_c, zebra_hex)
            p_c = cell_c.paragraphs[0]
            p_c.paragraph_format.space_before = Pt(4)
            p_c.paragraph_format.space_after = Pt(4)
            r_c = p_c.add_run(sec_spec["callout"])
            _set_run_font(r_c, 10.2, ink_rgb, bold=True)

        for raw_ln in str(sec_spec.get("body") or "").split("\n"):
            ln = raw_ln.strip()
            if not ln:
                continue
            p_b = doc.add_paragraph()
            p_b.paragraph_format.line_spacing = 1.35
            p_b.paragraph_format.space_after = Pt(4)
            clean_b = re.sub(r"^[-*•]\s*", "•  ", ln)
            # 自动识别“短标题：正文”行内结构并加粗引导词，提高长段报告的可扫读性
            m_lead = re.match(r"^((?:•\s*)?[^：:]{1,16}[：:])(.*)$", clean_b)
            if m_lead:
                r1 = p_b.add_run(m_lead.group(1))
                _set_run_font(r1, 10.5, ink_rgb, bold=True)
                r2 = p_b.add_run(m_lead.group(2))
                _set_run_font(r2, 10.5, ink_rgb, bold=False)
            else:
                r1 = p_b.add_run(clean_b)
                _set_run_font(r1, 10.5, ink_rgb, bold=False)

        if sec_spec.get("table"):
            t_data = sec_spec["table"]
            headers = t_data["headers"]
            t_rows = t_data["rows"]
            tbl = doc.add_table(rows=len(t_rows) + 1, cols=len(headers))
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            for c_i, h_val in enumerate(headers):
                cell = tbl.cell(0, c_i)
                _shade_cell(cell, accent_hex)
                p_cell = cell.paragraphs[0]
                p_cell.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_cell = p_cell.add_run(str(h_val))
                _set_run_font(r_cell, 9.8, DocxRGB(255, 255, 255), bold=True)
            for r_i, row_vals in enumerate(t_rows):
                for c_i, c_val in enumerate(row_vals[: len(headers)]):
                    cell = tbl.cell(r_i + 1, c_i)
                    if r_i % 2 == 1:
                        _shade_cell(cell, zebra_hex)
                    p_cell = cell.paragraphs[0]
                    p_cell.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_i == 0 else WD_ALIGN_PARAGRAPH.LEFT
                    r_cell = p_cell.add_run(str(c_val))
                    _set_run_font(r_cell, 9.5, ink_rgb, bold=(c_i == 0))

        if sec_spec.get("imagePath") and os.path.isfile(sec_spec["imagePath"]):
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.add_run().add_picture(sec_spec["imagePath"], width=Inches(5.6))
            if sec_spec.get("imageCaption"):
                p_cap = doc.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_cap.paragraph_format.space_after = Pt(8)
                r_cap = p_cap.add_run(sec_spec["imageCaption"])
                _set_run_font(r_cap, 9.0, muted_rgb)

    if params.get("lineageLines"):
        p_lin_h = doc.add_paragraph()
        p_lin_h.paragraph_format.space_before = Pt(14)
        r_lh = p_lin_h.add_run("附录：数据血缘与计算口径追溯")
        _set_run_font(r_lh, 11.5, muted_rgb, bold=True)
        for l_line in params["lineageLines"]:
            p_l = doc.add_paragraph()
            p_l.paragraph_format.space_after = Pt(2)
            r_l = p_l.add_run(l_line)
            _set_run_font(r_l, 9.0, muted_rgb)

    out = io.BytesIO()
    doc.save(out)
    return {
        "sectionCount": len(sections),
        "contentBase64": base64.b64encode(out.getvalue()).decode("ascii"),
        "mimeType": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }
