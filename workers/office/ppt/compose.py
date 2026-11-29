"""Deck-level PowerPoint composition orchestrator: binds Template DNA, SlideCanvas, and layout renderers."""
import base64
import colorsys
from copy import deepcopy
import io
from pathlib import Path
from typing import Any, Dict, List

from pptx import Presentation
from pptx.oxml.ns import qn

from common.utils import blend, hex_to_rgb, luminance
from ppt.canvas import SlideCanvas
from ppt.layouts.data import render_chart, render_kpi, render_table
from ppt.layouts.framing import render_closing, render_cover, render_figure, render_section_toc, render_transition
from ppt.layouts.hero import render_diagram, render_showcase, render_timeline
from ppt.layouts.media import render_gallery, render_image
from ppt.layouts.structure import render_bento, render_flow, render_grid, render_split
from ppt.pictures import digest, pictures
from ppt.qa import analyze_presentation
from ppt.theme_dna import extract_template_dna


def _build_fallback_palette(accent_hex: str) -> List[str]:
    primary = accent_hex.upper().lstrip("#")
    r, g, b = hex_to_rgb(primary)
    h, s, _ = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
    deg = h * 360.0
    if s < 0.15:
        return [primary, "1D4ED8", "B45309", "0F766E"]
    if 175 <= deg <= 265:
        return [primary, "B45309", "0F766E", "334155"]
    if 85 < deg < 175:
        return [primary, "1E3A5F", "B45309", "334155"]
    return [primary, "1F4E79", "2E7D32", "B45309"]


def _detect_safe_bottom(reference, height: int) -> float:
    safe = 0.895
    for owner in (reference.slide_layout, reference.slide_layout.slide_master):
        for sh in owner.shapes:
            try:
                top_f, h_f = sh.top / height, sh.height / height
            except Exception:
                continue
            if 0.83 <= top_f <= 0.96 and h_f <= 0.18:
                safe = min(safe, max(0.825, top_f - 0.014))
    return safe


def _find_toc_reference(originals, width: int):
    for s in originals:
        texts = " ".join(sh.text.strip() for sh in s.shapes if sh.has_text_frame and sh.text.strip())
        if ("目录" in texts or "CONTENTS" in texts.upper()) or ("01" in texts and "02" in texts):
            return s, [idx for idx, sh in enumerate(s.shapes) if (sh.left + sh.width) < int(0.39 * width)]
    return None, []


def compose(p: Dict[str, Any]) -> Dict[str, Any]:
    deck = Presentation(p["templatePath"])
    originals = list(deck.slides)
    if not originals:
        raise ValueError("Template presentation must contain at least one slide")
    width, height = deck.slide_width, deck.slide_height
    # 所有字号与排版阈值以标准 16:9（10×5.625 in = 9144000×5143500 EMU）为基准；
    # 面对宽屏大画布（如 13.333×7.5 in, scale≈1.333）时按比例放大字体，同时将 base_w_pt/base_h_pt 除回基准 pt 空间避免折行估算被二次缩放
    scale = min(width / 9144000, height / 5143500)
    dna = extract_template_dna(deck, p["templatePath"])
    is_dark_theme = bool(dna.get("isDarkContent"))
    raw_accent = (p.get("accent") or dna["detectedAccent"]).upper().lstrip("#")
    # 深色底板上若强调色亮度过低（<115），向纯白混色提亮以维持足够文本/边框对比度
    accent_hex = blend(raw_accent, "FFFFFF", 0.45) if (is_dark_theme and luminance(raw_accent) < 115) else raw_accent

    palette = [accent_hex]
    for cand_c in [c for c in (dna.get("palette") or []) if c != accent_hex] + _build_fallback_palette(accent_hex):
        if len(palette) >= 4:
            break
        if is_dark_theme and luminance(cand_c) < 105:
            cand_c = blend(cand_c, "FFFFFF", 0.42)
        r1, g1, b1 = hex_to_rgb(cand_c)
        # 要求色板内任意两色的 RGB 曼哈顿距离 ≥ 65，避免相邻卡片/图表系列撞色
        if all(abs(r1 - hex_to_rgb(ex)[0]) + abs(g1 - hex_to_rgb(ex)[1]) + abs(b1 - hex_to_rgb(ex)[2]) >= 65 for ex in palette):
            palette.append(cand_c)
    while len(palette) < 4:
        palette.append("64748B" if is_dark_theme else "334155")

    theme_ctx = {
        "width": width,
        "height": height,
        "scale": scale,
        "base_w_pt": (width / 12700.0) / max(scale, 0.01),
        "base_h_pt": (height / 12700.0) / max(scale, 0.01),
        "ea_font": dna.get("fontFamily") or "微软雅黑",
        "is_dark_theme": is_dark_theme,
        "content_bg_hex": dna.get("contentBgHex") or ("0F172A" if is_dark_theme else "FFFFFF"),
        "use_rounded": dna.get("cornerStyle") != "sharp",
        "card_rad": float(dna.get("cornerRadius") or 0.035),
        "header_right_lim": float(dna.get("headerRightLimit") or 0.958),
        "accent_hex": accent_hex,
        "palette": palette,
    }

    toc_ref_slide, toc_emblem_indices = _find_toc_reference(originals, width)
    image_variant_seq = 0

    for spec in p["slides"]:
        kind = spec["layout"]
        reference = originals[max(1, min(int(spec["referenceSlide"]), len(originals))) - 1]
        use_toc_source = (kind == "section_toc" or (kind == "transition" and len(spec.get("items") or []) >= 2)) and toc_ref_slide is not None
        layout_source = toc_ref_slide if use_toc_source else reference

        slide = deck.slides.add_slide(layout_source.slide_layout)
        for shape in list(slide.shapes):
            if shape.is_placeholder:
                shape._element.getparent().remove(shape._element)

        def rebind(element, src_slide=layout_source):
            # deepcopy 克隆参考页 XML 时会原样携带原页的 OOXML 关系 ID（r:embed/r:link），
            # 必须在新 slide.part 上重新注册关系并回写 rId，否则 PowerPoint 打开会触发修复告警或丢图
            ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
            for node in element.iter():
                for key, value in list(node.attrib.items()):
                    if key.startswith(ns) and value in src_slide.part.rels:
                        rel = src_slide.part.rels[value]
                        node.set(key, slide.part.relate_to(rel.target_ref if rel.is_external else rel.target_part, rel.reltype, rel.is_external))
            return element

        if layout_source._element.cSld.bg is not None:
            slide._element.cSld.insert(0, rebind(deepcopy(layout_source._element.cSld.bg), layout_source))

        retained_set = set(spec.get("retainShapes") or [])
        # 封面/封底未显式指定保留元素时，自动保留参考页底部小尺寸非长文本元素（通常是机构 Logo 或角标）
        if kind in ("cover", "closing") and not retained_set:
            for idx_sh, r_sh in enumerate(reference.shapes):
                if getattr(r_sh, "is_placeholder", False) or (r_sh.has_text_frame and len(r_sh.text.strip()) > 12):
                    continue
                try:
                    if (r_sh.top / height) >= 0.78 and (r_sh.height / height) <= 0.18 and (r_sh.width / width) <= 0.35:
                        retained_set.add(idx_sh)
                except Exception:
                    continue
        for index in sorted(retained_set):
            if 0 <= index < len(reference.shapes):
                slide.shapes._spTree.insert_element_before(rebind(deepcopy(reference.shapes[index]._element), reference), "p:extLst")

        cv = SlideCanvas(slide, theme_ctx, _detect_safe_bottom(layout_source, height))

        if kind == "cover":
            render_cover(cv, spec, reference)
        elif kind == "section_toc" or (kind == "transition" and len(spec.get("items") or []) >= 2):
            render_section_toc(cv, spec, toc_ref_slide, toc_emblem_indices, retained_set, rebind)
        elif kind == "closing":
            render_closing(cv, spec, layout_source)
        elif kind == "transition":
            render_transition(cv, spec)
        elif kind == "figure":
            render_figure(cv, spec)
        else:
            c_top = cv.draw_header(spec.get("section", ""), spec["title"], spec.get("lead", ""))
            c_bot = cv.draw_takeaway_bar(spec.get("takeaway", ""))
            if kind == "image":
                image_variant_seq = render_image(cv, spec, c_top, c_bot, image_variant_seq)
            elif kind == "gallery":
                render_gallery(cv, spec, c_top, c_bot)
            elif kind == "table":
                render_table(cv, spec, c_top, c_bot)
            elif kind == "kpi":
                render_kpi(cv, spec, c_top, c_bot)
            elif kind == "chart":
                render_chart(cv, spec, c_top, c_bot)
            elif kind == "flow":
                render_flow(cv, spec, c_top, c_bot)
            elif kind == "split":
                render_split(cv, spec, c_top, c_bot)
            elif kind == "bento":
                render_bento(cv, spec, c_top, c_bot)
            elif kind == "showcase":
                render_showcase(cv, spec, c_top, c_bot)
            elif kind == "diagram":
                render_diagram(cv, spec, c_top, c_bot)
            elif kind == "timeline":
                render_timeline(cv, spec, c_top, c_bot)
            else:
                render_grid(cv, spec, c_top, c_bot)

        if spec.get("notes"):
            slide.notes_slide.notes_text_frame.text = spec["notes"]

    ids = deck.slides._sldIdLst
    replacements = p.get("replacePages")
    # 新页均先追加在模板原页之后；此处按 replacePages 原位替换，或整批删掉原模板页，
    # 移除 _sldIdLst 节点前先 drop_rel 清理关系，避免包内残留悬空 slide 部件
    if replacements:
        if len(replacements) != len(p["slides"]) or len(set(replacements)) != len(replacements):
            raise ValueError("Each replacement slide needs a unique original page number")
        for number, new in zip(replacements, list(ids)[len(originals):]):
            if not 1 <= number <= len(originals):
                raise ValueError("Replacement page outside original deck")
            old = ids[number - 1]
            position = ids.index(old)
            deck.part.drop_rel(old.rId)
            ids.remove(old)
            ids.insert(position, new)
    else:
        for _ in originals:
            entry = ids[0]
            deck.part.drop_rel(entry.rId)
            ids.remove(entry)

    if p.get("requiredImages"):
        present = {digest(pic.image.blob) for sld in deck.slides for pic in pictures(sld.shapes) if pic._element.blipFill.blip.get(qn("r:embed"))}
        missing = [item["source"] for item in p["requiredImages"] if digest(Path(item["path"]).read_bytes()) not in present]
        if missing:
            raise ValueError("REQUIRED_IMAGES_MISSING: " + ", ".join(missing))

    output = io.BytesIO()
    deck.save(output)
    qa_issues = analyze_presentation(Presentation(io.BytesIO(output.getvalue())))
    return {
        "contentBase64": base64.b64encode(output.getvalue()).decode("ascii"),
        "slideCount": len(deck.slides),
        "regressionPassed": len(qa_issues) == 0,
        "regressionIssues": qa_issues,
    }
