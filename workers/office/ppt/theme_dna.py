"""Automatic extraction of color palette, dark/light polarity, corner geometry, typography, and safe header bounds from any .pptx template."""
from collections import Counter
import colorsys
import io
import re
from typing import Any, Dict, List, Tuple
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image, ImageStat
from pptx.enum.shapes import MSO_SHAPE_TYPE

from common.utils import hex_to_rgb, luminance


def _saturation(h: str) -> float:
    r, g, b = hex_to_rgb(h)
    return colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)[1]


def _extract_theme_xml_info(pptx_path: str) -> Dict[str, Any]:
    accents: List[str] = []
    dk1, lt1 = "1E293B", "FFFFFF"
    major_ea, minor_ea = "", ""
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_files = sorted(n for n in zf.namelist() if re.match(r"^ppt/theme/theme\d+\.xml$", n))
            if theme_files:
                root = ET.fromstring(zf.read(theme_files[0]))
                clr_scheme = root.find(".//{*}clrScheme")
                if clr_scheme is not None:
                    for tag_name in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
                        node = clr_scheme.find(f"{{*}}{tag_name}")
                        if node is not None:
                            srgb = node.find(".//{*}srgbClr")
                            sys_clr = node.find(".//{*}sysClr")
                            val = (srgb.get("val") if srgb is not None else None) or (sys_clr.get("lastClr") if sys_clr is not None else None)
                            if val and len(val) == 6:
                                accents.append(val.upper())
                    for base_tag in ("dk1", "lt1"):
                        node = clr_scheme.find(f"{{*}}{base_tag}")
                        if node is not None:
                            srgb = node.find(".//{*}srgbClr")
                            sys_clr = node.find(".//{*}sysClr")
                            val = (srgb.get("val") if srgb is not None else None) or (sys_clr.get("lastClr") if sys_clr is not None else None)
                            if val and len(val) == 6:
                                if base_tag == "dk1":
                                    dk1 = val.upper()
                                else:
                                    lt1 = val.upper()
                font_scheme = root.find(".//{*}fontScheme")
                if font_scheme is not None:
                    maj = font_scheme.find(".//{*}majorFont/{*}ea")
                    min_f = font_scheme.find(".//{*}minorFont/{*}ea")
                    if maj is not None and maj.get("typeface"):
                        major_ea = maj.get("typeface")
                    if min_f is not None and min_f.get("typeface"):
                        minor_ea = min_f.get("typeface")
    except Exception:
        pass
    return {"themeAccents": accents, "dk1": dk1, "lt1": lt1, "majorFont": major_ea, "minorFont": minor_ea}


def _sample_slide_bg_luminance(slide, width: int, height: int) -> Tuple[float, str]:
    # 先沿 slide -> layout -> master 链查找显式 cSld/bg 填充；
    # 许多模板不用背景节点而是在底层铺一张全屏矩形或底图，因此第二轮回退扫描占幅 ≥75%×70% 的背景形状
    owners = [slide, slide.slide_layout, slide.slide_layout.slide_master]
    for ow in owners:
        cSld = ow._element.cSld
        if cSld is not None and cSld.bg is not None:
            for node in cSld.bg.iter():
                if node.tag.split("}")[-1] == "srgbClr":
                    val = (node.get("val") or "").upper()
                    if len(val) == 6:
                        return luminance(val), val
    for ow in owners:
        for sh in ow.shapes:
            if getattr(sh, "is_placeholder", False):
                continue
            try:
                wf, hf = sh.width / float(width), sh.height / float(height)
            except Exception:
                continue
            if wf < 0.75 or hf < 0.70:
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    with Image.open(io.BytesIO(sh.image.blob)) as im:
                        thumb = im.convert("RGB").resize((32, 32))
                        r, g, b = [int(x) for x in ImageStat.Stat(thumb).mean[:3]]
                        return (0.299 * r + 0.587 * g + 0.114 * b), f"{r:02X}{g:02X}{b:02X}"
                except Exception:
                    pass
            for node in sh._element.iter():
                if node.tag.split("}")[-1] == "srgbClr":
                    val = (node.get("val") or "").upper()
                    if len(val) == 6:
                        return luminance(val), val
    return 255.0, "FFFFFF"


def extract_template_dna(prs: Any, pptx_path: str = "") -> Dict[str, Any]:
    width, height = int(prs.slide_width), int(prs.slide_height)
    theme_info = _extract_theme_xml_info(pptx_path) if pptx_path else {"themeAccents": [], "dk1": "1E293B", "lt1": "FFFFFF", "majorFont": "", "minorFont": ""}
    vivid_counts: Counter = Counter()
    rounded_count, sharp_count = 0, 0
    ea_fonts: Counter = Counter()

    for ow in list(prs.slides) + list(prs.slide_masters) + list(prs.slide_layouts):
        for el in ow._element.iter():
            tag = el.tag.split("}")[-1]
            if tag == "srgbClr":
                val = (el.get("val") or "").upper()
                if len(val) == 6:
                    r, g, b = hex_to_rgb(val)
                    if max(r, g, b) - min(r, g, b) > 32 and 28 < luminance(val) < 230:
                        vivid_counts[val] += 1
            elif tag == "prstGeom":
                prst = el.get("prst") or ""
                if prst == "roundRect":
                    rounded_count += 1
                elif prst == "rect":
                    sharp_count += 1
            elif tag == "ea":
                tf = el.get("typeface") or ""
                # 排除 "+mj-ea"/"+mn-ea" 等 OOXML 主题占位引用，只统计具体字体名
                if tf and not tf.startswith("+"):
                    ea_fonts[tf] += 1

    distinct_colors: List[str] = []

    def _add_distinct(hex_c: str):
        c = hex_c.upper().lstrip("#")
        if len(c) != 6 or _saturation(c) < 0.14 or luminance(c) > 228 or luminance(c) < 22:
            return
        r1, g1, b1 = hex_to_rgb(c)
        for ex in distinct_colors:
            r2, g2, b2 = hex_to_rgb(ex)
            if abs(r1 - r2) + abs(g1 - g2) + abs(b1 - b2) < 75:
                return
        distinct_colors.append(c)

    for col, _ in vivid_counts.most_common(10):
        _add_distinct(col)
    for col in theme_info.get("themeAccents") or []:
        _add_distinct(col)

    primary_accent = distinct_colors[0] if distinct_colors else "1F4E79"
    r, g, b = hex_to_rgb(primary_accent)
    deg = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)[0] * 360.0
    fallbacks = (
        ["D97706", "0D9488", "475569"] if 175 <= deg <= 265
        else (["1E3A5F", "D97706", "475569"] if 85 < deg < 175 else ["1F4E79", "2E7D32", "B45309"])
    )
    for fb in fallbacks:
        if len(distinct_colors) >= 4:
            break
        _add_distinct(fb)
    while len(distinct_colors) < 4:
        distinct_colors.append("334155")

    slides_list = list(prs.slides)
    content_candidates = slides_list[1:-1] if len(slides_list) >= 3 else slides_list
    sample_slide = content_candidates[min(1, len(content_candidates) - 1)] if content_candidates else (slides_list[-1] if slides_list else None)

    content_bg_luma, content_bg_hex, header_right_limit = 255.0, "FFFFFF", 0.958
    if sample_slide is not None:
        content_bg_luma, content_bg_hex = _sample_slide_bg_luminance(sample_slide, width, height)
        for ow in (sample_slide.slide_layout, sample_slide.slide_layout.slide_master):
            for sh in ow.shapes:
                if getattr(sh, "is_placeholder", False):
                    continue
                try:
                    lx, ty, wf, hf = sh.left / float(width), sh.top / float(height), sh.width / float(width), sh.height / float(height)
                except Exception:
                    continue
                # 探测母版右上角固定 Logo/徽标，自动收缩标题框右边界以防页眉文字压到 Logo 上
                if lx > 0.68 and ty < 0.13 and wf < 0.30 and hf < 0.14:
                    header_right_limit = min(header_right_limit, max(0.66, lx - 0.018))

    is_dark_content = content_bg_luma < 105.0
    # 深色正文底板下若提取到的主强调色偏暗，向纯白混合提亮以保证标题和图标对比度
    if is_dark_content and luminance(primary_accent) < 115:
        r0, g0, b0 = hex_to_rgb(primary_accent)
        primary_accent = f"{min(255, int(r0 * 0.55 + 255 * 0.45)):02X}{min(255, int(g0 * 0.55 + 255 * 0.45)):02X}{min(255, int(b0 * 0.55 + 255 * 0.45)):02X}"
        distinct_colors[0] = primary_accent

    corner_style = "sharp" if (sharp_count > rounded_count * 2.5 and rounded_count <= 2) else "rounded"
    font_family = (ea_fonts.most_common(1)[0][0] if ea_fonts else "") or theme_info.get("minorFont") or theme_info.get("majorFont") or "微软雅黑"
    return {
        "detectedAccent": primary_accent,
        "palette": distinct_colors[:4],
        "isDarkContent": is_dark_content,
        "contentBgHex": content_bg_hex,
        "cornerStyle": corner_style,
        "cornerRadius": 0.008 if corner_style == "sharp" else 0.035,
        "visualStyle": "dark_tech" if is_dark_content else ("minimal_sharp" if corner_style == "sharp" else "modern_editorial"),
        "fontFamily": font_family,
        "headerRightLimit": round(header_right_limit, 3),
        "aspectRatio": round(width / float(max(1, height)), 3),
    }
