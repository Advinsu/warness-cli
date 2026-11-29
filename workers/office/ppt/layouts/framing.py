"""Framing slide layouts: cover, section_toc, closing, transition, and figure."""
from copy import deepcopy
import re
from typing import Any, Dict, Set

from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from common.utils import blend, luminance, rgb, visual_em
from ppt.canvas import SlideCanvas


def iter_leaf_bounds(shapes, width: int, height: int, gx=0, gy=0, gw=None, gh=None, cx=0, cy=0, cw=None, ch=None):
    # OOXML 组合形状（GROUP）的子元素使用组内局部坐标系（chOff/chExt），
    # 需逐层仿射换算到整页归一化坐标，才能准确探测母版 Logo/装饰块的真实落点
    for sh in shapes:
        try:
            sx, sy, sw, sh_h = sh.left, sh.top, sh.width, sh.height
            if gw is not None and cw and ch:
                sx = gx + (sx - cx) * (gw / cw)
                sy = gy + (sy - cy) * (gh / ch)
                sw, sh_h = sw * (gw / cw), sh_h * (gh / ch)
        except Exception:
            continue
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            xfrm = sh._element.grpSpPr.xfrm
            if xfrm is not None and xfrm.chExt is not None and xfrm.chExt.cx and xfrm.chExt.cy:
                yield from iter_leaf_bounds(
                    sh.shapes, width, height, sx, sy, sw, sh_h,
                    xfrm.chOff.x if xfrm.chOff is not None else 0,
                    xfrm.chOff.y if xfrm.chOff is not None else 0,
                    xfrm.chExt.cx, xfrm.chExt.cy,
                )
            else:
                yield from iter_leaf_bounds(sh.shapes, width, height)
        else:
            yield (sx / width, sy / height, (sx + sw) / width, (sy + sh_h) / height, sh)


def _shape_has_light_text(shape_el) -> bool:
    for clr in shape_el.iter():
        tag = clr.tag.split("}")[-1]
        if tag == "schemeClr" and clr.get("val") in ("bg1", "lt1", "tx2"):
            return True
        if tag == "srgbClr":
            val = clr.get("val", "")
            if len(val) == 6 and luminance(val) > 200:
                return True
    return False


def _shape_max_font_pt(shape_el) -> float:
    sizes = [int(rpr.get("sz")) / 100.0 for rpr in shape_el.iter() if rpr.tag.split("}")[-1] in ("rPr", "defRPr") and (rpr.get("sz") or "").isdigit()]
    return max(sizes) if sizes else 0.0


def _element_has_dark_bg(cSld_el) -> bool:
    if cSld_el is None or cSld_el.bg is None:
        return False
    for node in cSld_el.bg.iter():
        tag = node.tag.split("}")[-1]
        if tag == "srgbClr" and len(node.get("val", "")) == 6 and luminance(node.get("val", "")) < 135:
            return True
        if tag == "schemeClr" and node.get("val") in ("dk1", "dk2", "accent1"):
            return True
    return False


def _owner_has_dark_fill_in_band(owner, width: int, height: int, y_min_frac=0.35, y_max_frac=0.85) -> bool:
    for lx, ty, rx, by, sh in iter_leaf_bounds(owner.shapes, width, height):
        w_f = rx - lx
        if w_f < 0.45 or by < y_min_frac or ty > y_max_frac or getattr(sh, "is_placeholder", False):
            continue
        for node in sh._element.iter():
            tag = node.tag.split("}")[-1]
            if (tag == "blip" and (by - ty) > 0.35 and w_f > 0.75) or (tag == "srgbClr" and len(node.get("val", "")) == 6 and luminance(node.get("val", "")) < 150) or (tag == "schemeClr" and node.get("val") in ("accent1", "dk1", "dk2")):
                return True
    return False


def render_cover(cv: SlideCanvas, spec: Dict[str, Any], reference):
    upper_right, logo_bottom = 0.88, 0.0
    for owner in (reference.slide_layout, reference.slide_layout.slide_master):
        for lx, ty, rx, by, dec in iter_leaf_bounds(owner.shapes, cv.width, cv.height):
            if not getattr(dec, "is_placeholder", False) and 0.50 < lx < 0.90 and ty < 0.50 and by > 0.15 and (rx - lx) < 0.50:
                upper_right = min(upper_right, lx - 0.025)
                logo_bottom = max(logo_bottom, by)

    ref_text_shapes = [sh for sh in reference.shapes if sh.has_text_frame and len(sh.text.strip()) >= 2 and _shape_max_font_pt(sh._element) >= 16]
    main_ref = max(ref_text_shapes, key=lambda s: _shape_max_font_pt(s._element), default=None)
    upper_has_dark_text = any((sh.top / cv.height) < 0.42 and not _shape_has_light_text(sh._element) for sh in ref_text_shapes)
    has_explicit_dark_bg = any(_element_has_dark_bg(ow._element.cSld) for ow in (reference, reference.slide_layout, reference.slide_layout.slide_master))
    lower_dark = has_explicit_dark_bg or any(_owner_has_dark_fill_in_band(ow, cv.width, cv.height, 0.45, 0.90) for ow in (reference.slide_layout, reference.slide_layout.slide_master))
    light_main = (_shape_has_light_text(main_ref._element) if main_ref is not None else False) or lower_dark
    full_dark = has_explicit_dark_bg or (not upper_has_dark_text and any(_owner_has_dark_fill_in_band(ow, cv.width, cv.height, 0.02, 0.25) for ow in (reference.slide_layout, reference.slide_layout.slide_master)) and lower_dark)

    t_em = max(1.0, visual_em(spec["title"].strip()))
    cover_pt = min(35.0, max(20.0, (0.84 * cv.base_w_pt * 0.91) / t_em))
    sec_raw = (spec.get("section") or "").strip()
    sec_lines = [s.strip() for s in re.split(r"[\n｜|]", sec_raw) if s.strip()] if sec_raw else []

    # 区分三类常见封面母版：1) 上浅下深双色带（上眉标深色、下主标题反白）；2) 全深色/大图底（全反白）；3) 浅底极简（深色字）
    if light_main and not full_dark:
        if sec_lines:
            brow_w = max(0.30, upper_right - 0.05)
            cv.add_text(0.042, 0.155, brow_w, 0.075, sec_lines[0], 18.5, cv.accent, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.18)
            if len(sec_lines) > 1:
                cv.add_text(0.042, 0.232, brow_w, 0.055, sec_lines[1], 13.5, rgb("525B68"), True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.15)
        ref_y = (main_ref.top / cv.height) if (main_ref is not None and 0.42 <= main_ref.top / cv.height <= 0.68) else 0.535
        main_y = max(ref_y, min(0.56, logo_bottom + 0.02)) if logo_bottom > 0.40 else ref_y
        cv.add_text(0.042, main_y, 0.84, 0.13, spec["title"], cover_pt, cv.white, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.15)
        if spec.get("lead"):
            cv.add_text(0.042, min(0.80, main_y + 0.138), 0.84, 0.08, spec["lead"], 13.8, rgb(blend(cv.accent_hex, "FFFFFF", 0.90)), False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.25)
    elif full_dark:
        if sec_lines:
            brow_w = max(0.30, upper_right - 0.06)
            cv.add_text(0.06, 0.19, brow_w, 0.065, sec_lines[0], 16.5, rgb(blend(cv.palette[1], "FFFFFF", 0.38)), True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.15)
            if len(sec_lines) > 1:
                cv.add_text(0.06, 0.258, brow_w, 0.05, sec_lines[1], 12.5, rgb("CBD5E1"), False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.15)
        main_y = max(0.36, logo_bottom + 0.02) if logo_bottom > 0.30 else 0.36
        cv.add_text(0.06, main_y, 0.84, 0.16, spec["title"], cover_pt, cv.white, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.16)
        cv.add_box(0.06, main_y + 0.185, 0.10, 0.007, fill_hex=blend(cv.palette[1], "FFFFFF", 0.20), name="Canvas rule")
        if spec.get("lead"):
            cv.add_text(0.06, main_y + 0.215, 0.82, 0.10, spec["lead"], 13.8, rgb("E2E8F0"), False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.25)
    else:
        light_box_w = max(0.35, upper_right - 0.08)
        if sec_raw:
            cv.add_text(0.06, 0.22, light_box_w, 0.08, "\n".join(sec_lines[:2]), 14.5, cv.accent, True)
        fit_light_pt = min(cover_pt, max(19.0, (light_box_w * cv.base_w_pt * 0.91) / t_em))
        cv.add_text(0.06, 0.32, light_box_w, 0.24, spec["title"], fit_light_pt, cv.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.16)
        cv.add_box(0.06, 0.59, 0.11, 0.008, fill_hex=cv.accent_hex, name="Canvas rule")
        if spec.get("lead"):
            cv.add_text(0.06, 0.63, light_box_w, 0.15, spec["lead"], 14.5, cv.muted)


def render_section_toc(cv: SlideCanvas, spec: Dict[str, Any], toc_ref_slide, toc_emblem_indices, retained_set: Set[int], rebind_fn):
    items = spec.get("items") or []
    if toc_ref_slide is not None and toc_emblem_indices:
        for e_idx in toc_emblem_indices:
            if e_idx not in retained_set:
                clone = rebind_fn(deepcopy(toc_ref_slide.shapes[e_idx]._element), toc_ref_slide)
                cv.slide.shapes._spTree.insert_element_before(clone, "p:extLst")
    else:
        oval_d = int(0.31 * cv.height)
        oval = cv.slide.shapes.add_shape(MSO_SHAPE.OVAL, int(0.12 * cv.width), int(0.30 * cv.height), oval_d, oval_d)
        oval.name = "Canvas emblem"
        oval.fill.solid()
        oval.fill.fore_color.rgb = cv.accent
        oval.line.fill.background()
        cv.add_text(0.12, 0.30, oval_d / cv.width, 0.31, "目\nCONTENTS\n录", 16.5, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.25)

    active_idx = spec.get("activeIndex")
    n_items = len(items)
    list_top, list_bot = 0.19, min(0.80, cv.safe_bottom - 0.04)
    row_step = (list_bot - list_top) / max(n_items, 1)
    for idx, item in enumerate(items):
        ry = list_top + idx * row_step
        rh = min(0.115, row_step - 0.022)
        is_active = (active_idx == idx + 1) if active_idx is not None else (idx == 0)
        raw_num = str(item.get("badge") or f"{idx + 1:02d}").strip()
        num_label = f"{idx + 1:02d}" if not re.fullmatch(r"0[1-9]", raw_num) else raw_num
        if is_active:
            cv.add_box(0.385, ry - 0.008, 0.525, rh + 0.016, fill_hex=cv.tint_fill(cv.accent_hex, 0.92), border_hex=cv.tint_border(cv.accent_hex, 0.68), rounded=cv.use_rounded, radius=min(0.10, cv.card_rad * 2.5), border_pt=0.95)
        num_color = cv.accent if is_active else cv.muted
        ttl_color = cv.accent if is_active else (cv.ink if cv.is_dark_theme else rgb("4B5563"))
        cv.add_text(0.402, ry, 0.078, rh, num_label, 25.0, num_color, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
        cv.add_text(0.492, ry, 0.405, rh, re.sub(r"^0[1-9]\s+", "", item["heading"].strip()), 16.5, ttl_color, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.12)
        if idx < n_items - 1:
            cv.add_rule(0.492, ry + rh + (row_step - rh) * 0.52, 0.400, color_hex=cv.border_subtle, pt_w=0.8, dashed=True)


def render_closing(cv: SlideCanvas, spec: Dict[str, Any], layout_source):
    dark_closing = cv.is_dark_theme or any(_owner_has_dark_fill_in_band(ow, cv.width, cv.height, 0.25, 0.75) for ow in (layout_source.slide_layout, layout_source.slide_layout.slide_master)) or (layout_source._element.cSld.bg is not None)
    # 扫描封底母版左右装饰块收缩安全水平区间；若底层为全屏图且右侧有装饰，则将文字收拢至右半视觉重心
    left_bound, right_bound = 0.08, 0.92
    for owner in (layout_source, layout_source.slide_layout, layout_source.slide_layout.slide_master):
        for lx, ty, rx, by, dec in iter_leaf_bounds(owner.shapes, cv.width, cv.height):
            if getattr(dec, "is_placeholder", False) or by < 0.25 or ty > 0.75 or (rx - lx) > 0.88:
                continue
            if lx <= 0.05 and 0.20 < rx < 0.62:
                left_bound = max(left_bound, rx + 0.025)
            elif rx >= 0.78 and 0.55 < lx < 0.95:
                right_bound = min(right_bound, lx - 0.025)
    if right_bound < 0.88 and left_bound < 0.45:
        if any((rx - lx) > 0.88 and (by - ty) > 0.85 and dec._element.tag.endswith("pic") for ow in (layout_source.slide_layout, layout_source.slide_layout.slide_master) for lx, ty, rx, by, dec in iter_leaf_bounds(ow.shapes, cv.width, cv.height)):
            left_bound = max(left_bound, 0.49)
    avail_w = max(0.28, right_bound - left_bound)
    closing_pt = min(26.0, max(16.0, (avail_w * cv.base_w_pt * 0.92) / max(1.0, visual_em(spec["title"].strip()))))
    cv.add_text(left_bound, 0.40, avail_w, 0.12, spec["title"], closing_pt, cv.white if dark_closing else cv.accent, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.15)
    if spec.get("lead"):
        cv.add_text(left_bound, 0.52, avail_w, 0.08, spec["lead"], 10.8, rgb(blend(cv.accent_hex, "FFFFFF", 0.85)) if dark_closing else cv.muted, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.2)


def render_transition(cv: SlideCanvas, spec: Dict[str, Any]):
    cv.add_box(0.055, 0.21, 0.89, 0.48, fill_hex=cv.accent_hex, rounded=cv.use_rounded, radius=0.05, name="Canvas banner")
    if spec.get("section"):
        cv.add_text(0.09, 0.25, 0.82, 0.06, spec["section"], 13.0, rgb(blend(cv.accent_hex, "FFFFFF", 0.85)), True)
    tr_pt = min(29.0, max(18.0, (0.82 * cv.base_w_pt * 0.92) / max(1.0, visual_em(spec["title"].strip()))))
    cv.add_text(0.09, 0.33, 0.82, 0.18, spec["title"], tr_pt, cv.white, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.16)
    if spec.get("lead"):
        cv.add_text(0.09, 0.53, 0.82, 0.11, spec["lead"], 14.5, cv.white)
    if spec.get("takeaway"):
        cv.draw_takeaway_bar(spec["takeaway"])


def render_figure(cv: SlideCanvas, spec: Dict[str, Any]):
    c_top = cv.draw_header(spec.get("section", ""), spec["title"], spec.get("lead", ""))
    c_bot = cv.draw_takeaway_bar(spec.get("takeaway", ""))
    cv.draw_framed_picture(spec["imagePath"], spec["imageRelPath"], 0.042, c_top, 0.916, max(0.25, c_bot - c_top), caption_str=spec.get("caption", ""), fit_mode="contain", frame_mode=spec.get("imageFrame") or "auto")
