"""Structural slide layouts: flow pipeline, asymmetric split, composite bento, columns, matrix, and rows."""
from typing import Any, Dict

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from common.utils import blend, rgb
from ppt.canvas import SlideCanvas


def render_flow(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    count = len(items)
    cols = min(count, 5)
    rows_n = (count + cols - 1) // cols
    gap_x, gap_y = 0.018, 0.020
    cw = (0.916 - gap_x * (cols - 1)) / cols
    flow_avail_h = (c_h * 0.62) if summary_card else c_h
    max_body_len = max((len(it.get("body") or "") for it in items), default=0)
    if rows_n == 1 and not summary_card:
        # 单行流程卡按文案长度自适应高度并置于 38% 视觉重心，防止拉满整页高度导致卡片下半截大片留白
        ch = min(flow_avail_h, max(0.40, 0.25 + (max_body_len / max(8.0, cw * 55.0)) * 0.052))
        start_y = c_top + (flow_avail_h - ch) * 0.38
    else:
        start_y, ch = c_top, (flow_avail_h - gap_y * (rows_n - 1)) / rows_n

    for i, item in enumerate(items):
        col_i, row_i = i % cols, i // cols
        cx, cy = 0.042 + col_i * (cw + gap_x), start_y + row_i * (ch + gap_y)
        step_color = cv.step_color(i, count)
        cv.add_box(cx, cy, cw, ch, fill_hex=cv.tint_fill(step_color, 0.945) if i % 2 == 1 else cv.surface_card, border_hex=step_color, rounded=cv.use_rounded, radius=cv.card_rad, border_pt=0.95)
        band_h = min(0.062, ch * 0.21)
        cv.add_box(cx, cy, cw, band_h, fill_hex=step_color, rounded=cv.use_rounded, radius=cv.card_rad, name="Canvas stepband")
        raw_badge = str(item.get("badge") or "").strip()
        step_label = f"STEP {i + 1:02d}" if (not raw_badge or raw_badge.isdigit()) else raw_badge
        cv.add_text(cx + 0.008, cy, cw - 0.016, band_h, step_label, 10.2, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
        ttl_y = cy + band_h + 0.010
        cv.add_text(cx + 0.010, ttl_y, cw - 0.020, 0.048, item["heading"], 11.8, cv.ink, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.12)
        sub_s = (item.get("subtitle") or "").strip()
        if sub_s:
            cv.add_text(cx + 0.008, ttl_y + 0.046, cw - 0.016, 0.034, sub_s, 9.2, rgb(step_color), True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.08)
            cv.add_box(cx + cw * 0.22, ttl_y + 0.084, cw * 0.56, 0.0025, fill_hex=blend(step_color, "FFFFFF", 0.65), name="Canvas rule")
            body_top = ttl_y + 0.094
        else:
            cv.add_box(cx + cw * 0.24, ttl_y + 0.052, cw * 0.52, 0.0025, fill_hex=blend(step_color, "FFFFFF", 0.62), name="Canvas rule")
            body_top = ttl_y + 0.064
        fit_f_pt = 9.5 if len(item.get("body") or "") > 50 or summary_card else 10.0
        cv.add_text(cx + 0.012, body_top, cw - 0.024, max(0.04, (cy + ch) - body_top - 0.012), item["body"], fit_f_pt, cv.body_ink, False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.24, rich=True, accent_rgb=rgb(step_color))
        if col_i < cols - 1 and i < count - 1:
            # 等腰三角形默认顶点朝上，顺时针旋转 90° 作为步骤间右向箭头
            tri = cv.slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, int((cx + cw + 0.002) * cv.width), int((cy + ch * 0.46) * cv.height), int(0.013 * cv.width), int(0.026 * cv.height))
            tri.name, tri.rotation = "Canvas arrow", 90.0
            tri.fill.solid()
            tri.fill.fore_color.rgb = cv.accent
            tri.line.fill.background()
    if summary_card:
        p_top = start_y + ch * rows_n + gap_y * (rows_n - 1) + 0.022
        cv.draw_executive_panel(0.042, p_top, 0.916, max(0.14, c_bot - p_top), summary_card, cv.accent_hex)


def render_split(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    explicit_left = [it for it in items if it.get("side") == "left"]
    explicit_right = [it for it in items if it.get("side") == "right"]
    if explicit_left and explicit_right:
        left_items, right_items = explicit_left, explicit_right
    elif len(items) == 5:
        left_items, right_items = items[:3], items[3:]
    else:
        mid = max(1, (len(items) + 1) // 2)
        left_items, right_items = items[:mid], (items[mid:] or items[-1:])
    left_title, right_title = spec.get("leftTitle"), spec.get("rightTitle")
    col_w, rx, top_offset = 0.444, 0.514, 0.0
    if left_title or right_title:
        top_offset = 0.068
        if left_title:
            cv.add_box(0.042, c_top, col_w, 0.052, fill_hex=cv.surface_card if cv.is_dark_theme else "EEF2F6", border_hex=cv.border_subtle if cv.is_dark_theme else None, rounded=cv.use_rounded, radius=0.08, name="Canvas banner")
            cv.add_text(0.056, c_top, col_w - 0.028, 0.052, left_title, 12.2, cv.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        if right_title:
            cv.add_box(rx, c_top, col_w, 0.052, fill_hex=cv.accent_hex, rounded=cv.use_rounded, radius=0.08, name="Canvas banner")
            cv.add_text(rx + 0.014, c_top, col_w - 0.028, 0.052, right_title, 12.2, cv.white, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
    avail_h, gap = max(0.15, c_h - top_offset), 0.018
    lh = (avail_h - gap * (len(left_items) - 1)) / len(left_items)
    for i, it in enumerate(left_items):
        cv.draw_card(0.042, c_top + top_offset + i * (lh + gap), col_w, lh, it["heading"], it["body"], badge=it.get("badge"), subtitle=it.get("subtitle"), color_hex=cv.accent_hex, tinted=False, left_stripe=(not it.get("badge")), body_pt=10.1, heading_pt=11.8)
    rh = (avail_h - gap * (len(right_items) - 1)) / len(right_items)
    for j, it in enumerate(right_items):
        cv.draw_card(rx, c_top + top_offset + j * (rh + gap), col_w, rh, it["heading"], it["body"], badge=it.get("badge") or f"要点 {j + 1}", subtitle=it.get("subtitle"), color_hex=cv.step_color(j, len(right_items)), tinted=True, body_pt=10.2, heading_pt=12.0)


def render_bento(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    top_list = list(spec.get("items") or [])
    bottom_list = list(spec.get("bottomItems") or [])
    summary_card = spec.get("summaryCard")
    if not bottom_list and summary_card:
        bottom_list = [summary_card]
    elif not bottom_list and len(top_list) >= 5:
        split_k = 4 if len(top_list) >= 6 else 3
        bottom_list, top_list = top_list[split_k:], top_list[:split_k]

    gap_x, gap_y = 0.018, 0.024
    top_h = (c_h * 0.52) if bottom_list else c_h
    t_cols = max(1, min(4, len(top_list)))
    tw = (0.916 - gap_x * (t_cols - 1)) / t_cols
    for idx, it in enumerate(top_list[:t_cols]):
        cv.draw_card(0.042 + idx * (tw + gap_x), c_top, tw, top_h, it["heading"], it["body"], badge=it.get("badge") or f"0{idx + 1}", subtitle=it.get("subtitle"), color_hex=cv.step_color(idx, t_cols), tinted=False, body_pt=9.8, heading_pt=11.6)
    if bottom_list:
        by_top = c_top + top_h + gap_y
        by_h = max(0.16, c_bot - by_top)
        if len(bottom_list) == 1:
            cv.draw_executive_panel(0.042, by_top, 0.916, by_h, bottom_list[0], cv.accent_hex)
        else:
            b_cols = min(len(bottom_list), 2)
            bw = (0.916 - gap_x * (b_cols - 1)) / b_cols
            for j, bit in enumerate(bottom_list[:b_cols]):
                cv.draw_card(0.042 + j * (bw + gap_x), by_top, bw, by_h, bit["heading"], bit["body"], badge=bit.get("badge"), subtitle=bit.get("subtitle"), color_hex=cv.palette[j % 2], tinted=True, left_stripe=(not bit.get("badge")), body_pt=10.0, heading_pt=12.0)


def render_grid(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    kind = spec["layout"]
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    if kind == "rows":
        count = max(len(items), 1)
        gap_y = 0.016
        rh = (c_h - gap_y * (count - 1)) / count
        for i, item in enumerate(items):
            cv.draw_compact_row(0.042, c_top + i * (rh + gap_y), 0.916, rh, i + 1, item, cv.step_color(i, count), tinted=(i % 2 == 0))
        return
    count = len(items)
    # 矩阵模式下 4 张卡片优先排 2×2 而非 3+1，避免第二行落单
    cols = min(max(count, 1), 4) if kind == "columns" else (2 if count == 4 else min(max(count, 1), 3))
    rows_n = (count + cols - 1) // cols
    gap_x, gap_y = 0.020, 0.022
    grid_h = (c_h * 0.66) if summary_card else c_h
    cw, ch = (0.916 - gap_x * (cols - 1)) / cols, (grid_h - gap_y * (rows_n - 1)) / rows_n
    for i, item in enumerate(items):
        cv.draw_card(0.042 + (i % cols) * (cw + gap_x), c_top + (i // cols) * (ch + gap_y), cw, ch, item["heading"], item["body"], badge=item.get("badge") or f"{i + 1:02d}", subtitle=item.get("subtitle"), color_hex=cv.step_color(i, count), tinted=(rows_n == 1 and i == 0), body_pt=10.4 if rows_n > 1 else 10.6, heading_pt=12.2)
    if summary_card:
        cv.draw_executive_panel(0.042, c_top + grid_h + 0.022, 0.916, c_h - grid_h - 0.022, summary_card, cv.accent_hex)
