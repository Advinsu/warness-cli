"""Data-driven slide layouts: structured table, KPI + executive panel, and native editable PPT charts."""
import re
from typing import Any, Dict

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from common.utils import blend, rgb, visual_em
from ppt.canvas import SlideCanvas, set_ea_font


def _extract_numeric_score(text: str) -> float:
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", str(text or ""))
    if m:
        return max(5.0, min(100.0, float(m.group(1))))
    nums = [float(x.replace(",", "")) for x in re.findall(r"\d+(?:,\d{3})*(?:\.\d+)?", str(text or ""))]
    return nums[-1] if nums else 0.0


def render_table(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    summary_card = spec.get("summaryCard")
    rows_data = [spec["table"]["headers"], *spec["table"]["rows"]]
    n_r, n_c = len(rows_data), len(rows_data[0])
    tbl_h = (c_h * 0.72) if summary_card else c_h
    tbl = cv.slide.shapes.add_table(n_r, n_c, int(0.042 * cv.width), int(c_top * cv.height), int(0.916 * cv.width), int(tbl_h * cv.height)).table
    tint_first = rgb(cv.tint_fill(cv.accent_hex, 0.93))
    tint_even = rgb(cv.tint_fill(cv.accent_hex, 0.965) if not cv.is_dark_theme else cv.surface_card)
    base_cell_rgb = rgb(cv.surface_elevated)

    for r_idx, values in enumerate(rows_data):
        for c_idx, val in enumerate(values):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Pt(8 * cv.scale)
            cell.margin_top = cell.margin_bottom = Pt(5 * cv.scale)
            cell.fill.solid()
            cell.fill.fore_color.rgb = cv.accent if r_idx == 0 else (tint_first if c_idx == 0 else (tint_even if r_idx % 2 == 1 else base_cell_rgb))
            tf = cell.text_frame
            tf.word_wrap = True
            tf.text = ""
            for l_i, ln in enumerate(str(val or "").split("\n")):
                para = tf.paragraphs[0] if l_i == 0 else tf.add_paragraph()
                para.alignment = PP_ALIGN.CENTER if (r_idx == 0 or c_idx == 0) else PP_ALIGN.LEFT
                para.line_spacing = 1.22
                run = para.add_run()
                run.text = ln
                run.font.size = Pt((11.2 if r_idx == 0 else 10.0) * cv.scale)
                run.font.bold = r_idx == 0 or c_idx == 0
                run.font.color.rgb = cv.white if r_idx == 0 else (cv.accent if c_idx == 0 else cv.body_ink)
                set_ea_font(run, cv.ea_font)
    if summary_card:
        cv.draw_executive_panel(0.042, c_top + tbl_h + 0.022, 0.916, c_h - tbl_h - 0.022, summary_card, cv.accent_hex)


def render_kpi(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    kpi_items = [it for it in items if it.get("metric")]
    card_items = [it for it in items if not it.get("metric")]
    if not kpi_items:
        split_n = min(3, len(items))
        kpi_items, card_items = items[:split_n], items[split_n:]
    k_count = max(1, min(4, len(kpi_items)))
    kpi_items = kpi_items[:k_count]
    has_bottom = bool(card_items or summary_card)
    kpi_h = (c_h * 0.43) if has_bottom else min(0.38, c_h)
    gap_x = 0.020
    kw = (0.916 - gap_x * (k_count - 1)) / k_count
    for idx, it in enumerate(kpi_items):
        kx = 0.042 + idx * (kw + gap_x)
        c_col = cv.step_color(idx, k_count)
        cv.add_box(kx, c_top, kw, kpi_h, fill_hex=cv.tint_fill(c_col, 0.935), border_hex=c_col, rounded=cv.use_rounded, radius=cv.card_rad, border_pt=1.05)
        big_val = it.get("metric") or it.get("badge") or it["heading"]
        sub_ttl = it["heading"] if it.get("metric") else ""
        val_pt = 22.0 if visual_em(big_val) > 8.5 else 25.0
        cv.add_text(kx + 0.010, c_top + 0.016, kw - 0.020, kpi_h * 0.40, big_val, val_pt, rgb(c_col), True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.05, "Arial")
        if sub_ttl:
            cv.add_text(kx + 0.010, c_top + kpi_h * 0.44, kw - 0.020, kpi_h * 0.22, sub_ttl, 11.8, cv.ink, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.12)
            cv.add_text(kx + 0.012, c_top + kpi_h * 0.67, kw - 0.024, kpi_h * 0.29, it["body"], 9.6, cv.body_ink, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.22)
        else:
            cv.add_text(kx + 0.012, c_top + kpi_h * 0.50, kw - 0.024, kpi_h * 0.44, it["body"], 10.4, cv.body_ink, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.24)
    if summary_card or len(card_items) == 1:
        sub_top = c_top + kpi_h + 0.026
        cv.draw_executive_panel(0.042, sub_top, 0.916, max(0.15, c_bot - sub_top), summary_card or card_items[0], cv.accent_hex)
    elif card_items:
        sub_top = c_top + kpi_h + 0.026
        sub_h = max(0.15, c_bot - sub_top)
        s_cols = min(len(card_items), 3)
        sw = (0.916 - gap_x * (s_cols - 1)) / s_cols
        for j, it in enumerate(card_items[:s_cols]):
            cv.draw_card(0.042 + j * (sw + gap_x), sub_top, sw, sub_h, it["heading"], it["body"], badge=it.get("badge") or f"0{j + 1}", subtitle=it.get("subtitle"), color_hex=cv.step_color(j, s_cols), tinted=(j == 0), body_pt=10.0, heading_pt=11.8)


def render_chart(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    c_spec = spec.get("chartSpec")
    if c_spec:
        m_items = [it for it in items if it.get("metric")][:4]
        other_items = [it for it in items if not it.get("metric")]
        call_card = summary_card or (other_items[0] if other_items else None)
        has_right = bool(m_items or call_card)
        chart_w = 0.545 if has_right else 0.916

        # 固定白底容器承载原生 PPT 图表，避免深色主题下默认坐标轴/数据标签与暗背景融在一起
        cv.add_box(0.042, c_top, chart_w, c_h, fill_hex="FFFFFF", border_hex="CBD5E1", rounded=cv.use_rounded, radius=0.03, border_pt=0.95, name="Canvas chart")
        unit_lbl = f"单位：{c_spec['unit']}" if c_spec.get("unit") else ""
        top_pad = 0.042 if unit_lbl else 0.016
        if unit_lbl:
            cv.add_text(0.058, c_top + 0.008, chart_w - 0.032, 0.032, unit_lbl, 8.8, rgb("64748B"), False, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)

        c_data = CategoryChartData()
        c_data.categories = list(c_spec["categories"])
        for sr in c_spec["series"]:
            c_data.add_series(sr["name"], [float(v) for v in sr["values"]])

        c_kind_map = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS, "donut": XL_CHART_TYPE.DOUGHNUT}
        ch_shape = cv.slide.shapes.add_chart(
            c_kind_map.get(c_spec.get("kind") or "column", XL_CHART_TYPE.COLUMN_CLUSTERED),
            int(0.054 * cv.width), int((c_top + top_pad) * cv.height), int((chart_w - 0.024) * cv.width), int((c_h - top_pad - 0.016) * cv.height), c_data,
        )
        ch_obj = ch_shape.chart
        ch_obj.has_title = False
        show_legend = len(c_spec["series"]) > 1 or c_spec.get("kind") == "donut"
        ch_obj.has_legend = show_legend
        if show_legend:
            ch_obj.legend.position = XL_LEGEND_POSITION.TOP
            ch_obj.legend.include_in_layout = False
            ch_obj.legend.font.size, ch_obj.legend.font.name = Pt(8.8 * cv.scale), cv.ea_font

        plot = ch_obj.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size, plot.data_labels.font.bold, plot.data_labels.font.color.rgb = Pt(8.2 * cv.scale), True, rgb("1E293B")

        if c_spec.get("kind") == "donut":
            pts_coll = plot.series[0].points
            for p_i in range(len(c_spec["categories"])):
                pts_coll[p_i].format.fill.solid()
                pts_coll[p_i].format.fill.fore_color.rgb = rgb(cv.palette[p_i % len(cv.palette)])
        else:
            for s_i, ser in enumerate(plot.series):
                s_col = cv.palette[s_i % len(cv.palette)]
                if c_spec.get("kind") == "line":
                    ser.format.line.color.rgb, ser.format.line.width = rgb(s_col), Pt(2.4)
                else:
                    ser.format.fill.solid()
                    ser.format.fill.fore_color.rgb = rgb(s_col)
            try:
                ch_obj.category_axis.tick_labels.font.size, ch_obj.category_axis.tick_labels.font.name = Pt(8.8 * cv.scale), cv.ea_font
                ch_obj.value_axis.tick_labels.font.size = Pt(8.4 * cv.scale)
                ch_obj.value_axis.has_major_gridlines = True
                ch_obj.value_axis.major_gridlines.format.line.color.rgb = rgb("E2E8F0")
            except Exception:
                pass

        if has_right:
            rx, rw, cur_ry = 0.604, 0.354, c_top
            if m_items:
                m_rows, m_cols = (len(m_items) + 1) // 2, (2 if len(m_items) >= 2 else 1)
                mgx, mgy = 0.014, 0.014
                mw, tot_mh = (rw - mgx * (m_cols - 1)) / m_cols, ((c_h * 0.43) if call_card else c_h)
                mh = (tot_mh - mgy * (m_rows - 1)) / m_rows
                for mi, mit in enumerate(m_items):
                    mx, my = rx + (mi % m_cols) * (mw + mgx), c_top + (mi // m_cols) * (mh + mgy)
                    m_col = cv.step_color(mi, len(m_items))
                    cv.add_box(mx, my, mw, mh, fill_hex=cv.tint_fill(m_col, 0.94), border_hex=m_col, rounded=cv.use_rounded, radius=0.06, border_pt=0.9, name="Canvas kpi")
                    cv.add_text(mx + 0.006, my + 0.008, mw - 0.012, mh * 0.46, mit["metric"], 16.8, rgb(m_col), True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
                    cv.add_text(mx + 0.006, my + mh * 0.48, mw - 0.012, mh * 0.48, f"{mit['heading']}\n{mit.get('body') or ''}".strip(), 8.4, cv.body_ink, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.18)
                cur_ry = c_top + tot_mh + 0.020
            if call_card:
                cv.draw_card(rx, cur_ry, rw, max(0.18, c_bot - cur_ry), call_card["heading"], call_card.get("body") or "", badge=call_card.get("badge") or "核心归因", subtitle=call_card.get("subtitle"), color_hex=cv.accent_hex, tinted=True, body_pt=9.6, heading_pt=11.6)
        return

    # 无结构化 chartSpec 时降级为胶囊横向对比条，从 metric/body 提取数值归一化条长
    bar_items = [it for it in items if it.get("metric") or _extract_numeric_score(it.get("body") or "") > 0] or items
    insight_cards = [summary_card] if summary_card else [it for it in items if it not in bar_items]
    chart_w = 0.535 if insight_cards else 0.916
    cv.add_box(0.042, c_top, chart_w, c_h, fill_hex=cv.surface_elevated, border_hex=cv.border_subtle, rounded=cv.use_rounded, radius=0.035, border_pt=0.95, name="Canvas chart")
    raw_vals = [_extract_numeric_score(it.get("metric") or it.get("body") or "") for it in bar_items]
    max_v = max(max(raw_vals, default=100.0), 1.0)
    n_b = max(1, len(bar_items))
    row_step = (c_h - 0.05) / n_b
    for bi, bit in enumerate(bar_items):
        by_r = c_top + 0.025 + bi * row_step
        b_col = cv.step_color(bi, n_b)
        val_str = bit.get("metric") or bit.get("badge") or f"{raw_vals[bi]:g}"
        ratio_v = max(0.12, min(1.0, (raw_vals[bi] / max_v) if raw_vals[bi] > 0 else (0.85 - bi * 0.14)))
        cv.add_text(0.062, by_r, chart_w - 0.14, row_step * 0.42, bit["heading"], 11.0, cv.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.BOTTOM)
        cv.add_text(0.042 + chart_w - 0.13, by_r, 0.11, row_step * 0.42, val_str, 11.5, rgb(b_col), True, PP_ALIGN.RIGHT, MSO_ANCHOR.BOTTOM, 1.0, "Arial")
        track_y, track_h, track_w = by_r + row_step * 0.48, min(0.032, row_step * 0.28), chart_w - 0.040
        cv.add_box(0.062, track_y, track_w, track_h, fill_hex=blend(cv.surface_card, "CBD5E1", 0.35), rounded=True, radius=0.45, name="Canvas track")
        cv.add_box(0.062, track_y, track_w * ratio_v, track_h, fill_hex=b_col, rounded=True, radius=0.45, name="Canvas bar")
        if bit.get("body"):
            cv.add_text(0.062, track_y + track_h + 0.004, track_w, row_step * 0.24, bit["body"], 8.8, cv.muted, False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP)
    if insight_cards:
        ix, iw, igap = 0.598, 0.360, 0.018
        ih = (c_h - igap * (len(insight_cards) - 1)) / len(insight_cards)
        for ii, ic in enumerate(insight_cards):
            cv.draw_card(ix, c_top + ii * (ih + igap), iw, ih, ic["heading"], ic.get("body") or "", badge=ic.get("badge") or "数据洞察", color_hex=cv.step_color(ii, len(insight_cards)), tinted=(ii == 0), body_pt=10.0, heading_pt=11.8)
