"""Hero visual canvas layouts: 3-pane showcase schematic, hub/layered architecture diagram, and milestone timeline."""
import re
from typing import Any, Dict

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from common.utils import blend, rgb, visual_em
from ppt.canvas import SlideCanvas, split_body_lines


def render_showcase(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    win_spec = spec.get("showcase") or {}
    ux, uy, uw, uh = 0.042, c_top, 0.545, c_h
    win_title = win_spec.get("windowTitle") or spec.get("caption") or spec["title"]

    if spec.get("imagePath"):
        cv.draw_framed_picture(spec["imagePath"], spec["imageRelPath"], ux, uy, uw, uh, caption_str=win_title, fit_mode="contain", frame_mode="window")
    else:
        cv.add_box(ux, uy, uw, uh, fill_hex="FFFFFF", border_hex="CBD5E1", rounded=cv.use_rounded, radius=0.025, border_pt=1.0, name="Canvas window")
        bar_h = 0.056
        cv.add_box(ux, uy, uw, bar_h, fill_hex="1E293B", rounded=cv.use_rounded, radius=0.025, name="Canvas chrome")
        cv.add_text(ux + 0.014, uy, uw - 0.028, bar_h, f"● ● ●   {win_title}", 9.2, cv.white, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)

        pane_y, pane_h = uy + bar_h + 0.012, max(0.15, uh - bar_h - 0.022)
        lp_w, cp_w = uw * 0.245, uw * 0.445
        rp_w = uw - lp_w - cp_w - 0.032

        lp_x = ux + 0.008
        cv.add_box(lp_x, pane_y, lp_w, pane_h, fill_hex="F8FAFC", border_hex="E2E8F0", border_pt=0.75, name="Canvas pane")
        lp_lines = win_spec.get("leftLines") or ["▸ 全景总览", "▾ 核心模块", "  • 子项 01", "  • 子项 02", "▸ 关联模块"]
        cv.add_text(lp_x + 0.007, pane_y + 0.008, lp_w - 0.014, 0.052, win_spec.get("leftTitle") or "目录导航", 8.0, cv.accent, True, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.15)
        cv.add_text(lp_x + 0.007, pane_y + 0.066, lp_w - 0.014, pane_h - 0.074, "\n".join(lp_lines[:8]), 7.6, rgb("334155"), False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.30, rich=True)

        cp_x = lp_x + lp_w + 0.008
        cv.add_box(cp_x, pane_y, cp_w, pane_h, fill_hex="FFFFFF", border_hex="E2E8F0", border_pt=0.75, name="Canvas pane")
        cv.add_text(cp_x + 0.006, pane_y + 0.008, cp_w - 0.012, 0.036, win_spec.get("centerTitle") or "核心关联拓扑视图", 7.8, rgb("64748B"), False, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        c_nodes = win_spec.get("centerNodes") or ["顶层模块", "核心枢纽节点", "支撑要素 A", "关联资源 B"]
        mid_cx = cp_x + cp_w / 2
        n0_y, n1_y, n2_y, nh = pane_y + pane_h * 0.16, pane_y + pane_h * 0.44, pane_y + pane_h * 0.73, pane_h * 0.15
        cv.add_box(mid_cx - 0.0015, n0_y + nh, 0.003, n1_y - (n0_y + nh), fill_hex=cv.accent_hex, name="Canvas conn")
        bus_yy = n1_y + nh + (n2_y - (n1_y + nh)) * 0.50
        cv.add_box(mid_cx - 0.0015, n1_y + nh, 0.003, bus_yy - (n1_y + nh), fill_hex=cv.accent_hex, name="Canvas conn")
        leaves_n = c_nodes[2:4] if len(c_nodes) >= 3 else ["关联要素"]
        if len(leaves_n) >= 2:
            lx_a, lx_b = cp_x + cp_w * 0.26, cp_x + cp_w * 0.74
            cv.add_box(lx_a, bus_yy, lx_b - lx_a, 0.003, fill_hex=cv.accent_hex, name="Canvas conn")
            cv.add_box(lx_a - 0.0015, bus_yy, 0.003, n2_y - bus_yy, fill_hex=cv.palette[1], name="Canvas conn")
            cv.add_box(lx_b - 0.0015, bus_yy, 0.003, n2_y - bus_yy, fill_hex=cv.palette[2], name="Canvas conn")
        nw0 = cp_w * 0.74
        cv.add_box(mid_cx - nw0 / 2, n0_y, nw0, nh, fill_hex=cv.palette[1], rounded=True, radius=0.14, name="Canvas node")
        cv.add_text(mid_cx - nw0 / 2 + 0.005, n0_y, nw0 - 0.010, nh, c_nodes[0], 8.0, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.08)
        if len(c_nodes) >= 2:
            nw1 = cp_w * 0.84
            cv.add_box(mid_cx - nw1 / 2, n1_y, nw1, nh * 1.08, fill_hex=cv.accent_hex, rounded=True, radius=0.14, name="Canvas node")
            cv.add_text(mid_cx - nw1 / 2 + 0.005, n1_y, nw1 - 0.010, nh * 1.08, c_nodes[1], 8.2, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.08)
        if len(leaves_n) == 1:
            cv.add_box(mid_cx - nw0 / 2, n2_y, nw0, nh, fill_hex=blend(cv.palette[1], "FFFFFF", 0.92), border_hex=cv.palette[1], rounded=True, radius=0.12, name="Canvas node")
            cv.add_text(mid_cx - nw0 / 2 + 0.005, n2_y, nw0 - 0.010, nh, leaves_n[0], 7.6, rgb(cv.palette[1]), True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        else:
            lw_s = cp_w * 0.43
            for li_s, l_txt in enumerate(leaves_n[:2]):
                l_col = cv.palette[1 + li_s]
                lx_s = (cp_x + 0.012) if li_s == 0 else (cp_x + cp_w - lw_s - 0.012)
                cv.add_box(lx_s, n2_y, lw_s, nh, fill_hex=blend(l_col, "FFFFFF", 0.92), border_hex=l_col, rounded=True, radius=0.12, name="Canvas node")
                cv.add_text(lx_s + 0.004, n2_y, lw_s - 0.008, nh, l_txt, 7.5, rgb(l_col), True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.08)

        rp_x = cp_x + cp_w + 0.008
        cv.add_box(rp_x, pane_y, rp_w, pane_h, fill_hex=blend(cv.accent_hex, "FFFFFF", 0.94), border_hex=blend(cv.accent_hex, "FFFFFF", 0.72), border_pt=0.75, name="Canvas pane")
        rp_lines = win_spec.get("rightLines") or ["状态：已核验", "来源：原始依据锚定"]
        cv.add_text(rp_x + 0.007, pane_y + 0.008, rp_w - 0.014, 0.052, win_spec.get("rightTitle") or "详情与溯源证据", 8.0, cv.accent, True, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.15)
        cv.add_text(rp_x + 0.007, pane_y + 0.066, rp_w - 0.014, pane_h - 0.074, "\n".join(rp_lines[:7]), 7.5, rgb("334155"), False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.26, rich=True)

    rx, rw, cur_ry = 0.604, 0.354, c_top
    m_items = [it for it in items if it.get("metric")][:4]
    c_items = [it for it in items if not it.get("metric")]
    call_card = summary_card or (c_items[0] if c_items else None)
    if m_items:
        m_rows, m_cols = (len(m_items) + 1) // 2, (2 if len(m_items) >= 2 else 1)
        mgx, mgy = 0.014, 0.014
        mw, tot_mh = (rw - mgx * (m_cols - 1)) / m_cols, ((c_h * 0.44) if call_card else c_h)
        mh = (tot_mh - mgy * (m_rows - 1)) / m_rows
        for mi, mit in enumerate(m_items):
            mx, my = rx + (mi % m_cols) * (mw + mgx), c_top + (mi // m_cols) * (mh + mgy)
            cv.add_box(mx, my, mw, mh, fill_hex=cv.surface_elevated, border_hex=cv.border_subtle, rounded=cv.use_rounded, radius=0.06, border_pt=0.9, name="Canvas kpi")
            cv.add_text(mx + 0.006, my + 0.008, mw - 0.012, mh * 0.46, mit["metric"], 17.5, cv.accent, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
            cv.add_text(mx + 0.006, my + mh * 0.48, mw - 0.012, mh * 0.48, f"{mit['heading']}\n{mit.get('body') or ''}".strip(), 8.5, cv.body_ink, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.18)
        cur_ry = c_top + tot_mh + 0.020
    if call_card:
        cv.draw_card(rx, cur_ry, rw, max(0.18, c_bot - cur_ry), call_card["heading"], call_card.get("body") or "", badge=call_card.get("badge") or "关键发现", subtitle=call_card.get("subtitle"), color_hex=cv.accent_hex, tinted=True, body_pt=9.6, heading_pt=11.6)


def render_diagram(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    d_style = spec.get("diagramStyle") or "hub"
    has_side = (summary_card is not None) or (len(items) >= 5 and d_style == "hub")
    diag_items = items if summary_card is not None else (items[:-1] if has_side else items)
    side_item = summary_card if summary_card is not None else (items[-1] if has_side else None)
    diag_w, dx = (0.562 if side_item else 0.916), 0.042

    if d_style == "layered":
        n_layers = max(1, len(diag_items))
        lgap = 0.018
        lh = (c_h - lgap * (n_layers - 1)) / n_layers
        for li, layer in enumerate(diag_items):
            ly, l_col = c_top + li * (lh + lgap), cv.step_color(li, n_layers)
            cv.add_box(dx, ly, diag_w, lh, fill_hex=cv.tint_fill(l_col, 0.95), border_hex=l_col, rounded=cv.use_rounded, radius=0.05, border_pt=0.95, name="Canvas layer")
            lbl_w = min(0.165, diag_w * 0.26)
            cv.add_box(dx, ly, lbl_w, lh, fill_hex=l_col, rounded=cv.use_rounded, radius=0.05, name="Canvas layerhead")
            l_tag = f"{layer.get('badge') + chr(10) if layer.get('badge') else ''}{layer['heading']}"
            cv.add_text(dx + 0.008, ly + 0.006, lbl_w - 0.016, lh - 0.012, l_tag, 10.6, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.15)
            mods = [m.strip() for m in re.split(r"[；;｜|\n]", layer.get("body") or "") if m.strip()]
            mx0, mw_avail = dx + lbl_w + 0.014, diag_w - lbl_w - 0.026
            if len(mods) >= 2:
                m_cols, mg = min(len(mods), 4), 0.010
                mcw = (mw_avail - mg * (m_cols - 1)) / m_cols
                for mi, mod_txt in enumerate(mods[:m_cols]):
                    cv.add_box(mx0 + mi * (mcw + mg), ly + lh * 0.16, mcw, lh * 0.68, fill_hex=cv.surface_elevated, border_hex=cv.tint_border(l_col, 0.60), rounded=cv.use_rounded, radius=0.10, border_pt=0.85, name="Canvas chip")
                    cv.add_text(mx0 + mi * (mcw + mg) + 0.006, ly + lh * 0.16, mcw - 0.012, lh * 0.68, mod_txt, 9.5, cv.ink, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.15)
            else:
                cv.add_text(mx0, ly + 0.008, mw_avail, lh - 0.016, layer.get("body") or "", 10.2, cv.body_ink, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.22, rich=True)
    elif len(diag_items) >= 3:
        top_node, hub_node, leaves = diag_items[0], diag_items[1], diag_items[2:]
        top_h, hub_h, leaf_h = c_h * 0.22, c_h * 0.26, c_h * 0.35
        top_w, hub_w = diag_w * 0.80, diag_w * 0.72
        top_x, hub_x, mid_x = dx + (diag_w - top_w) / 2, dx + (diag_w - hub_w) / 2, dx + diag_w / 2
        hub_y, leaf_y = c_top + top_h + c_h * 0.08, c_top + c_h - leaf_h
        cv.add_box(mid_x - 0.002, c_top + top_h, 0.004, hub_y - (c_top + top_h), fill_hex=cv.palette[1], name="Canvas conn")
        bus_y = hub_y + hub_h + (leaf_y - (hub_y + hub_h)) * 0.48
        cv.add_box(mid_x - 0.002, hub_y + hub_h, 0.004, bus_y - (hub_y + hub_h), fill_hex=cv.accent_hex, name="Canvas conn")

        cv.add_box(top_x, c_top, top_w, top_h, fill_hex=cv.palette[1], rounded=cv.use_rounded, radius=0.07, name="Canvas node")
        cv.add_text(top_x + 0.012, c_top + 0.008, top_w - 0.024, top_h * 0.48, top_node["heading"], 12.0, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        cv.add_text(top_x + 0.012, c_top + top_h * 0.50, top_w - 0.024, top_h * 0.44, top_node["body"], 9.6, rgb("E2E8F0"), False, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

        cv.add_box(hub_x, hub_y, hub_w, hub_h, fill_hex=cv.accent_hex, rounded=cv.use_rounded, radius=0.07, name="Canvas node")
        cv.add_text(hub_x + 0.012, hub_y + 0.010, hub_w - 0.024, hub_h * 0.44, hub_node["heading"], 13.2, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        cv.add_text(hub_x + 0.012, hub_y + hub_h * 0.48, hub_w - 0.024, hub_h * 0.46, hub_node["body"], 9.8, rgb(blend(cv.accent_hex, "FFFFFF", 0.90)), False, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.18)

        l_cols, lgap = len(leaves), 0.014
        lw = (diag_w - lgap * (l_cols - 1)) / l_cols
        if l_cols > 1:
            cv.add_box(dx + lw / 2, bus_y, (l_cols - 1) * (lw + lgap), 0.004, fill_hex=cv.accent_hex, name="Canvas conn")
        for li, lf in enumerate(leaves):
            lx = dx + li * (lw + lgap)
            l_col = cv.palette[(li + 1) % 3]
            cv.add_box(lx + lw / 2 - 0.002, bus_y, 0.004, leaf_y - bus_y, fill_hex=l_col, name="Canvas conn")
            cv.add_box(lx, leaf_y, lw, leaf_h, fill_hex=cv.tint_fill(l_col, 0.945), border_hex=l_col, rounded=cv.use_rounded, radius=0.06, border_pt=1.0, name="Canvas node")
            cv.add_text(lx + 0.008, leaf_y + 0.010, lw - 0.016, leaf_h * 0.30, lf["heading"], 11.0, rgb(l_col), True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            lf_sub = (lf.get("subtitle") or "").strip()
            if lf_sub:
                cv.add_text(lx + 0.006, leaf_y + leaf_h * 0.32, lw - 0.012, leaf_h * 0.20, lf_sub, 8.8, cv.ink, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
                cv.add_text(lx + 0.008, leaf_y + leaf_h * 0.52, lw - 0.016, leaf_h * 0.44, lf["body"], 9.2, cv.body_ink, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.20)
            else:
                cv.add_text(lx + 0.008, leaf_y + leaf_h * 0.36, lw - 0.016, leaf_h * 0.58, lf["body"], 9.4, cv.body_ink, False, PP_ALIGN.CENTER, MSO_ANCHOR.TOP, 1.22)
    else:
        for i, it in enumerate(diag_items):
            bh = (c_h - 0.02 * (len(diag_items) - 1)) / max(len(diag_items), 1)
            cv.draw_card(dx, c_top + i * (bh + 0.02), diag_w, bh, it["heading"], it["body"], badge=it.get("badge"), color_hex=cv.palette[i % len(cv.palette)], tinted=True)

    if side_item is not None:
        # 侧栏卡片按正文估算高度动态收紧，避免短文案被拉成半空的高卡片触发 QA 稀疏告警
        side_lines = split_body_lines(side_item.get("body") or "")
        est_wrapped = sum(max(1, int((visual_em(ln) * 10.2) / (0.305 * cv.base_w_pt) + 0.999)) for ln in side_lines)
        side_h = min(c_h, max(0.36, 0.13 + est_wrapped * 0.046 + len(side_lines) * 0.012))
        side_y = c_top if side_h >= c_h * 0.90 else c_top + (c_h - side_h) * 0.36
        cv.draw_card(0.622, side_y, 0.336, side_h, side_item["heading"], side_item.get("body") or "", badge=side_item.get("badge") or "核心准则", subtitle=side_item.get("subtitle"), color_hex=cv.accent_hex, tinted=False, body_pt=10.1, heading_pt=12.0, force_bullets=True)


def render_timeline(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    n_ms = max(1, min(6, len(items)))
    ms_items = items[:n_ms]
    tl_avail_h = (c_h * 0.64) if summary_card else c_h
    axis_y = c_top + 0.088
    cv.add_box(0.062, axis_y, 0.876, 0.006, fill_hex=blend(cv.accent_hex, "CBD5E1", 0.55), rounded=True, radius=0.5, name="Canvas track")
    gap_x = 0.016
    cw = (0.916 - gap_x * (n_ms - 1)) / n_ms
    card_top = axis_y + 0.052
    max_b_len = max((len(it.get("body") or "") for it in ms_items), default=0)
    est_card_h = min(tl_avail_h - 0.145, max(0.30, 0.18 + (max_b_len / max(8.0, cw * 52.0)) * 0.050))
    for idx_m, mit in enumerate(ms_items):
        mx = 0.042 + idx_m * (cw + gap_x)
        mcx, m_col = mx + cw / 2, cv.step_color(idx_m, n_ms)
        tag_txt = str(mit.get("badge") or f"阶段 {idx_m + 1}").strip()
        pw_t = min(cw * 0.88, max(0.072, (visual_em(tag_txt) * 9.2 + 18.0) / cv.base_w_pt))
        cv.add_box(mcx - pw_t / 2, c_top + 0.012, pw_t, 0.046, fill_hex=m_col, rounded=True, radius=0.30, name="Canvas badge")
        cv.add_text(mcx - pw_t / 2, c_top + 0.012, pw_t, 0.046, tag_txt, 9.4, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
        nd_h = 0.036
        # 按页面高宽比折算水平直径，保证时间轴节点在 16:9 画布上呈正圆而非椭圆
        nd_w = nd_h * (cv.height / cv.width)
        nd = cv.slide.shapes.add_shape(MSO_SHAPE.OVAL, int((mcx - nd_w / 2) * cv.width), int((axis_y + 0.003 - nd_h / 2) * cv.height), int(nd_w * cv.width), int(nd_h * cv.height))
        nd.name = "Canvas node"
        nd.fill.solid()
        nd.fill.fore_color.rgb, nd.line.color.rgb, nd.line.width = rgb(m_col), cv.white, Pt(2.0)
        cv.add_box(mcx - 0.0015, axis_y + nd_h / 2, 0.003, card_top - (axis_y + nd_h / 2), fill_hex=m_col, name="Canvas conn")
        cv.draw_card(mx, card_top, cw, est_card_h, mit["heading"], mit.get("body") or "", badge=None, subtitle=mit.get("subtitle"), color_hex=m_col, tinted=(idx_m % 2 == 0), body_pt=9.6 if n_ms >= 5 else 10.0, heading_pt=11.5)
    if summary_card:
        p_top = card_top + est_card_h + 0.024
        cv.draw_executive_panel(0.042, p_top, 0.916, max(0.14, c_bot - p_top), summary_card, cv.accent_hex)
