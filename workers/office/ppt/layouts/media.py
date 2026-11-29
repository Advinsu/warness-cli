"""Media slide layouts: 4 spatial image archetypes (side, top_banner, bento, overlay) + multi-image gallery."""
from typing import Any, Dict

from PIL import Image
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from common.utils import blend, rgb, visual_em
from ppt.canvas import SlideCanvas, image_stats


def render_image(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float, variant_seq: int) -> int:
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    has_items = len(items) > 0
    req_layout = spec.get("imageLayout") or "auto"
    with Image.open(spec["imagePath"]) as probe:
        img_ratio = probe.width / max(1, probe.height)
        _, is_white_diagram = image_stats(probe)

    if not has_items or spec.get("imageMarkers"):
        eff_layout = "side"
    elif req_layout != "auto":
        eff_layout = req_layout
    else:
        # 连续图文页按 variant_seq 轮换版式打破单调；白底示意图/图表仅用 side/bento，避免 overlay/cover 裁切掉图例或坐标轴
        eff_layout = ("side", "bento")[variant_seq % 2] if is_white_diagram else ("bento", "top_banner", "overlay", "side")[variant_seq % 4]
        variant_seq += 1

    if eff_layout == "top_banner" and has_items:
        ban_h = c_h * 0.47
        fit_m = spec.get("imageFit") or ("contain" if is_white_diagram else "cover")
        cv.draw_framed_picture(spec["imagePath"], spec["imageRelPath"], 0.042, c_top, 0.916, ban_h, caption_str=spec.get("caption", "") if is_white_diagram else "", fit_mode=fit_m, frame_mode=spec.get("imageFrame") or "auto")
        if spec.get("caption") and not is_white_diagram:
            cap_t = spec["caption"]
            cw_tag = min(0.55, max(0.18, (visual_em(cap_t) * 8.6 + 22.0) / cv.base_w_pt))
            cv.add_box(0.056, c_top + ban_h - 0.052, cw_tag, 0.038, fill_hex="0F172A", rounded=cv.use_rounded, radius=0.18, name="Canvas badge")
            cv.add_text(0.056, c_top + ban_h - 0.052, cw_tag, 0.038, cap_t, 8.5, rgb("E2E8F0"), False, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        row_y = c_top + ban_h + 0.022
        row_h = max(0.16, c_bot - row_y)
        n_c = min(len(items), 4)
        gx = 0.018
        cw = (0.916 - gx * (n_c - 1)) / n_c
        for i, it in enumerate(items[:n_c]):
            cv.draw_card(0.042 + i * (cw + gx), row_y, cw, row_h, it["heading"], it["body"], badge=it.get("badge") or f"0{i + 1}", subtitle=it.get("subtitle"), color_hex=cv.step_color(i, n_c), tinted=(i == 0), body_pt=9.8, heading_pt=11.6)

    elif eff_layout == "bento" and len(items) >= 2:
        top_h = c_h * 0.56
        right = spec.get("imageSide") == "right"
        vis_w, feat_w = 0.565, 0.331
        vis_x = (0.042 + feat_w + 0.020) if right else 0.042
        feat_x = 0.042 if right else (0.042 + vis_w + 0.020)
        fit_m = spec.get("imageFit") or ("contain" if is_white_diagram else ("cover" if img_ratio > 1.2 else "contain"))
        cv.draw_framed_picture(spec["imagePath"], spec["imageRelPath"], vis_x, c_top, vis_w, top_h, caption_str=spec.get("caption", ""), fit_mode=fit_m, frame_mode=spec.get("imageFrame") or "auto")
        hero_it = items[0]
        if hero_it.get("metric"):
            cv.add_box(feat_x, c_top, feat_w, top_h, fill_hex=cv.tint_fill(cv.accent_hex, 0.92), border_hex=cv.accent_hex, rounded=cv.use_rounded, radius=cv.card_rad, border_pt=1.05)
            if hero_it.get("badge"):
                bw_f = min(feat_w * 0.55, max(0.068, (visual_em(hero_it["badge"]) * 9.0 + 16.0) / cv.base_w_pt))
                cv.add_box(feat_x + 0.016, c_top + 0.018, bw_f, 0.040, fill_hex=cv.accent_hex, rounded=cv.use_rounded, radius=0.25, name="Canvas badge")
                cv.add_text(feat_x + 0.016, c_top + 0.018, bw_f, 0.040, hero_it["badge"], 8.8, cv.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            cv.add_text(feat_x + 0.016, c_top + top_h * 0.18, feat_w - 0.032, top_h * 0.34, hero_it["metric"], 26.0, cv.accent, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
            cv.add_text(feat_x + 0.016, c_top + top_h * 0.52, feat_w - 0.032, top_h * 0.16, hero_it["heading"], 12.2, cv.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
            cv.add_text(feat_x + 0.016, c_top + top_h * 0.69, feat_w - 0.032, top_h * 0.27, hero_it.get("body") or "", 9.8, cv.body_ink, False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.22, rich=True)
        else:
            cv.draw_card(feat_x, c_top, feat_w, top_h, hero_it["heading"], hero_it["body"], badge=hero_it.get("badge") or "核心亮点", subtitle=hero_it.get("subtitle"), color_hex=cv.accent_hex, tinted=True, body_pt=10.2, heading_pt=12.2)
        rest = items[1:5]
        bot_y, bot_h = c_top + top_h + 0.022, max(0.15, c_bot - (c_top + top_h + 0.022))
        gx = 0.018
        rcw = (0.916 - gx * (len(rest) - 1)) / len(rest)
        for r_i, rit in enumerate(rest):
            cv.draw_card(0.042 + r_i * (rcw + gx), bot_y, rcw, bot_h, rit["heading"], rit["body"], badge=rit.get("badge") or f"0{r_i + 2}", subtitle=rit.get("subtitle"), color_hex=cv.step_color(r_i + 1, len(items)), tinted=False, left_stripe=True, body_pt=9.8, heading_pt=11.6)

    elif eff_layout == "overlay" and has_items and not is_white_diagram:
        cv.draw_framed_picture(spec["imagePath"], spec["imageRelPath"], 0.042, c_top, 0.916, c_h, caption_str="", fit_mode="cover", frame_mode="dark")
        dock_right = spec.get("imageSide") == "left"
        dock_w = 0.405
        dock_x = (0.958 - dock_w - 0.022) if dock_right else (0.042 + 0.022)
        dock_y, dock_h = c_top + 0.028, c_h - 0.056
        cv.add_box(dock_x, dock_y, dock_w, dock_h, fill_hex="0F172A", border_hex=cv.accent_hex, rounded=cv.use_rounded, radius=cv.card_rad, border_pt=1.1, name="Canvas dock")
        cv.add_box(dock_x, dock_y, dock_w, 0.010, fill_hex=cv.accent_hex, name="Canvas stripe")
        n_d = min(len(items), 3)
        slot_h = (dock_h - 0.036) / n_d
        for d_i, dit in enumerate(items[:n_d]):
            sy = dock_y + 0.020 + d_i * slot_h
            b_lbl = str(dit.get("badge") or f"0{d_i + 1}").strip()
            cv.add_text(dock_x + 0.018, sy, dock_w - 0.036, 0.040, f"{b_lbl}  ·  {dit['heading']}", 11.4, rgb(blend(cv.accent_hex, "FFFFFF", 0.35)), True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
            cv.add_text(dock_x + 0.018, sy + 0.042, dock_w - 0.036, slot_h - 0.050, dit.get("body") or "", 9.6, rgb("E2E8F0"), False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.22)
            if d_i < n_d - 1:
                cv.add_rule(dock_x + 0.018, sy + slot_h - 0.006, dock_w - 0.036, color_hex="334155", pt_w=0.7, dashed=True)
    else:
        right = spec.get("imageSide") == "right"
        img_w = 0.505 if has_items else 0.916
        img_x = 0.453 if (right and has_items) else 0.042
        cv.draw_framed_picture(spec["imagePath"], spec["imageRelPath"], img_x, c_top, img_w, c_h, caption_str=spec.get("caption", ""), fit_mode=spec.get("imageFit") or "contain", frame_mode=spec.get("imageFrame") or "auto", markers=spec.get("imageMarkers"))
        if has_items:
            cards_x, cards_w = (0.042 if right else 0.566), 0.392
            if len(items) >= 4:
                gap = 0.013
                rh = (c_h - gap * (len(items) - 1)) / len(items)
                for i, item in enumerate(items):
                    cv.draw_compact_row(cards_x, c_top + i * (rh + gap), cards_w, rh, i + 1, item, cv.step_color(i, len(items)), tinted=(i % 2 == 1))
            else:
                gap = 0.018
                card_h = (c_h - gap * (len(items) - 1)) / len(items)
                for i, item in enumerate(items):
                    badge_txt = item.get("badge") or (f"{i + 1:02d}" if spec.get("imageMarkers") or len(items) > 1 else None)
                    cv.draw_card(cards_x, c_top + i * (card_h + gap), cards_w, card_h, item["heading"], item["body"], badge=badge_txt, subtitle=item.get("subtitle"), color_hex=cv.step_color(i, len(items)), tinted=(i == 0 or len(items) == 3), body_pt=10.2, heading_pt=12.0)

    return variant_seq


def render_gallery(cv: SlideCanvas, spec: Dict[str, Any], c_top: float, c_bot: float):
    c_h = max(0.20, c_bot - c_top)
    items = spec.get("items") or []
    summary_card = spec.get("summaryCard")
    n_g = max(1, min(4, len(items)))
    g_items = items[:n_g]
    gal_h = (c_h * 0.68) if summary_card else c_h
    gx = 0.020
    gw = (0.916 - gx * (n_g - 1)) / n_g
    for gi, git in enumerate(g_items):
        cx = 0.042 + gi * (gw + gx)
        g_col = cv.step_color(gi, n_g)
        cv.add_box(cx, c_top, gw, gal_h, fill_hex=cv.surface_elevated, border_hex=cv.border_subtle, rounded=cv.use_rounded, radius=cv.card_rad, border_pt=0.95, name="Canvas gallery")
        img_h = gal_h * (0.56 if n_g == 2 else 0.48)
        if git.get("imagePath"):
            with Image.open(git["imagePath"]) as gim:
                _, g_white_diag = image_stats(gim)
            cv.draw_framed_picture(git["imagePath"], git.get("imageRelPath") or "", cx + 0.008, c_top + 0.008, gw - 0.016, img_h - 0.008, caption_str="", fit_mode="contain" if g_white_diag else "cover", frame_mode="light" if g_white_diag else "auto")
        else:
            cv.add_box(cx + 0.008, c_top + 0.008, gw - 0.016, img_h - 0.008, fill_hex=cv.tint_fill(g_col, 0.90), rounded=cv.use_rounded, radius=cv.card_rad, name="Canvas frame")
        txt_top = c_top + img_h + 0.014
        cv.add_box(cx + 0.014, c_top + img_h + 0.004, gw * 0.28, 0.006, fill_hex=g_col, name="Canvas stripe")
        b_tag = git.get("metric") or git.get("badge")
        if b_tag:
            cv.add_text(cx + 0.014, txt_top, gw - 0.028, 0.040, str(b_tag), 13.0 if git.get("metric") else 9.5, rgb(g_col), True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
            txt_top += 0.040
        cv.add_text(cx + 0.014, txt_top, gw - 0.028, 0.046, git["heading"], 11.8, cv.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.12)
        txt_top += 0.048
        cv.add_text(cx + 0.014, txt_top, gw - 0.028, max(0.04, (c_top + gal_h) - txt_top - 0.012), git.get("body") or "", 9.6, cv.body_ink, False, PP_ALIGN.LEFT, MSO_ANCHOR.TOP, 1.22, rich=True)
    if summary_card:
        cv.draw_executive_panel(0.042, c_top + gal_h + 0.022, 0.916, c_h - gal_h - 0.022, summary_card, cv.accent_hex)
