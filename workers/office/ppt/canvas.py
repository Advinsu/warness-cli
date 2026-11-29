"""SlideCanvas: Object-oriented drawing & micro-typography context for a single PowerPoint slide."""
import re
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree
from PIL import Image, ImageStat
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from common.utils import blend, rgb, visual_em
from ppt.pictures import mark_picture


def set_ea_font(run, ea_font: str, latin_font: Optional[str] = None):
    # OOXML 区分西文（a:latin）与东亚（a:ea）字体槽，仅设 run.font.name 时中文会回退默认宋体
    run.font.name = latin_font or ea_font
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", ea_font)


def split_body_lines(raw: str) -> List[str]:
    if not raw:
        return []
    parts = [line.strip() for line in str(raw).replace("\r\n", "\n").split("\n") if line.strip()]
    # 单段长文本若用中文分号并列了 2-4 个要点，自动拆行以防卡片内出现密不透风的文字墙
    if len(parts) == 1 and "；" in parts[0] and len(parts[0]) > 34:
        sub = [s.strip() for s in parts[0].split("；") if s.strip()]
        if 2 <= len(sub) <= 4:
            return sub
    return parts


def parse_rich_segments(line: str, prefix: str = "") -> List[Tuple[str, bool, bool]]:
    raw = str(line or "").strip()
    if not raw:
        return []
    if "**" in raw:
        segs = [(prefix, True, False)] if prefix else []
        for p in re.split(r"(\*\*[^*]+\*\*)", raw):
            if p:
                is_b = p.startswith("**") and p.endswith("**") and len(p) > 4
                segs.append((p[2:-2] if is_b else p, is_b, False))
        return segs
    m_bracket = re.match(r"^(【[^】]{1,12}】)([^：:]{0,12}[：:])?(.*)$", raw)
    if m_bracket:
        segs = [(prefix, True, False)] if prefix else []
        segs.append((m_bracket.group(1), True, True))
        if m_bracket.group(2):
            segs.append((m_bracket.group(2), True, False))
        if m_bracket.group(3):
            segs.append((m_bracket.group(3), False, False))
        return segs
    m_colon = re.match(r"^((?:\d+[\.\、]\s*)?[^：:\s][^：:]{1,13}[：:])(\s*.+)$", raw)
    if m_colon:
        segs = [(prefix, False, False)] if prefix else []
        segs.append((m_colon.group(1), True, False))
        segs.append((m_colon.group(2), False, False))
        return segs
    return ([(prefix, False, False), (raw, False, False)] if prefix else [(raw, False, False)])


def image_stats(img: Image.Image) -> Tuple[bool, bool]:
    # 采样全图均亮度与四角均亮度，区分“暗底截图”与“白底图表/文档”，供画框自动选配深/浅衬底
    try:
        thumb = img.convert("RGB").resize((48, 48))
        r, g, b = ImageStat.Stat(thumb).mean[:3]
        luma = 0.299 * r + 0.587 * g + 0.114 * b
        c_px = [thumb.getpixel((2, 2)), thumb.getpixel((45, 2)), thumb.getpixel((2, 45)), thumb.getpixel((45, 45))]
        corner_luma = sum(0.299 * p[0] + 0.587 * p[1] + 0.114 * p[2] for p in c_px) / 4.0
        return luma < 88.0, corner_luma > 238.0
    except Exception:
        return False, False


class SlideCanvas:
    def __init__(self, slide, theme_ctx: Dict[str, Any], safe_bottom: float):
        self.slide = slide
        self.width: int = theme_ctx["width"]
        self.height: int = theme_ctx["height"]
        self.scale: float = theme_ctx["scale"]
        self.base_w_pt: float = theme_ctx["base_w_pt"]
        self.base_h_pt: float = theme_ctx["base_h_pt"]
        self.ea_font: str = theme_ctx["ea_font"]
        self.is_dark_theme: bool = theme_ctx["is_dark_theme"]
        self.content_bg_hex: str = theme_ctx["content_bg_hex"]
        self.use_rounded: bool = theme_ctx["use_rounded"]
        self.card_rad: float = theme_ctx["card_rad"]
        self.header_right_lim: float = theme_ctx["header_right_lim"]
        self.accent_hex: str = theme_ctx["accent_hex"]
        self.palette: List[str] = theme_ctx["palette"]
        self.accent = rgb(self.accent_hex)
        self.ink = rgb("F8FAFC" if self.is_dark_theme else "1E293B")
        self.body_ink = rgb("CBD5E1" if self.is_dark_theme else "334155")
        self.muted = rgb("94A3B8" if self.is_dark_theme else "64748B")
        self.white = rgb("FFFFFF")
        self.surface_card = blend(self.content_bg_hex, "FFFFFF", 0.075) if self.is_dark_theme else "F8FAFC"
        self.surface_elevated = blend(self.content_bg_hex, "FFFFFF", 0.115) if self.is_dark_theme else "FFFFFF"
        self.border_subtle = blend(self.content_bg_hex, "FFFFFF", 0.22) if self.is_dark_theme else "D8E0EA"
        self.rule_subtle = blend(self.content_bg_hex, "FFFFFF", 0.16) if self.is_dark_theme else "E2E8F0"
        self.safe_bottom = safe_bottom

    def tint_fill(self, c_hex: str, light_w: float = 0.935) -> str:
        return blend(self.content_bg_hex, c_hex, 0.20) if self.is_dark_theme else blend(c_hex, "FFFFFF", light_w)

    def tint_border(self, c_hex: str, light_w: float = 0.72) -> str:
        return blend(self.content_bg_hex, c_hex, 0.55) if self.is_dark_theme else blend(c_hex, "FFFFFF", light_w)

    def step_color(self, idx: int, total: int) -> str:
        if total >= 5:
            rhythm = [self.palette[0], self.palette[1], self.palette[0], self.palette[1], self.palette[2]]
            return rhythm[idx % len(rhythm)]
        return self.palette[idx % min(len(self.palette), 4)]

    def add_box(self, x, y, w, h, fill_hex=None, border_hex=None, rounded=False, radius=0.04, border_pt=0.9, dashed=False, name=None):
        sh = self.slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
            int(x * self.width), int(y * self.height), max(1, int(w * self.width)), max(1, int(h * self.height)),
        )
        if name:
            sh.name = name
        if rounded:
            try:
                sh.adjustments[0] = radius
            except Exception:
                pass
        if fill_hex:
            sh.fill.solid()
            sh.fill.fore_color.rgb = rgb(fill_hex)
        else:
            sh.fill.background()
        if border_hex:
            sh.line.color.rgb = rgb(border_hex)
            sh.line.width = Pt(border_pt)
            if dashed:
                ln = sh._element.spPr.find(qn("a:ln"))
                if ln is not None:
                    etree.SubElement(ln, qn("a:prstDash")).set("val", "sysDash")
        else:
            sh.line.fill.background()
        return sh

    def add_rule(self, x, y, w, color_hex=None, pt_w=0.85, dashed=False):
        c = color_hex or self.border_subtle
        return self.add_box(x, y, w, 0.002, fill_hex=None if dashed else c, border_hex=c if dashed else None, border_pt=pt_w, dashed=dashed, name="Canvas rule")

    def add_text(self, x, y, w, h, value, pt_size, color=None, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.24, latin_font=None, pad_pt=(0, 0, 0, 0), rich=False, accent_rgb=None):
        fg = color if color is not None else self.ink
        acc = accent_rgb if accent_rgb is not None else self.accent
        box = self.slide.shapes.add_textbox(int(x * self.width), int(y * self.height), max(1, int(w * self.width)), max(1, int(h * self.height)))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = Pt(pad_pt[0]), Pt(pad_pt[1]), Pt(pad_pt[2]), Pt(pad_pt[3])
        tf.vertical_anchor = anchor
        for idx, ln in enumerate(str(value or "").split("\n")):
            para = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            para.alignment = align
            para.line_spacing = line_spacing
            if rich and not bold:
                for s_txt, s_bold, s_acc in (parse_rich_segments(ln) or [(ln, False, False)]):
                    run = para.add_run()
                    run.text = s_txt
                    run.font.size = Pt(pt_size * self.scale)
                    run.font.bold = s_bold
                    run.font.color.rgb = acc if s_acc else (self.ink if s_bold else fg)
                    set_ea_font(run, self.ea_font, latin_font)
            else:
                run = para.add_run()
                run.text = ln
                run.font.size = Pt(pt_size * self.scale)
                run.font.bold = bold
                run.font.color.rgb = fg
                set_ea_font(run, self.ea_font, latin_font)
        return box

    def draw_header(self, section_str: str, title_str: str, lead_str: str = "") -> float:
        # 标题右边界受 header_right_lim 约束，避让模板母版右上角固定 Logo
        hdr_w = max(0.58, self.header_right_lim - 0.042)
        box = self.slide.shapes.add_textbox(int(0.042 * self.width), int(0.032 * self.height), int(hdr_w * self.width), int(0.078 * self.height))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.line_spacing = 1.12
        sec_clean, ttl_clean = (section_str or "").strip(), (title_str or "").strip()
        combined_em = visual_em(f"{sec_clean}  |  {ttl_clean}" if sec_clean else ttl_clean)
        # 在基准 pt 空间按估算字符宽动态收敛字号，尽量保持单行不折行压线
        title_pt = min(19.0, max(12.2, (hdr_w * self.base_w_pt * 0.89) / max(1.0, combined_em)))
        if sec_clean:
            r_sec = para.add_run()
            r_sec.text = f"{sec_clean}  |  "
            r_sec.font.size, r_sec.font.bold, r_sec.font.color.rgb = Pt((title_pt - 0.8) * self.scale), True, self.muted
            set_ea_font(r_sec, self.ea_font)
        r_ttl = para.add_run()
        r_ttl.text = ttl_clean
        r_ttl.font.size, r_ttl.font.bold, r_ttl.font.color.rgb = Pt(title_pt * self.scale), True, self.accent
        set_ea_font(r_ttl, self.ea_font)
        self.add_box(0.042, 0.115, 0.084, 0.006, fill_hex=self.accent_hex, name="Canvas rule")
        self.add_box(0.126, 0.118, 0.832, 0.002, fill_hex=self.rule_subtle, name="Canvas rule")
        if lead_str:
            self.add_text(0.042, 0.127, 0.916, 0.042, lead_str.strip(), 10.5, self.muted, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.15)
            return 0.182
        return 0.144

    def draw_takeaway_bar(self, takeaway_text: str, y_bottom: Optional[float] = None) -> float:
        yb = self.safe_bottom if y_bottom is None else y_bottom
        if not takeaway_text:
            return yb
        raw = takeaway_text.strip()
        is_cta = raw.startswith("▶") or raw.startswith("下一步") or ("实操" in raw and "切换" in raw) or ("演示" in raw and "切换" in raw)
        if is_cta:
            bar_h = 0.074
            bar_y = yb - bar_h
            self.add_box(0.042, bar_y, 0.916, bar_h, fill_hex=self.accent_hex, rounded=self.use_rounded, radius=0.14, name="Canvas cta")
            self.add_text(0.060, bar_y, 0.880, bar_h, raw, 12.0, self.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            return bar_y - 0.018
        bar_h = 0.062
        bar_y = yb - bar_h
        self.add_box(0.042, bar_y, 0.916, bar_h, fill_hex=self.surface_card, border_hex=self.border_subtle, rounded=self.use_rounded, radius=0.10, border_pt=0.85, name="Canvas takeaway")
        self.add_box(0.042, bar_y + 0.010, 0.005, bar_h - 0.020, fill_hex=self.accent_hex, name="Canvas stripe")
        formatted = raw if ("：" in raw[:10] or "|" in raw[:12]) else f"**核心要点：**{raw}"
        self.add_text(0.056, bar_y, 0.890, bar_h, formatted, 10.4, self.body_ink, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.18, rich=True)
        return bar_y - 0.016

    def draw_card(self, x, y, w, h, heading: str, body_str: str, badge: str = None, subtitle: str = None, color_hex: str = None, tinted: bool = False, left_stripe: bool = False, body_pt: float = 10.4, heading_pt: float = 12.2, force_bullets: bool = None):
        c_hex = color_hex or self.accent_hex
        bg = self.tint_fill(c_hex, 0.935) if tinted else (self.surface_elevated if left_stripe else self.surface_card)
        bd = self.tint_border(c_hex, 0.72) if tinted else self.border_subtle
        self.add_box(x, y, w, h, fill_hex=bg, border_hex=bd, rounded=self.use_rounded, radius=self.card_rad, border_pt=0.85)
        if left_stripe:
            self.add_box(x, y + 0.010, 0.006, max(0.02, h - 0.020), fill_hex=c_hex, name="Canvas stripe")
        else:
            self.add_box(x, y, w, 0.008, fill_hex=c_hex, name="Canvas stripe")
        pad_x = 0.017 if left_stripe else 0.014
        cur_y = y + 0.016
        if badge:
            b_str = str(badge).strip()
            badge_w = min(w * 0.44, max(0.056, (visual_em(b_str) * 9.2 + 16.0) / self.base_w_pt))
            self.add_box(x + pad_x, cur_y, badge_w, 0.042, fill_hex=c_hex, rounded=self.use_rounded, radius=0.25, name="Canvas badge")
            self.add_text(x + pad_x, cur_y, badge_w, 0.042, b_str, 9.0, self.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            ttl_w = max(0.03, w - pad_x - badge_w - 0.021)
            ttl_em = visual_em(heading)
            fit_h_pt = min(heading_pt, max(10.0, (ttl_w * self.base_w_pt * 0.94) / max(1.0, ttl_em)))
            heading_wrapped = (ttl_em * fit_h_pt) > (ttl_w * self.base_w_pt * 1.02)
            self.add_text(x + pad_x + badge_w + 0.009, cur_y - 0.003, ttl_w, 0.062 if heading_wrapped else 0.046, heading, fit_h_pt, self.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.TOP if heading_wrapped else MSO_ANCHOR.MIDDLE, 1.12)
        else:
            ttl_w = max(0.03, w - pad_x - 0.014)
            ttl_em = visual_em(heading)
            fit_h_pt = min(heading_pt, max(10.2, (ttl_w * self.base_w_pt * 0.94) / max(1.0, ttl_em)))
            heading_wrapped = (ttl_em * fit_h_pt) > (ttl_w * self.base_w_pt * 1.02)
            self.add_text(x + pad_x, cur_y - 0.002, ttl_w, 0.062 if heading_wrapped else 0.046, heading, fit_h_pt, rgb(c_hex) if left_stripe else self.ink, True, PP_ALIGN.LEFT, MSO_ANCHOR.TOP if heading_wrapped else MSO_ANCHOR.MIDDLE, 1.14)

        body_y = cur_y + (0.068 if heading_wrapped else 0.050)
        sub_clean = str(subtitle or "").strip()
        lines = split_body_lines(body_str)
        if not lines and not sub_clean:
            return
        body_h = max(0.03, (y + h) - body_y - 0.012)
        usable_w_pt, usable_h_pt = max(55.0, (w - pad_x - 0.014) * self.base_w_pt), max(20.0, body_h * self.base_h_pt)
        use_bullets = force_bullets if force_bullets is not None else (len(lines) > 1)
        fit_pt, line_sp, sp_after = body_pt, 1.22, 2.4
        # 阶梯试探字号并按 87% 可用高度留安全余量，在文字撑破卡片底边前自动收紧字号与行距
        for candidate_pt in (body_pt, body_pt - 0.6, body_pt - 1.2, 9.0, 8.4):
            est_lines = 1 if sub_clean else 0
            for ln in lines:
                clean_ln = re.sub(r"^[•·\-]\s*", "", ln)
                full_ln = f"•  {clean_ln}" if use_bullets else clean_ln
                est_lines += max(1, int((visual_em(full_ln) * candidate_pt) / max(usable_w_pt, candidate_pt) + 0.999))
            fit_pt = candidate_pt
            if est_lines * candidate_pt * line_sp + (len(lines) + (1 if sub_clean else 0)) * sp_after <= usable_h_pt * 0.87:
                break
            line_sp, sp_after = 1.15, 1.2

        box = self.slide.shapes.add_textbox(int((x + pad_x) * self.width), int(body_y * self.height), max(1, int((w - pad_x - 0.014) * self.width)), max(1, int(body_h * self.height)))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP
        p_idx = 0
        if sub_clean:
            p_sub = tf.paragraphs[0]
            p_sub.line_spacing, p_sub.space_after = 1.15, Pt(max(2.0, sp_after) * self.scale)
            r_s = p_sub.add_run()
            r_s.text, r_s.font.size, r_s.font.bold, r_s.font.color.rgb = sub_clean, Pt((fit_pt + 0.3) * self.scale), True, rgb(c_hex)
            set_ea_font(r_s, self.ea_font)
            p_idx += 1
        for ln in lines:
            para = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
            p_idx += 1
            para.line_spacing, para.space_after = line_sp, Pt(sp_after * self.scale)
            clean = re.sub(r"^[•·\-]\s*", "", ln)
            prefix = "•  " if use_bullets and not re.match(r"^(?:【|\d+[\.\、]|[①②③④⑤])", clean) else ""
            for s_txt, s_bold, s_acc in parse_rich_segments(clean, prefix=prefix):
                run = para.add_run()
                run.text, run.font.size, run.font.bold = s_txt, Pt(fit_pt * self.scale), s_bold
                run.font.color.rgb = rgb(c_hex) if s_acc else (self.ink if s_bold else self.body_ink)
                set_ea_font(run, self.ea_font)

    def draw_compact_row(self, x, y, w, h, idx_num: int, item: dict, color_hex: str, tinted: bool = False):
        bg = self.tint_fill(color_hex, 0.945) if tinted else self.surface_elevated
        bd = self.tint_border(color_hex, 0.72) if tinted else self.border_subtle
        self.add_box(x, y, w, h, fill_hex=bg, border_hex=bd, rounded=self.use_rounded, radius=min(0.06, self.card_rad * 1.5), border_pt=0.85)
        raw_b = str(item.get("badge") or f"{idx_num:02d}").strip()
        if len(raw_b) <= 2 and raw_b.isdigit():
            diam_h = min(0.060, h * 0.68)
            # 归一化坐标下 X/Y 轴刻度不等（如 16:9），宽需乘以页面高宽比才能画出正圆而非椭圆
            diam_w = diam_h * (self.height / self.width)
            cy_b = y + (h - diam_h) / 2
            ov = self.slide.shapes.add_shape(MSO_SHAPE.OVAL, int((x + 0.012) * self.width), int(cy_b * self.height), int(diam_w * self.width), int(diam_h * self.height))
            ov.name = "Canvas badge"
            ov.fill.solid()
            ov.fill.fore_color.rgb = rgb(color_hex)
            ov.line.fill.background()
            self.add_text(x + 0.012, cy_b, diam_w, diam_h, raw_b, 9.8, self.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, 1.0, "Arial")
            tx = x + 0.012 + diam_w + 0.012
        else:
            pw_b = min(w * 0.28, max(0.068, (visual_em(raw_b) * 9.4 + 16.0) / self.base_w_pt))
            ph_b = min(0.052, h * 0.64)
            cy_b = y + (h - ph_b) / 2
            self.add_box(x + 0.012, cy_b, pw_b, ph_b, fill_hex=color_hex, rounded=self.use_rounded, radius=0.22, name="Canvas badge")
            self.add_text(x + 0.012, cy_b, pw_b, ph_b, raw_b, 9.2, self.white, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
            tx = x + 0.012 + pw_b + 0.012
        hd, bd_txt = (item.get("heading") or "").strip(), (item.get("body") or "").strip().replace("\n", "；")
        combined = f"**{hd}：**{bd_txt}" if (hd and bd_txt) else (f"**{hd}**" if hd else bd_txt)
        self.add_text(tx, y + 0.004, max(0.05, (x + w) - tx - 0.012), h - 0.008, combined, 9.8 if h < 0.105 else 10.3, self.body_ink, False, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.20, rich=True, accent_rgb=rgb(color_hex))

    def draw_executive_panel(self, x, y, w, h, card_spec: dict, color_hex: str = None):
        c_hex = color_hex or self.accent_hex
        self.add_box(x, y, w, h, fill_hex=self.surface_elevated, border_hex=self.border_subtle, rounded=self.use_rounded, radius=self.card_rad, border_pt=0.95)
        self.add_box(x, y + 0.014, 0.006, max(0.02, h - 0.028), fill_hex=c_hex, name="Canvas stripe")
        px, pw = x + 0.020, w - 0.036
        ttl, badge = (card_spec.get("heading") or "").strip(), (card_spec.get("badge") or "").strip()
        self.add_text(px, y + 0.014, pw, 0.048, f"【{badge}】{ttl}" if badge and not ttl.startswith("【") else ttl, 12.6, rgb(c_hex), True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, 1.12)
        lines = split_body_lines(card_spec.get("body") or "")
        if not lines:
            return
        by_top = y + 0.066
        by_h = max(0.04, (y + h) - by_top - 0.012)
        usable_h_pt, usable_w_pt = by_h * self.base_h_pt, pw * self.base_w_pt
        fit_pt = 10.2
        for cpt in (10.3, 9.7, 9.1, 8.6):
            fit_pt = cpt
            if sum(max(1, int((visual_em(ln) * cpt) / usable_w_pt + 0.999)) for ln in lines) * cpt * 1.24 + len(lines) * 2.5 <= usable_h_pt * 0.90:
                break
        tb = self.slide.shapes.add_textbox(int(px * self.width), int(by_top * self.height), int(pw * self.width), int(by_h * self.height))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if len(lines) <= 2 else MSO_ANCHOR.TOP
        for i_l, ln in enumerate(lines):
            p_el = tf.paragraphs[0] if i_l == 0 else tf.add_paragraph()
            p_el.line_spacing, p_el.space_after = 1.24, Pt(2.2 * self.scale)
            clean = re.sub(r"^[•·\-]\s*", "", ln)
            num_pref = f"{i_l + 1}. " if len(lines) > 1 and not re.match(r"^(?:\d+[\.\、]|[①②③④⑤]|【)", clean) else ""
            for s_txt, s_bold, s_acc in parse_rich_segments(clean, prefix=num_pref):
                r = p_el.add_run()
                r.text, r.font.size, r.font.bold = s_txt, Pt(fit_pt * self.scale), s_bold
                r.font.color.rgb = rgb(c_hex) if s_acc else (self.ink if s_bold else self.body_ink)
                set_ea_font(r, self.ea_font)

    def draw_framed_picture(self, img_path: str, img_rel: str, fx, fy, fw, fh, caption_str="", fit_mode="contain", frame_mode="auto", markers=None):
        with Image.open(img_path) as im:
            ratio = im.width / max(1, im.height)
            im_dark, im_white_bg = image_stats(im)
            is_dark = (frame_mode == "dark") or (frame_mode == "auto" and (im_dark or (self.is_dark_theme and not im_white_bg)))
        use_win = frame_mode == "window"
        bg_hex = (self.surface_elevated if self.is_dark_theme else "181825") if is_dark else "FFFFFF"
        bd_hex = (self.border_subtle if self.is_dark_theme else "313244") if is_dark else "CBD5E1"
        self.add_box(fx, fy, fw, fh, fill_hex=bg_hex, border_hex=bd_hex, rounded=self.use_rounded, radius=min(0.025, self.card_rad), border_pt=0.95, name="Canvas frame")
        win_bar_h = 0.044 if use_win else 0.0
        if use_win:
            self.add_box(fx, fy, fw, win_bar_h, fill_hex="1E293B", rounded=self.use_rounded, radius=0.025, name="Canvas chrome")
            self.add_text(fx + 0.012, fy, fw - 0.024, win_bar_h, f"  ● ● ●   {caption_str or img_rel}", 9.0, self.white, True, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
        cap_h = 0.038 if (caption_str and not use_win) else 0.008
        inner_x, inner_y = fx + 0.012, fy + win_bar_h + 0.012
        inner_w, inner_h = (fw - 0.024) * self.width, max(0.08, fh - win_bar_h - 0.020 - cap_h) * self.height
        pw = min(inner_w, inner_h * ratio)
        ph = pw / ratio
        if fit_mode == "cover":
            pic = self.slide.shapes.add_picture(img_path, int(inner_x * self.width), int(inner_y * self.height), int(inner_w), int(inner_h))
            # 按容器与原图宽高比差值对称设置 OOXML 裁剪比例，实现不变形的居中裁切铺满
            pic.crop_left = pic.crop_right = max(0, (1 - inner_w / inner_h / ratio) / 2)
            pic.crop_top = pic.crop_bottom = max(0, (1 - ratio / (inner_w / inner_h)) / 2)
        else:
            pic = self.slide.shapes.add_picture(img_path, int(inner_x * self.width + (inner_w - pw) / 2), int(inner_y * self.height + (inner_h - ph) / 2), int(pw), int(ph))
        mark_picture(pic, img_rel)
        if caption_str and not use_win:
            self.add_text(fx + 0.012, fy + fh - cap_h, fw - 0.024, cap_h - 0.004, caption_str, 9.0, rgb("CBD5E1") if is_dark else self.muted, False, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        for number, marker in enumerate(markers or [], 1):
            self.mark_action(pic, marker, number)
        return pic

    def mark_action(self, picture, marker, number: int):
        # 镂空靶环居中对准目标点、实心序号贴在靶环左上外侧，且坐标 clamp 在图片范围内防止出框或遮挡按钮
        ring_d = int(0.056 * self.height)
        cx, cy = picture.left + int(marker["x"] * picture.width), picture.top + int(marker["y"] * picture.height)
        ring_left = max(picture.left, min(cx - ring_d // 2, picture.left + picture.width - ring_d))
        ring_top = max(picture.top, min(cy - ring_d // 2, picture.top + picture.height - ring_d))
        ring = self.slide.shapes.add_shape(MSO_SHAPE.OVAL, ring_left, ring_top, ring_d, ring_d)
        ring.name = f"Image target ring {number}"
        ring.fill.background()
        ring.line.color.rgb, ring.line.width = self.accent, Pt(2.0)
        badge_d = int(0.036 * self.height)
        badge_sh = self.slide.shapes.add_shape(MSO_SHAPE.OVAL, max(picture.left, ring_left - badge_d // 2), max(picture.top, ring_top - badge_d // 2), badge_d, badge_d)
        badge_sh.name = f"Image annotation {number}"
        badge_sh.fill.solid()
        badge_sh.fill.fore_color.rgb, badge_sh.line.color.rgb, badge_sh.line.width = self.accent, self.white, Pt(1.25)
        tf = badge_sh.text_frame
        tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text, run.font.size, run.font.bold, run.font.color.rgb = str(number), Pt(8.5 * self.scale), True, self.white
        set_ea_font(run, self.ea_font, "Arial")
