"""Publication-grade Matplotlib data visuals (combo bar+line, waterfall bridge, radar)."""
import base64
import io
from typing import Any, Dict

from PIL import Image


def render_publication_visual(params: Dict[str, Any]) -> Dict[str, Any]:
    import matplotlib
    # sidecar 运行在无图形界面的子进程/容器中，必须在 import pyplot 前切到 Agg 离屏后端
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import numpy as np

    # 优先 Windows 微软雅黑，补充 Linux/Docker 常见的 Noto CJK 与文泉驿字体回退，防止中文变方块
    plt.rcParams["font.sans-serif"] = [
        "Microsoft YaHei",
        "Noto Sans CJK SC",
        "Noto Sans CJK JP",
        "WenQuanYi Micro Hei",
        "WenQuanYi Zen Hei",
        "SimHei",
        "Arial Unicode MS",
        "DejaVu Sans",
    ]
    # 关闭 Unicode 负号（U+2212），部分中文字体缺少该字形会导致坐标轴负数显示异常
    plt.rcParams["axes.unicode_minus"] = False

    kind = params.get("kind") or "combo"
    accent = "#" + str(params.get("accent") or "0F3D75").lstrip("#")
    sec_color = "#D97706" if accent.upper() in ("#0F3D75", "#1F4E79", "#1D4ED8") else "#1F4E79"
    pos_color, neg_color = "#15803D", "#DC2626"
    categories = list(params["categories"])
    fig_w, fig_h = 7.6, 4.5

    if kind == "waterfall":
        values = [float(v) for v in params["values"]]
        is_total = list(params.get("isTotal") or ([True] + [False] * max(0, len(values) - 2) + ([True] if len(values) > 1 else [])))
        fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=240)
        fig.patch.set_facecolor("#FFFFFF")
        ax.set_facecolor("#FFFFFF")
        running = 0.0
        bottoms, heights, colors = [], [], []
        for idx, (val, tot_flag) in enumerate(zip(values, is_total)):
            if tot_flag:
                bottoms.append(0.0)
                heights.append(val)
                colors.append(accent if idx == len(values) - 1 else "#475569")
                running = val
            else:
                # 负增量柱子以新累计值作为底边向上绘绝对值高度，保证视觉上从上一步终点向下回落
                bottoms.append(running if val >= 0 else running + val)
                heights.append(abs(val))
                colors.append(pos_color if val >= 0 else neg_color)
                running += val
        xs = np.arange(len(categories))
        ax.bar(xs, heights, bottom=bottoms, width=0.52, color=colors, edgecolor="none", zorder=3)
        for idx, (b, h_val, val, tot_flag) in enumerate(zip(bottoms, heights, values, is_total)):
            cur_end = h_val if tot_flag else (b + h_val if val >= 0 else b)
            if idx < len(categories) - 1:
                ax.plot([idx + 0.26, idx + 0.74], [cur_end, cur_end], color="#94A3B8", linestyle="--", linewidth=0.9, zorder=2)
            lbl = f"{val:+.1f}" if not tot_flag else f"{val:.1f}"
            ax.text(idx, (b + h_val) + max(heights) * 0.025, lbl, ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=colors[idx])
        ax.set_xticks(xs)
        ax.set_xticklabels(categories, fontsize=9.5, color="#1E293B")
        ax.set_ylim(0, max(b + h for b, h in zip(bottoms, heights)) * 1.18)
        ax.yaxis.grid(True, linestyle="--", alpha=0.45, color="#CBD5E1", zorder=0)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_color("#CBD5E1")
        ax.spines["bottom"].set_color("#CBD5E1")
        if params.get("unit"):
            ax.set_ylabel(f"单位：{params['unit']}", fontsize=9, color="#64748B")
        if params.get("title"):
            ax.set_title(params["title"], fontsize=11.5, fontweight="bold", color="#1E293B", pad=12, loc="left")

    elif kind == "radar":
        series = params["series"]
        # 极坐标折线不会自动首尾闭合，需把起点角度和数值追加到末尾
        angles = np.linspace(0, 2 * np.pi, len(categories), endpoint=False).tolist()
        angles += angles[:1]
        fig, ax = plt.subplots(figsize=(6.4, 4.6), dpi=240, subplot_kw=dict(polar=True))
        fig.patch.set_facecolor("#FFFFFF")
        ax.set_facecolor("#F8FAFC")
        pal = [accent, sec_color, pos_color]
        for s_i, sr in enumerate(series[:3]):
            vals = [float(v) for v in sr["values"]]
            vals += vals[:1]
            c = pal[s_i % len(pal)]
            ax.plot(angles, vals, color=c, linewidth=2.0, marker="o", markersize=4.5, label=sr["name"])
            ax.fill(angles, vals, color=c, alpha=0.14)
        ax.set_xticks(angles[:-1])
        ax.set_xticklabels(categories, fontsize=9.5, color="#1E293B", fontweight="bold")
        ax.spines["polar"].set_color("#CBD5E1")
        ax.grid(color="#CBD5E1", linestyle="--", alpha=0.6)
        if len(series) > 1:
            ax.legend(loc="upper right", bbox_to_anchor=(1.22, 1.10), frameon=False, fontsize=9)
        if params.get("title"):
            ax.set_title(params["title"], fontsize=11.5, fontweight="bold", color="#1E293B", pad=18)

    else:
        bar_series = params["series"]
        line_values = [float(v) for v in (params.get("lineValues") or [])]
        line_name = params.get("lineName") or "同比增速 (%)"
        fig, ax1 = plt.subplots(figsize=(fig_w, fig_h), dpi=240)
        fig.patch.set_facecolor("#FFFFFF")
        ax1.set_facecolor("#FFFFFF")
        xs = np.arange(len(categories))
        n_s = len(bar_series)
        bw = 0.34 if n_s >= 2 else 0.46
        bar_pal = ["#94A3B8", accent, sec_color] if n_s >= 2 else [accent]
        max_bar = 1.0
        for s_i, sr in enumerate(bar_series[:3]):
            vals = [float(v) for v in sr["values"]]
            max_bar = max(max_bar, max(vals, default=1.0))
            offset = (s_i - (n_s - 1) / 2.0) * (bw + 0.04)
            rects = ax1.bar(xs + offset, vals, width=bw, color=bar_pal[s_i % len(bar_pal)], label=sr["name"], zorder=3)
            for rect, v in zip(rects, vals):
                ax1.text(rect.get_x() + rect.get_width() / 2.0, rect.get_height() + max_bar * 0.018, f"{v:g}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color="#1E293B")
        ax1.set_xticks(xs)
        ax1.set_xticklabels(categories, fontsize=9.8, color="#1E293B", fontweight="bold")
        ax1.set_ylim(0, max_bar * 1.28)
        ax1.yaxis.grid(True, linestyle="--", alpha=0.45, color="#CBD5E1", zorder=0)
        ax1.spines["top"].set_visible(False)
        ax1.spines["left"].set_color("#CBD5E1")
        ax1.spines["bottom"].set_color("#CBD5E1")
        if params.get("unit"):
            ax1.set_ylabel(f"单位：{params['unit']}", fontsize=9, color="#64748B")
        handles1, labels1 = ax1.get_legend_handles_labels()
        if line_values and len(line_values) == len(categories):
            ax2 = ax1.twinx()
            ax2.plot(xs, line_values, color=sec_color, marker="o", linewidth=2.3, markersize=6, label=line_name, zorder=5)
            span = max(max(line_values) - min(line_values), 10.0)
            # 副轴上下预留缓冲区间，避免折线气泡标签与主轴柱顶数值互相撞车
            ax2.set_ylim(min(0.0, min(line_values) - span * 0.3), max(line_values) + span * 0.45)
            ax2.spines["top"].set_visible(False)
            ax2.spines["left"].set_visible(False)
            ax2.spines["right"].set_color("#CBD5E1")
            ax2.tick_params(axis="y", colors=sec_color, labelsize=8.8)
            for x_i, lv in enumerate(line_values):
                ax2.annotate(
                    f"{lv:+.1f}%" if "%" in line_name or "率" in line_name or "速" in line_name else f"{lv:g}",
                    (x_i, lv), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold",
                    color="#FFFFFF", bbox=dict(boxstyle="round,pad=0.22", fc=sec_color, ec="none"), zorder=6,
                )
            h2, l2 = ax2.get_legend_handles_labels()
            handles1.extend(h2)
            labels1.extend(l2)
        else:
            ax1.spines["right"].set_visible(False)
        if handles1:
            ax1.legend(handles1, labels1, loc="upper left", frameon=False, ncol=min(4, len(handles1)), fontsize=8.8)
        if params.get("title"):
            ax1.set_title(params["title"], fontsize=11.5, fontweight="bold", color="#1E293B", pad=12, loc="left")

    plt.tight_layout()
    out = io.BytesIO()
    fig.savefig(out, format="png", dpi=240, bbox_inches="tight", facecolor="#FFFFFF")
    # sidecar 为常驻进程，显式 close 释放 figure 避免多次出图后内存累积
    plt.close(fig)
    png_data = out.getvalue()
    with Image.open(io.BytesIO(png_data)) as chk:
        w_px, h_px = chk.size
    return {"contentBase64": base64.b64encode(png_data).decode("ascii"), "mimeType": "image/png", "width": w_px, "height": h_px}
