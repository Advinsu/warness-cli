"""Render projection-legible, evidence-backed views of a node/edge graph stored in a ZIP."""
import base64
from collections import Counter, defaultdict
from functools import lru_cache
import io
import json
import os
from pathlib import Path, PurePosixPath
from zipfile import ZipFile

from PIL import Image, ImageDraw, ImageFont

MAX_GRAPH_BYTES = 8 * 1024 * 1024


def load_graph(path, member=None):
    with ZipFile(path) as archive:
        if member is None:
            names = [
                entry.filename
                for entry in archive.infolist()
                if PurePosixPath(entry.filename).name == "graph.json"
            ]
            if len(names) != 1:
                raise ValueError("Specify a graph member. Candidates: " + ", ".join(names[:12]))
            member = names[0]
        with archive.open(member) as stream:
            # 多读 1 字节作为超限哨兵，避免 zip bomb 解压耗尽 sidecar 内存
            payload = stream.read(MAX_GRAPH_BYTES + 1)
        if len(payload) > MAX_GRAPH_BYTES:
            raise ValueError("Graph member exceeds 8 MiB")
    graph = json.loads(payload)
    nodes = {n["id"]: n for n in graph["nodes"]}
    # 剔除端点缺失的悬空边，避免后续布局按 id 索引时 KeyError
    edges = [edge for edge in graph["edges"] if edge["source"] in nodes and edge["target"] in nodes]
    return graph, nodes, edges, member


def read_graph(p):
    graph, nodes, edges, member = load_graph(p["path"], p.get("member"))
    counts = Counter(n["type"] for n in nodes.values())
    related = Counter(endpoint for e in edges for endpoint in (e["source"], e["target"]))
    examples = {}
    for kind in counts:
        ordered = sorted((n for n in nodes.values() if n["type"] == kind), key=lambda n: -related[n["id"]])
        examples[kind] = [{"id": n["id"], "label": n["label"], "degree": related[n["id"]]} for n in ordered[:6]]
    return {
        "member": member,
        "title": graph.get("course") or graph.get("title"),
        "nodes": len(nodes),
        "edges": len(edges),
        "types": counts,
        "examples": examples,
        "limitations": graph.get("limitations", [])[:8],
    }


@lru_cache(maxsize=32)
def font(size, bold=False):
    # 优先使用 Windows 微软雅黑/黑体，并补充 Linux/Docker 常见的 Noto CJK 与文泉驿字体回退，
    # 否则 Pillow 默认位图字体无法渲染中文（会出现乱码/方块）
    root = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    for path in [
        root / ("msyhbd.ttc" if bold else "msyh.ttc"),
        root / "simhei.ttf",
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc" if bold else "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"),
        Path("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"),
    ]:
        if path.is_file():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default()


def render_graph(p):
    graph, nodes, edges, member = load_graph(p["path"], p.get("member"))
    colors = ("#C00000", "#1F4E79", "#19736B", "#68498D", "#B45309", "#334155")
    ink, muted = "#1E293B", "#475569"
    image = Image.new("RGB", (1600, 920), "#FFFFFF")
    draw = ImageDraw.Draw(image)

    def text(x, y, value, size=30, fill=ink, bold=False, max_width=1480, max_lines=2):
        face = font(size, bold)
        lines, current = [], ""
        for char in str(value):
            if current and draw.textlength(current + char, font=face) > max_width:
                lines.append(current)
                current = ""
            current += char
        lines.append(current)
        if len(lines) > max_lines:
            lines = lines[:max_lines]
            lines[-1] = lines[-1][:-1] + "…"
        draw.multiline_text((x, y), "\n".join(lines), font=face, fill=fill, spacing=6)

    def box(x, y, w, h, accent, heading, sub, filled_header=False):
        draw.rounded_rectangle((x, y, x + w, y + h), radius=16, fill="#F8FAFC", outline=accent, width=3)
        if filled_header:
            draw.rounded_rectangle((x, y, x + w, y + h), radius=16, fill=accent)
            text(x + 24, y + 18, heading, 34, "#FFFFFF", True, w - 48, 2)
            text(x + 24, y + h - 46, sub, 24, "#F1F5F9", False, w - 48, 1)
        else:
            draw.rectangle((x + 3, y + 12, x + 12, y + h - 12), fill=accent)
            text(x + 28, y + 14, heading, 32, ink, True, w - 48, 2)
            text(x + 28, y + h - 44, sub, 24, accent, True, w - 48, 1)

    title = graph.get("course") or graph.get("title") or member
    focus = p.get("focusId")
    if p["view"] == "local":
        if focus not in nodes:
            raise ValueError("Choose an existing focusId from graph inspection")
        root = nodes[focus]
        adjacent = [e for e in edges if focus in (e["source"], e["target"])]
        groups = defaultdict(list)
        for edge in adjacent:
            groups[edge["type"]].append(edge)
        selected = []
        # 按关系类型轮询抽样而非直接截断前 5 条，避免单一高频边类型占满整个局部视图
        while len(selected) < min(5, len(adjacent)):
            for bucket in groups.values():
                if bucket and len(selected) < 5:
                    selected.append(bucket.pop(0))
        text(56, 28, f"局部语义关联  ·  {title}", 36, ink, True)
        text(56, 80, f"中心节点 {focus}  |  展示 {len(selected)} / {len(adjacent)} 条直接关联", 26, muted)
        box(56, 250, 480, 175, colors[0], root["label"], f"{root['type']}  ·  {focus}", filled_header=True)
        citations = []
        for i, edge in enumerate(selected):
            outgoing = edge["source"] == focus
            other = nodes[edge["target"] if outgoing else edge["source"]]
            y = 148 + i * 132
            color = colors[i % len(colors)]
            mid = y + 56
            draw.line([(536, 338), (640, 338), (640, mid), (835, mid)], fill=color, width=5)
            text(652, mid - 36, ("→ " if outgoing else "← ") + edge["type"], 23, color, True, 175, 1)
            box(835, y, 710, 112, color, other["label"], f"{other['type']}  ·  {other['id']}")
            citations.append({
                "from": edge["source"],
                "to": edge["target"],
                "label": other["label"],
                "type": edge["type"],
                "edgeId": edge.get("id"),
                "evidence": edge.get("evidence", [])[:1],
            })
        evidence = next((e for rel in citations for e in rel["evidence"]), None)
        if evidence:
            draw.rounded_rectangle((56, 468, 536, 825), radius=14, fill="#FDF2F2", outline="#E8B4B4", width=2)
            text(78, 488, "原文引文溯源", 28, colors[0], True)
            text(78, 534, evidence.get("quote", ""), 25, ink, False, 436, 6)
            text(78, 768, f"定位：{evidence.get('fragment_id', '')}", 21, muted, True, 436, 1)
    else:
        root = next((n for n in nodes.values() if n["type"] == "course"), None)
        if root is None and nodes:
            degree = Counter(edge["source"] for edge in edges)
            root = max(nodes.values(), key=lambda node: degree[node["id"]])
        direct = [e for e in edges if root and e["source"] == root["id"]]
        grouped = [e for e in direct if e["type"] == "contains"] or direct
        top = [(nodes[e["target"]], e) for e in grouped[:6]]
        counts = Counter(n["type"] for n in nodes.values())
        text(56, 28, f"{title}  ·  结构全景", 38, ink, True)
        text(56, 82, f"节点总数 {len(nodes)}   |   关系总数 {len(edges)}   |   类型数 {len(counts)}", 27, muted)
        box(500, 146, 600, 122, colors[0], root["label"] if root else title, root["id"] if root else member, filled_header=True)
        citations = []
        # 先绘全部正交连线、再绘节点卡片，保证连线落在底层而不遮挡卡片边框与文字
        for i, (n, e) in enumerate(top):
            x, y = 56 + (i % 3) * 504, 344 + (i // 3) * 198
            draw.line([(800, 268), (800, 304 + (i // 3) * 20), (x + 240, 304 + (i // 3) * 20), (x + 240, y)], fill="#94A3B8", width=4)
        for i, (n, e) in enumerate(top):
            x, y = 56 + (i % 3) * 504, 344 + (i // 3) * 198
            box(x, y, 480, 146, colors[i % len(colors)], n["label"], f"{n['type']}  ·  {n['id']}")
            citations.append({"from": e["source"], "to": e["target"], "label": n["label"], "type": e["type"]})
        draw.rounded_rectangle((56, 748, 1544, 836), radius=12, fill="#F1F5F9", outline="#CBD5E1", width=2)
        text(80, 774, "节点构成：  " + "    ·    ".join(f"{k}: {v}" for k, v in counts.items()), 26, ink, True, 1440, 1)

    text(56, 864, f"数据来源：{Path(p['path']).name} / {member}", 21, muted, False, 1480, 1)
    data = io.BytesIO()
    image.save(data, format="PNG")
    return {
        "contentBase64": base64.b64encode(data.getvalue()).decode("ascii"),
        "member": member,
        "view": p["view"],
        "focusId": focus,
        "nodes": len(nodes),
        "edges": len(edges),
        "relationships": citations,
    }
