#!/usr/bin/env python3
"""Warness Office Sidecar Worker — Clean Modular JSON-RPC 2.0 Dispatcher over stdio."""
import json
import os
import sys

# 兼容以任意工作目录拉起 sidecar，确保同级子包可被直接 import
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from document.archive_ops import archive_inspect
from document.graph_views import read_graph, render_graph
from document.word_ops import handle_word_compose, handle_word_extract
from ppt.compose import compose
from ppt.pictures import image_objects, replace_picture
from ppt.preview import handle_ppt_inspect_template, handle_ppt_render, preview_deck
from ppt.qa import handle_verify_ppt
from visual.chart_render import render_publication_visual
from visual.image_ops import crop_image, preview_image
from visual.web_images import search_and_fetch_web_image
from workbook.aggregate import handle_workbook_aggregate
from workbook.compose_xlsx import handle_workbook_compose
from workbook.inspect_read import handle_workbook_inspect, handle_workbook_read_range
from workbook.verify_xlsx import handle_verify_workbook

HANDLERS = {
    # Workbook suite (.xlsx)
    "workbook.inspect": handle_workbook_inspect,
    "workbook.read_range": handle_workbook_read_range,
    "workbook.aggregate": handle_workbook_aggregate,
    "workbook.compose": handle_workbook_compose,
    "verify.workbook": handle_verify_workbook,
    # Word & Archive & Knowledge Graph suite (.docx / .zip)
    "word.extract": handle_word_extract,
    "word.compose": handle_word_compose,
    "archive.inspect": archive_inspect,
    "graph.inspect": read_graph,
    "graph.render": render_graph,
    # Visual & Media assets (.png / .jpg / web / matplotlib)
    "image.preview": preview_image,
    "image.crop": crop_image,
    "image.search_web": search_and_fetch_web_image,
    "visual.render": render_publication_visual,
    # Presentation suite (.pptx)
    "ppt.inspect_template": handle_ppt_inspect_template,
    "ppt.render": handle_ppt_render,
    "ppt.compose": compose,
    "ppt.preview": preview_deck,
    "ppt.objects": image_objects,
    "ppt.replace_picture": replace_picture,
    "verify.ppt": handle_verify_ppt,
}


def main() -> None:
    # Windows 管道默认编码常为 GBK 且带全缓冲，必须显式切到 UTF-8 并逐行 flush，否则主进程会阻塞或乱码
    sys.stdin.reconfigure(encoding="utf-8")
    sys.stdout.reconfigure(encoding="utf-8")
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        req_id = None
        try:
            req = json.loads(line)
            req_id = req.get("id")
            method = req.get("method")
            params = req.get("params") or {}
            if method not in HANDLERS:
                resp = {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32601, "message": f"METHOD_NOT_FOUND: {method}"}}
            else:
                resp = {"jsonrpc": "2.0", "id": req_id, "result": HANDLERS[method](params)}
        except Exception as exc:
            resp = {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32050, "message": str(exc)}}
        sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
