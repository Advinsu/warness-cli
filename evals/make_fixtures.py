"""Generate the small synthetic Q01/C01 input set in a new directory."""
import json
import sys
from pathlib import Path

from docx import Document
from openpyxl import Workbook
from pptx import Presentation


def main(destination: Path) -> None:
    destination.mkdir(parents=True, exist_ok=False)
    book = Workbook()
    sheet = book.active
    sheet.title = "销售"
    headers = ["区域", "产品", "确认收入", "签约金额"]
    sheet.append(headers)
    for row in [("华东", "甲", 120, 150), ("华东", "乙", 30, 90), ("华北", "乙", 50, 100)]:
        sheet.append(row)
    book.save(destination / "sales.xlsx")

    policy = Document()
    policy.add_paragraph("本期全部交易以确认收入字段（万元）统计。签约金额不计入收入。")
    policy.add_paragraph("材料只提供本期明细，业务原因需要确认。")
    policy.save(destination / "finance_rules.docx")

    deck = Presentation()
    for title in ["经营简报", "收入", "异常", "区域分析"]:
        slide = deck.slides.add_slide(deck.slide_layouts[1])
        slide.shapes.title.text = title
    deck.save(destination / "template.pptx")
    expected = {"sheets": [{"name": "销售", "headers": headers}], "factText": "200", "pendingText": "原因"}
    (destination / "expected.json").write_text(json.dumps(expected, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main(Path(sys.argv[1]))
