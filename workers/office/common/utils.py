"""Shared utilities for cell range parsing, unit hints, color math, and LibreOffice discovery."""
import os
import re
import shutil
from typing import Any, List, Optional, Tuple

from pptx.dml.color import RGBColor

EXCEL_ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}


def col_letter_to_index(col: str) -> int:
    idx = 0
    for ch in col.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def index_to_col_letter(idx: int) -> str:
    # Excel 列标是无零位的 1-based 26 进制（A=1..Z=26, AA=27），每轮需先减 1 再取模
    letters = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters)) or "A"


def parse_cell_ref(ref: str) -> Tuple[int, int]:
    m = re.match(r"^([A-Za-z]+)(\d+)$", ref.strip())
    if not m:
        raise ValueError(f"Invalid cell reference: {ref}")
    return int(m.group(2)), col_letter_to_index(m.group(1))


def parse_range_ref(range_ref: str) -> Tuple[int, int, int, int]:
    parts = range_ref.split(":")
    if len(parts) == 1:
        r1, c1 = parse_cell_ref(parts[0])
        return r1, c1, r1, c1
    if len(parts) == 2:
        r1, c1 = parse_cell_ref(parts[0])
        r2, c2 = parse_cell_ref(parts[1])
        return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)
    raise ValueError(f"Invalid range: {range_ref}")


def serialize_val(val: Any) -> Any:
    if val is None or isinstance(val, (str, int, float, bool)):
        return val
    return str(val)


def detect_unit_hints(rows: List[List[Any]]) -> List[str]:
    # 仅扫描前 5 行标题/表头区，避免正文偶发符号被误判为全表量纲
    hints: List[str] = []
    unit_pattern = re.compile(r"(万元|亿元|元|人民币|RMB|USD|美元|千|%|件|台|吨|kg|人数)")
    for r in rows[:5]:
        for cell in r:
            if isinstance(cell, str):
                for m in unit_pattern.findall(cell):
                    if m not in hints:
                        hints.append(m)
    return hints


def to_number(val: Any) -> Optional[float]:
    # bool 是 int 的子类，必须显式排除，防止布尔标志列被误当 0/1 参与数值聚合
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        cleaned = val.strip().replace(",", "").replace("¥", "").replace("$", "")
        if not cleaned:
            return None
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def find_soffice() -> Optional[str]:
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    # Windows 安装 LibreOffice 通常不写入 PATH；优先调用 soffice.com 控制台入口以正确等待子进程退出
    win_default = r"C:\Program Files\LibreOffice\program\soffice.com"
    if os.path.isfile(win_default):
        return win_default
    return None


def hex_to_rgb(hex_str: str) -> Tuple[int, int, int]:
    h = str(hex_str or "").strip().lstrip("#")
    if len(h) != 6:
        h = "1F4E79"
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def rgb(hex_str: str) -> RGBColor:
    r, g, b = hex_to_rgb(hex_str)
    return RGBColor(r, g, b)


def blend(hex_a: str, hex_b: str, weight_b: float) -> str:
    r1, g1, b1 = hex_to_rgb(hex_a)
    r2, g2, b2 = hex_to_rgb(hex_b)
    w1 = max(0.0, min(1.0, 1.0 - weight_b))
    w2 = 1.0 - w1
    return f"{int(r1 * w1 + r2 * w2):02X}{int(g1 * w1 + g2 * w2):02X}{int(b1 * w1 + b2 * w2):02X}"


def luminance(hex_str: str) -> float:
    # BT.601 感知亮度（0-255），用于判断背景明暗以决定文字反白或对比度修正
    r, g, b = hex_to_rgb(hex_str)
    return 0.299 * r + 0.587 * g + 0.114 * b


def visual_em(text: str) -> float:
    # 无字形引擎时的快速宽度估算：CJK 全角按 1.02em、ASCII 半角按 0.56em 折算
    return sum(1.02 if ord(c) > 127 else 0.56 for c in str(text or "") if c not in "\r\n")
