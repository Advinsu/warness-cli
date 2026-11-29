"""Workbook structure inspection and range reading with openpyxl + stdlib XML/CSV fallback."""
import csv
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, List

from common.utils import col_letter_to_index, detect_unit_hints, index_to_col_letter, parse_range_ref, serialize_val

try:
    import openpyxl  # type: ignore
except ImportError:
    openpyxl = None


def read_xlsx_stdlib(path: str) -> Dict[str, List[List[Any]]]:
    sheets: Dict[str, List[List[Any]]] = {}
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall(".//{*}si"):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//{*}t")))

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root.findall(".//{*}Relationship")}

        for sheet_el in wb_root.findall(".//{*}sheet"):
            name = sheet_el.attrib.get("name", "Sheet")
            rid = next((v for k, v in sheet_el.attrib.items() if k.endswith("}id") or k == "r:id"), None)
            target = rel_map.get(rid or "", "")
            if not target:
                continue
            xml_path = target if target.startswith("xl/") else f"xl/{target.lstrip('/')}"
            if xml_path not in zf.namelist():
                continue
            sroot = ET.fromstring(zf.read(xml_path))
            rows: List[List[Any]] = []
            for row_el in sroot.findall(".//{*}sheetData/{*}row"):
                row_vals: Dict[int, Any] = {}
                max_c = 0
                for c_el in row_el.findall("{*}c"):
                    # Excel XML 采用稀疏存储（跳过空单元格），需从 r="C5" 列标还原真实列位置再补 None
                    ref = c_el.attrib.get("r", "")
                    m = re.match(r"^([A-Za-z]+)", ref)
                    c_idx = col_letter_to_index(m.group(1)) if m else (max_c + 1)
                    max_c = max(max_c, c_idx)
                    t_attr = c_el.attrib.get("t", "")
                    v_el = c_el.find("{*}v")
                    is_el = c_el.find("{*}is")
                    val: Any = None
                    if t_attr == "s" and v_el is not None and v_el.text is not None:
                        s_idx = int(v_el.text)
                        val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                    elif t_attr == "inlineStr" and is_el is not None:
                        val = "".join(t.text or "" for t in is_el.findall(".//{*}t"))
                    elif v_el is not None and v_el.text is not None:
                        raw = v_el.text
                        if t_attr == "b":
                            val = raw == "1"
                        elif t_attr in ("str", "e"):
                            val = raw
                        else:
                            try:
                                val = float(raw) if "." in raw or "e" in raw.lower() else int(raw)
                            except ValueError:
                                val = raw
                    row_vals[c_idx] = val
                rows.append([row_vals.get(i) for i in range(1, max_c + 1)])
            sheets[name] = rows
    return sheets


def load_workbook_tables(path: str) -> Dict[str, List[List[Any]]]:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            return {"Sheet1": [list(row) for row in csv.reader(f)]}
    if openpyxl is not None:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            return {
                name: [[serialize_val(cell) for cell in row] for row in wb[name].iter_rows(values_only=True)]
                for name in wb.sheetnames
            }
        finally:
            wb.close()
    return read_xlsx_stdlib(path)


def handle_workbook_inspect(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    sample_rows = int(params.get("sampleRows", 5))
    tables = load_workbook_tables(path)
    sheets_info = []
    for name, rows in tables.items():
        non_empty = [r for r in rows if any(c is not None and str(c).strip() != "" for c in r)]
        headers = [serialize_val(c) for c in non_empty[0]] if non_empty else []
        samples = [[serialize_val(c) for c in r] for r in non_empty[1 : 1 + sample_rows]]
        sheets_info.append({
            "name": name,
            "rowCount": len(rows),
            "colCount": max((len(r) for r in rows), default=0),
            "headers": headers,
            "unitHints": detect_unit_hints(rows),
            "sampleRows": samples,
        })
    return {"file": os.path.basename(path), "sheetCount": len(sheets_info), "sheets": sheets_info}


def handle_workbook_read_range(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    sheet = params.get("sheet")
    r1, c1, r2, c2 = parse_range_ref(params.get("range", "A1:Z50"))
    ext = os.path.splitext(path)[1].lower()
    if ext != ".csv" and openpyxl is not None:
        # openpyxl 的 data_only 是工作簿级开关，要同时返回缓存值与公式文本必须分两次打开
        wb_val = openpyxl.load_workbook(path, data_only=True, read_only=True)
        wb_frm = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            sheet_name = sheet or wb_val.sheetnames[0]
            if sheet_name not in wb_val.sheetnames:
                raise ValueError(f"Sheet not found: {sheet_name}")
            values = [
                [serialize_val(c) for c in row]
                for row in wb_val[sheet_name].iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)
            ]
            formulas = [
                [c if isinstance(c, str) and c.startswith("=") else None for c in row]
                for row in wb_frm[sheet_name].iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)
            ]
            return {
                "file": os.path.basename(path),
                "sheet": sheet_name,
                "range": f"{index_to_col_letter(c1)}{r1}:{index_to_col_letter(c2)}{r2}",
                "values": values,
                "formulas": formulas,
            }
        finally:
            wb_val.close()
            wb_frm.close()

    tables = load_workbook_tables(path)
    sheet_name = sheet or next(iter(tables.keys()))
    if sheet_name not in tables:
        raise ValueError(f"Sheet not found: {sheet_name}")
    rows = tables[sheet_name]
    sliced = [
        [serialize_val(rows[r_idx][c_idx]) if c_idx < len(rows[r_idx]) else None for c_idx in range(c1 - 1, c2)]
        for r_idx in range(r1 - 1, min(r2, len(rows)))
    ]
    return {
        "file": os.path.basename(path),
        "sheet": sheet_name,
        "range": f"{index_to_col_letter(c1)}{r1}:{index_to_col_letter(c2)}{r2}",
        "values": sliced,
        "formulas": [],
    }
