"""Deterministic filtering, grouping, and aggregation over Excel/CSV workbooks."""
import os
from collections import defaultdict
from typing import Any, Dict, List, Tuple

from common.utils import detect_unit_hints, index_to_col_letter, serialize_val, to_number
from workbook.inspect_read import load_workbook_tables


def match_filter(val: Any, flt: Dict[str, Any]) -> bool:
    op = flt.get("op", "eq")
    target = flt.get("value")
    if op == "eq":
        return str(val) == str(target) if val is not None else target is None
    if op == "neq":
        return str(val) != str(target)
    if op == "in":
        return val in (target or []) or str(val) in [str(x) for x in (target or [])]
    if op == "contains":
        return val is not None and str(target) in str(val)
    num_v = to_number(val)
    num_t = to_number(target)
    # 任一侧非数值时退回字符串字典序比较（兼容 ISO 日期如 "2026-01" 的范围过滤）
    if num_v is None or num_t is None:
        s_v = "" if val is None else str(val)
        s_t = "" if target is None else str(target)
        return {"gt": s_v > s_t, "gte": s_v >= s_t, "lt": s_v < s_t, "lte": s_v <= s_t}.get(op, False)
    return {"gt": num_v > num_t, "gte": num_v >= num_t, "lt": num_v < num_t, "lte": num_v <= num_t}.get(op, False)


def handle_workbook_aggregate(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    sheet = params.get("sheet")
    header_row = int(params.get("headerRow", 1))
    filters = params.get("filters") or []
    group_by = params.get("groupBy") or []
    metrics = params.get("metrics") or []
    unit = params.get("unit")
    limit = int(params.get("limit", 100))

    tables = load_workbook_tables(path)
    sheet_name = sheet or next(iter(tables.keys()))
    if sheet_name not in tables:
        raise ValueError(f"Sheet not found: {sheet_name}")
    rows = tables[sheet_name]
    if len(rows) < header_row:
        raise ValueError(f"Header row {header_row} exceeds sheet row count {len(rows)}")

    headers = [str(c).strip() if c is not None else f"col_{i+1}" for i, c in enumerate(rows[header_row - 1])]
    records: List[Dict[str, Any]] = []
    for offset, row in enumerate(rows[header_row:]):
        if not any(c is not None and str(c).strip() != "" for c in row):
            continue
        rec = {headers[i]: (row[i] if i < len(row) else None) for i in range(len(headers))}
        rec["__row__"] = header_row + 1 + offset
        if all(match_filter(rec.get(f["column"]), f) for f in filters):
            records.append(rec)

    grouped: Dict[Tuple[Any, ...], List[Dict[str, Any]]] = defaultdict(list)
    for rec in records:
        grouped[tuple(rec.get(col) for col in group_by)].append(rec)

    result_rows: List[Dict[str, Any]] = []
    for key, grp in grouped.items():
        out: Dict[str, Any] = {col: serialize_val(key[i]) for i, col in enumerate(group_by)}
        out["_rowCount"] = len(grp)
        for m in metrics:
            col = m["column"]
            agg = m.get("agg", "sum")
            alias = m.get("as") or f"{agg}_{col}"
            nums = [n for n in (to_number(r.get(col)) for r in grp) if n is not None]
            if agg == "count":
                out[alias] = len(grp)
            elif agg == "sum":
                # 保留 6 位小数消除 IEEE-754 浮点累加尾差（如 0.30000000000000004）
                out[alias] = round(sum(nums), 6)
            elif agg == "avg":
                out[alias] = round(sum(nums) / len(nums), 6) if nums else 0
            elif agg == "min":
                out[alias] = min(nums) if nums else None
            elif agg == "max":
                out[alias] = max(nums) if nums else None
        result_rows.append(out)

    totals: Dict[str, Any] = {"matchedRows": len(records), "groupCount": len(result_rows)}
    for m in metrics:
        col = m["column"]
        agg = m.get("agg", "sum")
        alias = m.get("as") or f"{agg}_{col}"
        nums = [n for n in (to_number(r.get(col)) for r in records) if n is not None]
        if agg == "sum":
            totals[alias] = round(sum(nums), 6)
        elif agg == "count":
            totals[alias] = len(records)
        elif agg == "avg":
            totals[alias] = round(sum(nums) / len(nums), 6) if nums else 0

    last_col = index_to_col_letter(max(len(headers), 1))
    return {
        "engine": "python",
        "sourceFile": os.path.basename(path),
        "sheet": sheet_name,
        "sourceRange": f"A{header_row}:{last_col}{len(rows)}",
        "filters": filters,
        "unit": unit or (detect_unit_hints(rows)[0] if detect_unit_hints(rows) else None),
        "summary": totals,
        "rows": result_rows[:limit],
    }
