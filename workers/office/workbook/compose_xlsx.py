"""Generate executive-styled, formula-driven .xlsx workbooks with auto-recalculated cached values."""
import base64
import io
import os
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List

from common.utils import blend, find_soffice, index_to_col_letter, visual_em


def handle_workbook_compose(params: Dict[str, Any]) -> Dict[str, Any]:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    accent = str(params.get("accent") or "0F3D75").upper().lstrip("#")
    tint_zebra = blend(accent, "FFFFFF", 0.94)
    tint_total = blend(accent, "FFFFFF", 0.86)
    border_side = Side(style="thin", color="CBD5E1")
    total_top = Side(style="medium", color=accent)
    cell_border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
    total_border = Border(left=border_side, right=border_side, top=total_top, bottom=total_top)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheets_spec: List[Dict[str, Any]] = params["sheets"]
    has_any_formula = False
    sheet_summaries = []

    for s_spec in sheets_spec:
        # Excel 工作表名硬限制 31 字符，超长截断避免 openpyxl 报 warning 或破坏文件结构
        ws = wb.create_sheet(title=str(s_spec["name"])[:31])
        headers: List[str] = s_spec["headers"]
        rows: List[List[Any]] = s_spec.get("rows") or []
        col_formats: Dict[str, str] = s_spec.get("columnFormats") or {}
        summary_row_mode = s_spec.get("summaryRow")  # 'sum' | 'average' | None

        cur_row = 1
        if s_spec.get("title"):
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, len(headers)))
            t_cell = ws.cell(row=1, column=1, value=s_spec["title"])
            t_cell.font = Font(name="微软雅黑", size=14, bold=True, color=accent)
            t_cell.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[1].height = 28
            cur_row = 2
            if s_spec.get("subtitle"):
                ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(1, len(headers)))
                sub_cell = ws.cell(row=2, column=1, value=s_spec["subtitle"])
                sub_cell.font = Font(name="微软雅黑", size=9.5, italic=False, color="64748B")
                sub_cell.alignment = Alignment(horizontal="left", vertical="center")
                ws.row_dimensions[2].height = 20
                cur_row = 3

        header_row_idx = cur_row
        ws.row_dimensions[header_row_idx].height = 24
        for c_idx, h_text in enumerate(headers, start=1):
            c = ws.cell(row=header_row_idx, column=c_idx, value=h_text)
            c.font = Font(name="微软雅黑", size=10.5, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=accent)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = cell_border

        ws.freeze_panes = f"A{header_row_idx + 1}"
        data_start = header_row_idx + 1

        for r_off, row_vals in enumerate(rows):
            r_num = data_start + r_off
            ws.row_dimensions[r_num].height = 21
            is_zebra = r_off % 2 == 1
            for c_idx, val in enumerate(row_vals[: len(headers)], start=1):
                c = ws.cell(row=r_num, column=c_idx, value=val)
                if isinstance(val, str) and val.startswith("="):
                    has_any_formula = True
                is_num = isinstance(val, (int, float)) and not isinstance(val, bool) or (isinstance(val, str) and val.startswith("="))
                c.font = Font(name="微软雅黑", size=10, bold=(c_idx == 1), color="1E293B")
                if is_zebra:
                    c.fill = PatternFill("solid", fgColor=tint_zebra)
                c.alignment = Alignment(horizontal="right" if is_num and c_idx > 1 else ("center" if c_idx == 1 else "left"), vertical="center")
                c.border = cell_border
                col_key = headers[c_idx - 1]
                fmt = col_formats.get(col_key) or col_formats.get(index_to_col_letter(c_idx))
                if fmt:
                    c.number_format = fmt
                elif isinstance(val, float):
                    c.number_format = "#,##0.00"
                elif isinstance(val, int) and not isinstance(val, bool) and abs(val) >= 1000:
                    c.number_format = "#,##0"

        data_end = data_start + len(rows) - 1
        if summary_row_mode in ("sum", "average") and len(rows) >= 1:
            has_any_formula = True
            tot_r = data_end + 1
            ws.row_dimensions[tot_r].height = 23
            fn_name = "SUM" if summary_row_mode == "sum" else "AVERAGE"
            lbl = "合计" if summary_row_mode == "sum" else "均值"
            for c_idx, h_name in enumerate(headers, start=1):
                col_let = index_to_col_letter(c_idx)
                c = ws.cell(row=tot_r, column=c_idx)
                c.fill = PatternFill("solid", fgColor=tint_total)
                c.font = Font(name="微软雅黑", size=10.2, bold=True, color="1E293B")
                c.border = total_border
                if c_idx == 1:
                    c.value = lbl
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    col_nums = [r[c_idx - 1] for r in rows if c_idx - 1 < len(r) and isinstance(r[c_idx - 1], (int, float)) and not isinstance(r[c_idx - 1], bool)]
                    # 百分比/比率列直接求和或算术平均在业务上失真，合计行留 "-" 占位
                    if col_nums and "%" not in h_name and "率" not in h_name:
                        c.value = f"={fn_name}({col_let}{data_start}:{col_let}{data_end})"
                        c.alignment = Alignment(horizontal="right", vertical="center")
                        fmt = col_formats.get(h_name) or ("#,##0.00" if any(isinstance(x, float) for x in col_nums) else "#,##0")
                        c.number_format = fmt
                    else:
                        c.value = "-"
                        c.alignment = Alignment(horizontal="center", vertical="center")

        # Auto-fit column widths
        for c_idx, h_text in enumerate(headers, start=1):
            col_let = index_to_col_letter(c_idx)
            max_w = visual_em(h_text) * 2.1 + 5
            for r_vals in rows:
                if c_idx - 1 < len(r_vals) and r_vals[c_idx - 1] is not None:
                    v_str = str(r_vals[c_idx - 1])
                    if not v_str.startswith("="):
                        max_w = max(max_w, visual_em(v_str) * 1.85 + 4)
            ws.column_dimensions[col_let].width = min(46.0, max(12.0, max_w))

        sheet_summaries.append({"name": ws.title, "rowCount": ws.max_row, "colCount": len(headers)})

    buf = io.BytesIO()
    wb.save(buf)
    raw_bytes = buf.getvalue()

    # openpyxl 写入公式时不会计算缓存值（<v> 为空），通过无头 LibreOffice 转存一次把计算结果写回缓存，
    # 这样下游 verify_xlsx.py（data_only=True）和无公式引擎的读取器都能直接拿到数值；
    # 独立 -env:UserInstallation= 临时目录用于隔离 LibreOffice 配置文件锁，防止并发任务互锁失败
    soffice = find_soffice()
    if has_any_formula and soffice:
        with tempfile.TemporaryDirectory() as tmpdir:
            in_fp = os.path.join(tmpdir, "draft.xlsx")
            out_dir = os.path.join(tmpdir, "out")
            os.makedirs(out_dir, exist_ok=True)
            with open(in_fp, "wb") as f:
                f.write(raw_bytes)
            profile_uri = (Path(tmpdir) / "profile").as_uri()
            proc = subprocess.run(
                [soffice, "-env:UserInstallation=" + profile_uri, "--headless", "--convert-to", "xlsx", "--outdir", out_dir, in_fp],
                capture_output=True, timeout=60,
            )
            recalc_fp = os.path.join(out_dir, "draft.xlsx")
            if proc.returncode == 0 and os.path.isfile(recalc_fp):
                with open(recalc_fp, "rb") as f:
                    raw_bytes = f.read()

    return {
        "sheetCount": len(sheet_summaries),
        "sheets": sheet_summaries,
        "hasFormulas": has_any_formula,
        "contentBase64": base64.b64encode(raw_bytes).decode("ascii"),
        "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }
