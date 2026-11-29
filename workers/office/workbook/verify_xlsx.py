"""Workbook formula & LibreOffice recalculation verification."""
import os
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List

from common.utils import EXCEL_ERRORS, find_soffice, index_to_col_letter

try:
    import openpyxl  # type: ignore
except ImportError:
    openpyxl = None


def handle_verify_workbook(params: Dict[str, Any]) -> Dict[str, Any]:
    path = params["path"]
    issues: List[Dict[str, Any]] = []
    formula_count = 0
    cached_mismatch = 0
    recalc_checked = False

    if openpyxl is not None:
        # 同步对照 data_only=True（缓存结果）与 data_only=False（原始公式），定位缺缓存值或已有错误码的单元格
        wb_val = openpyxl.load_workbook(path, data_only=True, read_only=True)
        wb_frm = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in wb_val.sheetnames:
                for r_idx, (v_row, f_row) in enumerate(
                    zip(wb_val[name].iter_rows(values_only=True), wb_frm[name].iter_rows(values_only=True)), start=1
                ):
                    for c_idx, (v, f) in enumerate(zip(v_row, f_row), start=1):
                        coord = f"{index_to_col_letter(c_idx)}{r_idx}"
                        if isinstance(f, str) and f.startswith("="):
                            formula_count += 1
                            if v is None:
                                cached_mismatch += 1
                                issues.append({"sheet": name, "cell": coord, "kind": "MISSING_CACHED_VALUE", "formula": f})
                        if isinstance(v, str) and v.strip() in EXCEL_ERRORS:
                            issues.append({"sheet": name, "cell": coord, "kind": "FORMULA_ERROR", "value": v.strip()})
        finally:
            wb_val.close()
            wb_frm.close()

    soffice = find_soffice()
    if soffice and params.get("recalculate", True):
        with tempfile.TemporaryDirectory() as tmpdir:
            # 每次调用分配独立 UserInstallation 目录，避免并行校验时多个 soffice 进程抢占同一份配置锁
            profile_uri = (Path(tmpdir) / "profile").as_uri()
            proc = subprocess.run(
                [soffice, "-env:UserInstallation=" + profile_uri, "--headless", "--convert-to", "xlsx", "--outdir", tmpdir, path],
                capture_output=True, text=True, timeout=60,
            )
            if proc.returncode == 0:
                recalc_checked = True
                out_path = os.path.join(tmpdir, os.path.basename(path))
                if os.path.exists(out_path) and openpyxl is not None:
                    wb_r = openpyxl.load_workbook(out_path, data_only=True, read_only=True)
                    try:
                        for name in wb_r.sheetnames:
                            for r_idx, row in enumerate(wb_r[name].iter_rows(values_only=True), start=1):
                                for c_idx, v in enumerate(row, start=1):
                                    if isinstance(v, str) and v.strip() in EXCEL_ERRORS:
                                        issues.append({
                                            "sheet": name,
                                            "cell": f"{index_to_col_letter(c_idx)}{r_idx}",
                                            "kind": "RECALC_ERROR",
                                            "value": v.strip(),
                                        })
                    finally:
                        wb_r.close()

    return {
        "passed": len(issues) == 0,
        "formulaCount": formula_count,
        "cachedMissingCount": cached_mismatch,
        "recalcChecked": recalc_checked,
        "issues": issues,
    }
