"""Minimal PoC verifying lossless multi-row + merged-cell round-trip with openpyxl."""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import openpyxl

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR))

from backend.excel_engine import (  # noqa: E402
    export_lossless_workbook,
    generate_sample_uat_workbook_bytes,
    inspect_workbook,
    parse_workbook_for_import,
)

POC_DIR = Path(__file__).resolve().parent
SAMPLE_PATH = POC_DIR / "sample_complex_uat.xlsx"
EXPORT_PATH = POC_DIR / "exported_roundtrip_uat.xlsx"


def run_poc() -> None:
    print("=== Step 1: Generate complex multi-row & merged UAT sample (.xlsx) ===")
    SAMPLE_PATH.write_bytes(generate_sample_uat_workbook_bytes())

    print("=== Step 2: Auto-detect sheet, header row, mapping & multi-row cases ===")
    inspected = inspect_workbook(SAMPLE_PATH)
    assert inspected["selectedSheetName"] == "Test Cases", f"Unexpected sheet: {inspected['selectedSheetName']}"
    assert inspected["headerRow"] == 4, f"Unexpected headerRow: {inspected['headerRow']}"

    cases, warnings = parse_workbook_for_import(
        SAMPLE_PATH,
        inspected["selectedSheetName"],
        inspected["headerRow"],
        inspected["columnMapping"],
    )
    assert len(cases) == 5, f"Expected 5 cases, got {len(cases)}"
    assert len(cases[0]["steps"]) == 3, "TC-001 (merged) should have 3 steps"
    assert len(cases[1]["steps"]) == 3, "TC-002 (unmerged continuation) should have 3 steps"
    assert len(cases[2]["steps"]) == 2, "TC-003 (merged) should have 2 steps"
    print(
        "Parsed OK:",
        [f"{c['caseKey']} (rows {c['sourceStartRow']}-{c['sourceEndRow']}, {len(c['steps'])} steps)" for c in cases],
    )

    print("=== Step 3: Patch execution results & export lossless workbook ===")
    db_like_cases = []
    for c in cases:
        db_like_cases.append(
            {
                "case_key": c["caseKey"],
                "status": c["status"],
                "actual_result": c["actualResult"],
                "tester": c["tester"],
                "executed_at": c["executedAt"],
                "notes": c["notes"],
                "initial_evidence_text": c["initialEvidenceText"],
                "source_start_row": c["sourceStartRow"],
                "source_end_row": c["sourceEndRow"],
                "steps": [
                    {
                        "step_no": s["stepNo"],
                        "actual_result": s["actualResult"],
                        "step_status": s["stepStatus"],
                        "source_row_index": s["sourceRowIndex"],
                    }
                    for s in c["steps"]
                ],
                "evidences": [],
            }
        )

    # Update TC-001 (merged)
    db_like_cases[0]["status"] = "Pass"
    db_like_cases[0]["tester"] = "陳小明"
    db_like_cases[0]["notes"] = "2FA 全程通過"
    db_like_cases[0]["steps"][0]["actual_result"] = "OTP 視窗 1 秒內彈出"
    db_like_cases[0]["steps"][1]["actual_result"] = "OTP 驗證成功"
    db_like_cases[0]["steps"][2]["actual_result"] = "總覽結餘正確"
    db_like_cases[0]["steps"][2]["step_status"] = "Pass"
    db_like_cases[0]["evidences"] = [
        {"original_name": "TC001_otp.png", "caption": "OTP 畫面", "step_no": "2"},
    ]

    # Update TC-002 (unmerged continuation rows)
    db_like_cases[1]["status"] = "Fail"
    db_like_cases[1]["tester"] = "李美玲"
    db_like_cases[1]["steps"][2]["actual_result"] = "生物認證後回傳 HTTP 500"
    db_like_cases[1]["steps"][2]["step_status"] = "Fail"

    run_meta = {
        "sheet_name": inspected["selectedSheetName"],
        "column_mapping_json": json.dumps(inspected["columnMapping"]),
    }
    exported_bytes, is_xlsm = export_lossless_workbook(SAMPLE_PATH, run_meta, db_like_cases)
    assert not is_xlsm
    EXPORT_PATH.write_bytes(exported_bytes)

    print("=== Step 4: Reload exported .xlsx and assert 100% lossless preservation ===")
    wb = openpyxl.load_workbook(str(EXPORT_PATH), data_only=False)
    assert wb.sheetnames == ["Summary", "Test Cases"]

    # Check fullCalcOnLoad in XML
    with zipfile.ZipFile(EXPORT_PATH, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        assert "fullCalcOnLoad" in wb_xml, "fullCalcOnLoad must be written into xl/workbook.xml"

    # Check Summary formulas & formatting
    sum_ws = wb["Summary"]
    assert sum_ws["B4"].value == "=COUNTA('Test Cases'!A5:A14)"
    assert sum_ws["B5"].value == "=COUNTIF('Test Cases'!J5:J14,\"Pass\")"
    assert sum_ws["B9"].number_format == "0.0%"

    # Check Test Cases merges, styles, frozen pane, data validations, unmapped column O
    ws = wb["Test Cases"]
    assert ws.freeze_panes == "A5"
    assert ws["A4"].fill.fgColor.rgb.endswith("1D4ED8")
    assert ws["A4"].font.bold is True
    assert len(ws.data_validations.dataValidation) >= 1

    merges = {str(r) for r in ws.merged_cells.ranges}
    for expected in ["A1:O1", "A5:A7", "J5:J7", "K5:K7", "M5:M7", "N5:N7", "O5:O7", "A11:A12", "J11:J12"]:
        assert expected in merges, f"Missing merge {expected} (got {merges})"

    # Unmapped custom column O preserved verbatim
    assert ws["O5"].value == "P0 必測路徑 — 請勿刪除"
    assert ws["O8"].value == "需與財務部對帳"
    assert ws["O11"].value == "法遵檢核點 #C-08"

    # Patched values accurate on exact master & step rows
    assert ws["J5"].value == "Pass"
    assert ws["K5"].value == "陳小明"
    assert ws["N5"].value == "2FA 全程通過"
    assert ws["M5"].value == "[Step 2] TC001_otp.png (OTP 畫面)"
    assert ws["H5"].value == "OTP 視窗 1 秒內彈出"
    assert ws["H6"].value == "OTP 驗證成功"
    assert ws["H7"].value == "總覽結餘正確"
    assert ws["I7"].value == "Pass"

    assert ws["J8"].value == "Fail"
    assert ws["K8"].value == "李美玲"
    assert ws["H10"].value == "生物認證後回傳 HTTP 500"
    assert ws["I10"].value == "Fail"

    # Untouched TC-004 preserved
    assert ws["J13"].value == "Pending"

    wb.close()
    print("✅ ALL PYTHON OPENPYXL LOSSLESS ASSERTIONS PASSED!")


if __name__ == "__main__":
    run_poc()
