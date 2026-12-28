"""End-to-end verification suite for the Python FastAPI + openpyxl UAT Platform."""

from __future__ import annotations

import base64
import io
import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR))

TMP_DATA_DIR = tempfile.mkdtemp(prefix="uat_py_e2e_")
os.environ["UAT_DATA_DIR"] = TMP_DATA_DIR

from app import create_app  # noqa: E402

TINY_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


def run_e2e() -> None:
    app = create_app()
    client = TestClient(app)

    print(f"[e2e-py] Testing against isolated dataDir={TMP_DATA_DIR}")

    # 1. Static frontend assets & health
    assert client.get("/").status_code == 200
    assert client.get("/static/styles.css").status_code == 200
    assert client.get("/static/app.js").status_code == 200

    health = client.get("/api/health").json()
    assert health["status"] == "ok"
    assert health["runtime"] == "python-fastapi"

    # Empty state
    assert client.get("/api/runs").json()["runs"] == []

    # 2. Error handling: wrong extension & corrupted xlsx
    r_bad_ext = client.post(
        "/api/import/inspect",
        files={"file": ("notes.txt", b"hello", "text/plain")},
    )
    assert r_bad_ext.status_code == 400
    assert "error" in r_bad_ext.json()

    r_corrupt = client.post(
        "/api/import/inspect",
        files={"file": ("broken.xlsx", b"not-a-valid-zip", "application/octet-stream")},
    )
    assert r_corrupt.status_code == 400

    # 3. Download built-in multirow sample Excel -> inspect -> preview -> commit
    r_sample = client.get("/api/sample-excel?template=multirow")
    assert r_sample.status_code == 200
    sample_bytes = r_sample.content
    assert len(sample_bytes) > 4000

    r_inspect = client.post(
        "/api/import/inspect",
        files={
            "file": (
                "企業網銀_UAT腳本.xlsx",
                sample_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert r_inspect.status_code == 200, r_inspect.text
    inspected = r_inspect.json()
    assert inspected["selectedSheetName"] == "Test Cases"
    assert inspected["headerRow"] == 4
    assert inspected["parsedSummary"]["totalCases"] == 5
    assert inspected["parsedSummary"]["totalSteps"] == 10
    assert inspected["parsedSummary"]["multiRowCases"] == 3

    r_preview = client.post(
        "/api/import/preview",
        json={
            "token": inspected["token"],
            "sheetName": inspected["selectedSheetName"],
            "headerRow": inspected["headerRow"],
            "columnMapping": inspected["columnMapping"],
        },
    )
    assert r_preview.status_code == 200

    r_commit = client.post(
        "/api/import/commit",
        json={
            "token": inspected["token"],
            "originalFilename": inspected["originalFilename"],
            "runName": "網銀 v2.4 Python E2E 驗證",
            "description": "驗證多列步驟與合併儲存格",
            "sheetName": inspected["selectedSheetName"],
            "headerRow": inspected["headerRow"],
            "columnMapping": inspected["columnMapping"],
        },
    )
    assert r_commit.status_code == 201, r_commit.text
    run = r_commit.json()["run"]
    assert run["stats"]["total"] == 5
    assert run["stats"]["stepCount"] == 10

    # 4. Load full run detail
    detail = client.get(f"/api/runs/{run['id']}").json()
    tc1 = next(c for c in detail["cases"] if c["case_key"] == "TC-001")
    tc2 = next(c for c in detail["cases"] if c["case_key"] == "TC-002")
    assert len(tc1["steps"]) == 3
    assert len(tc2["steps"]) == 3

    # 5. Update TC-001 (merged) & TC-002 (unmerged continuation)
    r_patch1 = client.patch(
        f"/api/cases/{tc1['id']}",
        json={
            "expectedVersion": tc1["version"],
            "status": "Pass",
            "tester": "陳小明",
            "notes": "所有雙重認證步驟通過",
            "steps": [
                {"id": tc1["steps"][0]["id"], "actual_result": "OTP 視窗 1 秒內彈出", "step_status": "Pass"},
                {"id": tc1["steps"][1]["id"], "actual_result": "OTP 驗證成功", "step_status": "Pass"},
                {"id": tc1["steps"][2]["id"], "actual_result": "總覽顯示正確港幣結餘", "step_status": "Pass"},
            ],
        },
    )
    assert r_patch1.status_code == 200
    assert r_patch1.json()["testCase"]["version"] == 2
    assert r_patch1.json()["stats"]["Pass"] == 1

    # 6. Optimistic concurrency conflict (409)
    r_conflict = client.patch(
        f"/api/cases/{tc1['id']}",
        json={"expectedVersion": 1, "status": "Fail", "tester": "衝突測試員"},
    )
    assert r_conflict.status_code == 409
    assert r_conflict.json()["code"] == "VERSION_CONFLICT"
    assert r_conflict.json()["latestCase"]["version"] == 2

    r_patch2 = client.patch(
        f"/api/cases/{tc2['id']}",
        json={
            "expectedVersion": tc2["version"],
            "status": "Fail",
            "tester": "李美玲",
            "steps": [
                {"id": tc2["steps"][0]["id"], "actual_result": "頁面載入正常", "step_status": "Pass"},
                {"id": tc2["steps"][1]["id"], "actual_result": "收款人預覽正常", "step_status": "Pass"},
                {"id": tc2["steps"][2]["id"], "actual_result": "生物認證後出現 HTTP 500", "step_status": "Fail"},
            ],
        },
    )
    assert r_patch2.status_code == 200

    # 7. Evidence upload validation + Chinese filename + step linkage + file stream
    r_bad_ev = client.post(
        f"/api/cases/{tc1['id']}/evidences",
        files={"file": ("malware.exe", b"MZ", "application/octet-stream")},
    )
    assert r_bad_ev.status_code == 400

    r_ev1 = client.post(
        f"/api/cases/{tc1['id']}/evidences",
        files={"file": ("TC001_OTP成功截圖.png", TINY_PNG, "image/png")},
        data={"caption": "OTP 驗證通過畫面", "uploadedBy": "陳小明", "stepId": tc1["steps"][1]["id"]},
    )
    assert r_ev1.status_code == 201, r_ev1.text
    ev1 = r_ev1.json()["evidence"]
    assert ev1["original_name"] == "TC001_OTP成功截圖.png"
    assert ev1["step_no"] == "2"

    r_file = client.get(f"/api/evidences/{ev1['id']}/file")
    assert r_file.status_code == 200
    assert r_file.content == TINY_PNG

    # 8. Lossless Excel export verification
    r_exp = client.get(f"/api/runs/{run['id']}/export")
    assert r_exp.status_code == 200
    exp_bytes = r_exp.content

    with zipfile.ZipFile(io.BytesIO(exp_bytes), "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        assert "fullCalcOnLoad" in wb_xml

    wb = openpyxl.load_workbook(io.BytesIO(exp_bytes), data_only=False)
    assert wb.sheetnames == ["Summary", "Test Cases"]

    sum_ws = wb["Summary"]
    assert sum_ws["B4"].value == "=COUNTA('Test Cases'!A5:A14)"
    assert sum_ws["B5"].value == "=COUNTIF('Test Cases'!J5:J14,\"Pass\")"
    assert sum_ws["B9"].number_format == "0.0%"

    ws = wb["Test Cases"]
    assert ws.freeze_panes == "A5"
    assert ws["A4"].fill.fgColor.rgb.endswith("1D4ED8")
    merges = {str(r) for r in ws.merged_cells.ranges}
    for m in ["A1:O1", "A5:A7", "J5:J7", "K5:K7", "M5:M7", "N5:N7", "O5:O7", "A11:A12", "J11:J12", "O11:O12"]:
        assert m in merges, f"Missing merge {m}"

    # Mapped Notes (N) written, unmapped custom column (O) untouched!
    assert ws["N5"].value == "所有雙重認證步驟通過"
    assert ws["O5"].value == "P0 必測路徑 — 請勿刪除"
    assert ws["O8"].value == "需與財務部對帳"
    assert ws["O11"].value == "法遵檢核點 #C-08"

    # Patched TC-001 (merged)
    assert ws["J5"].value == "Pass"
    assert ws["K5"].value == "陳小明"
    assert ws["M5"].value == "[Step 2] TC001_OTP成功截圖.png (OTP 驗證通過畫面)"
    assert ws["H5"].value == "OTP 視窗 1 秒內彈出"
    assert ws["H6"].value == "OTP 驗證成功"
    assert ws["H7"].value == "總覽顯示正確港幣結餘"
    assert ws["I7"].value == "Pass"

    # Patched TC-002 (unmerged continuation rows)
    assert ws["J8"].value == "Fail"
    assert ws["K8"].value == "李美玲"
    assert ws["H10"].value == "生物認證後出現 HTTP 500"
    assert ws["I10"].value == "Fail"

    # Untouched TC-004
    assert ws["J13"].value == "Pending"
    wb.close()

    # 9. Portable Python Location API verification (discover, verify, reject non-python, save)
    py_status = client.get("/api/system/python").json()
    assert py_status["activeRuntime"]["ready"] is True
    assert py_status["activeRuntime"]["versionOk"] is True

    disc = client.get("/api/system/python/discover").json()
    assert len(disc["candidates"]) >= 1

    # Verify current python executable succeeds
    r_verify_ok = client.post("/api/system/python/verify", json={"pythonPath": sys.executable})
    assert r_verify_ok.status_code == 200
    assert r_verify_ok.json()["verification"]["ready"] is True

    # Reject non-existent path & non-python executable for security
    assert client.post("/api/system/python/verify", json={"pythonPath": "Z:/does_not_exist/python.exe"}).status_code == 400
    assert client.post("/api/system/python/verify", json={"pythonPath": str(ROOT_DIR / "README.md")}).status_code == 400

    # Save & restore python_location.json cleanly
    cfg_file = ROOT_DIR / "python_location.json"
    orig_cfg_text = cfg_file.read_text(encoding="utf-8") if cfg_file.exists() else None
    try:
        r_save = client.post("/api/system/python/save", json={"pythonPath": sys.executable, "dataDir": ""})
        assert r_save.status_code == 200
        assert Path(r_save.json()["config"]["pythonPath"]).resolve() == Path(sys.executable).resolve()
    finally:
        if orig_cfg_text is not None:
            cfg_file.write_text(orig_cfg_text, encoding="utf-8")
        elif cfg_file.exists():
            cfg_file.unlink()

    # 10. Wide-table Payment Kiosk sample: section banners, extra business fields, BUG JIRA No., cross-sheet lookup & byte-level export
    r_kiosk = client.post("/api/runs/sample", json={"template": "kiosk"})
    assert r_kiosk.status_code == 201, r_kiosk.text
    kiosk_run = r_kiosk.json()["run"]
    assert kiosk_run["sheet_name"] == "UAT Scope"
    assert kiosk_run["header_row"] == 2
    assert kiosk_run["stats"]["total"] == 5, f"Expected 5 kiosk cases (ignoring section banner), got {kiosk_run['stats']['total']}"

    kiosk_detail = client.get(f"/api/runs/{kiosk_run['id']}").json()
    m01 = next(c for c in kiosk_detail["cases"] if c["case_key"] == "M01")
    m11 = next(c for c in kiosk_detail["cases"] if c["case_key"] == "M11")
    assert m01["section"] == "Premium Collection - Manual"
    assert m11["section"] == "Kiosk - Refund"
    assert m01["module"] == "CashierApp"
    extra_map = {f["label"]: f["value"] for f in m01["extra_fields"]}
    assert extra_map["Proposal / Policy"] == "90100001"
    assert extra_map["Voucher"] == "V00016540"
    assert extra_map["Card type"] == "Local VM"

    # Cross-sheet reconciliation lookup for M01 -> must find GL & LAC0060R02 rows!
    refs = client.get(f"/api/cases/{m01['id']}/references").json()
    ref_sheets = {s["sheetName"]: s for s in refs["sheets"]}
    assert "GL" in ref_sheets and ref_sheets["GL"]["matchCount"] >= 3
    assert "LAC0060R02" in ref_sheets and ref_sheets["LAC0060R02"]["matchCount"] >= 1

    # Update M01 with Fail + BUG JIRA No. + Remarks, then verify byte-level lossless export!
    r_kpatch = client.patch(
        f"/api/cases/{m01['id']}",
        json={
            "expectedVersion": m01["version"],
            "status": "Fail",
            "tester": "Sindy Chik",
            "bug_ref": "JIRA-4821",
            "notes": "GL bank charge mismatch",
        },
    )
    assert r_kpatch.status_code == 200

    k_exp_bytes = client.get(f"/api/runs/{kiosk_run['id']}/export").content
    k_wb = openpyxl.load_workbook(io.BytesIO(k_exp_bytes), data_only=False)
    assert k_wb.sheetnames == ["UAT Scope", "Collection -->", "GL", "LAC0060R02"]
    k_ws = k_wb["UAT Scope"]
    assert k_ws["M3"].value == "Sindy Chik"
    assert k_ws["N3"].value == "Fail"
    assert k_ws["O3"].value == "JIRA-4821"
    assert k_ws["P3"].value == "GL bank charge mismatch"
    # Original untouched business data & cross-sheet VLOOKUP preserved
    assert k_ws["A3"].value == "90100001"
    assert k_wb["LAC0060R02"]["H2"].value == "=VLOOKUP(E2,'UAT Scope'!$A:$P,14,FALSE)"
    k_wb.close()

    # 11. Delete cleanup
    assert client.delete(f"/api/runs/{run['id']}").status_code == 200
    assert client.delete(f"/api/runs/{kiosk_run['id']}").status_code == 200
    assert client.get("/api/runs").json()["runs"] == []

    print("✅ ALL PYTHON E2E, WIDE-TABLE KIOSK, CROSS-SHEET LOOKUP, OOXML BYTE-LOSSLESS & PORTABLE PY TESTS PASSED!")


if __name__ == "__main__":
    try:
        run_e2e()
    finally:
        shutil.rmtree(TMP_DATA_DIR, ignore_errors=True)
