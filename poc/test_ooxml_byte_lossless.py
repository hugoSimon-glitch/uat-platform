"""PoC verifying byte-level OOXML preservation of PivotTables, customXml, and untouched sheets."""

from __future__ import annotations

import hashlib
import io
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR))

from backend.ooxml_patcher import patch_workbook_bytes  # noqa: E402

POC_DIR = Path(__file__).resolve().parent
IN_PATH = POC_DIR / "sample_ooxml_pivot.xlsx"
OUT_PATH = POC_DIR / "exported_ooxml_pivot.xlsx"


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def run_poc() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UAT Scope"
    ws.merge_cells("A1:H1")
    ws["A1"] = "Premium Collection - Manual"
    ws["A1"].fill = PatternFill("solid", fgColor="F59E0B")
    ws["A1"].font = Font(bold=True)

    headers = ["Proposal / Policy", "Test Case No.", "System", "Voucher", "Expected Result", "Tested by", "Status", "BUG JIRA No."]
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(2, idx, h)
        c.fill = PatternFill("solid", fgColor="93C5FD")
        c.font = Font(bold=True)

    ws.append(["20379321", "M01", "PRUCashier", "v00016540", "As Expected", "Sindy Chik", "", ""])
    ws.append(["20379746", "M02", "PRUCashier", "v00016547", "As Expected", "Sindy Chik", "", ""])

    gl = wb.create_sheet("GL")
    gl.append(["pol_no", "vch_no", "tran_amt_base", "Test Case Ref"])
    gl.append(["20379321", "v00016540", -7997.18, "=VLOOKUP(A2,'UAT Scope'!$A:$H,2,FALSE)"])

    piv = wb.create_sheet("LCR0760")
    piv.append(["Currency", "Premium & Levy", "Agency"])
    piv.append(["HKD", 3190818.9, 3096300.15])

    raw_buf = io.BytesIO()
    wb.save(raw_buf)
    wb.close()

    # Inject mock PivotTable XML + Microsoft Purview Sensitivity Label customXml into template ZIP
    with zipfile.ZipFile(io.BytesIO(raw_buf.getvalue()), "r") as zin:
        with zipfile.ZipFile(IN_PATH, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, zin.read(item.filename))
            zout.writestr("xl/pivotTables/pivotTable1.xml", b"<pivotTableDefinition name='LCR0760_Pivot'/>")
            zout.writestr("customXml/item1.xml", b"<msip_label classification='Restricted'/>")

    with zipfile.ZipFile(IN_PATH, "r") as zbefore:
        before_hashes = {
            name: sha256(zbefore.read(name))
            for name in [
                "xl/worksheets/sheet2.xml",
                "xl/worksheets/sheet3.xml",
                "xl/pivotTables/pivotTable1.xml",
                "customXml/item1.xml",
                "xl/styles.xml",
            ]
        }

    patched = patch_workbook_bytes(
        IN_PATH,
        "UAT Scope",
        {
            (3, 6): "Alice Chan",
            (3, 7): "Pass",
            (3, 8): "",
            (4, 6): "Bob Wong",
            (4, 7): "Fail",
            (4, 8): "JIRA-4821",
        },
    )
    OUT_PATH.write_bytes(patched)

    with zipfile.ZipFile(OUT_PATH, "r") as zafter:
        for name, expected_hash in before_hashes.items():
            actual_hash = sha256(zafter.read(name))
            assert actual_hash == expected_hash, f"Untouched entry {name} was modified!"
        wb_xml = zafter.read("xl/workbook.xml").decode("utf-8")
        assert 'fullCalcOnLoad="1"' in wb_xml

    # Verify openpyxl loads patched workbook cleanly with exact values, styles & formulas
    v_wb = openpyxl.load_workbook(OUT_PATH, data_only=False)
    assert v_wb.sheetnames == ["UAT Scope", "GL", "LCR0760"]
    v_ws = v_wb["UAT Scope"]
    assert v_ws["A1"].fill.fgColor.rgb.endswith("F59E0B")
    assert v_ws["F3"].value == "Alice Chan"
    assert v_ws["G3"].value == "Pass"
    assert v_ws["F4"].value == "Bob Wong"
    assert v_ws["G4"].value == "Fail"
    assert v_ws["H4"].value == "JIRA-4821"
    assert v_wb["GL"]["D2"].value == "=VLOOKUP(A2,'UAT Scope'!$A:$H,2,FALSE)"
    v_wb.close()

    print("✅ OOXML BYTE-LEVEL PATCHER POC PASSED (PivotTables, customXml, untouched sheets 100% SHA-256 identical)!")


if __name__ == "__main__":
    run_poc()
