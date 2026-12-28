from __future__ import annotations

import json
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import quote

from fastapi import APIRouter, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel

from .db import get_connection, now_iso
from .py_env import (
    browse_python_file_native,
    discover_portable_pythons,
    get_runtime_status,
    inspect_python_executable,
    install_requirements_into_python,
    save_python_config,
)
from .excel_engine import (
    MAPPING_FIELDS,
    VALID_STATUSES,
    export_lossless_workbook,
    extract_lookup_keys_for_case,
    find_cross_sheet_references,
    generate_sample_uat_workbook_bytes,
    inspect_workbook,
    parse_workbook_for_import,
)
from .storage import (
    ALLOWED_EVIDENCE_EXTS,
    MAX_EVIDENCE_BYTES,
    MAX_EXCEL_BYTES,
    cleanup_stale_temp_files,
    delete_run_directory,
    delete_stored_file,
    find_temp_file_by_token,
    resolve_stored_path,
    sanitize_filename,
    save_evidence_bytes,
    save_temp_upload_bytes,
    save_template_bytes,
)

router = APIRouter(prefix="/api")


class SampleRunRequest(BaseModel):
    name: str | None = None
    template: str = "kiosk"


class ImportPreviewRequest(BaseModel):
    token: str
    sheetName: str | None = None
    headerRow: int | None = None
    columnMapping: dict[str, int | None] | None = None


class ImportCommitRequest(BaseModel):
    token: str
    originalFilename: str | None = None
    runName: str
    description: str = ""
    sheetName: str
    headerRow: int
    columnMapping: dict[str, int | None] = {}


class StepPatchItem(BaseModel):
    id: str
    actual_result: str = ""
    step_status: str = ""


class CasePatchRequest(BaseModel):
    expectedVersion: int | None = None
    status: str | None = None
    actual_result: str | None = None
    tester: str | None = None
    executed_at: str | None = None
    bug_ref: str | None = None
    notes: str | None = None
    steps: list[StepPatchItem] | None = None


class EvidencePatchRequest(BaseModel):
    caption: str | None = None
    stepId: str | None = None


class PythonPathRequest(BaseModel):
    pythonPath: str


class PythonSaveRequest(BaseModel):
    pythonPath: str = ""
    dataDir: str = ""


def _row_dict(row) -> dict[str, Any]:
    return dict(row) if row is not None else {}


def _format_run_stats(conn, run_id: str) -> dict[str, int]:
    rows = conn.execute(
        "SELECT status, COUNT(*) AS cnt FROM test_cases WHERE run_id = ? GROUP BY status",
        (run_id,),
    ).fetchall()
    stats = {"total": 0, "Pass": 0, "Fail": 0, "Blocked": 0, "N/A": 0, "Pending": 0}
    for r in rows:
        cnt = int(r["cnt"] or 0)
        stats["total"] += cnt
        st = r["status"]
        if st in stats:
            stats[st] = cnt
        else:
            stats["Pending"] += cnt

    ev_cnt = conn.execute(
        "SELECT COUNT(*) AS cnt FROM evidences e JOIN test_cases c ON e.case_id = c.id WHERE c.run_id = ?",
        (run_id,),
    ).fetchone()["cnt"]
    step_cnt = conn.execute(
        "SELECT COUNT(*) AS cnt FROM test_steps s JOIN test_cases c ON s.case_id = c.id WHERE c.run_id = ?",
        (run_id,),
    ).fetchone()["cnt"]

    stats["evidenceCount"] = int(ev_cnt or 0)
    stats["stepCount"] = int(step_cnt or 0)
    return stats


def _serialize_run(conn, row) -> dict[str, Any]:
    d = _row_dict(row)
    d["columnMapping"] = json.loads(d.get("column_mapping_json") or "{}")
    d["warnings"] = json.loads(d.get("warnings_json") or "[]")
    d["stats"] = _format_run_stats(conn, d["id"])
    return d


def _load_full_cases_for_run(conn, run_id: str) -> list[dict[str, Any]]:
    cases = [
        dict(r)
        for r in conn.execute(
            "SELECT * FROM test_cases WHERE run_id = ? ORDER BY sort_order ASC", (run_id,)
        ).fetchall()
    ]
    if not cases:
        return []

    steps = [
        dict(r)
        for r in conn.execute(
            """
            SELECT s.* FROM test_steps s
            JOIN test_cases c ON s.case_id = c.id
            WHERE c.run_id = ?
            ORDER BY s.sort_order ASC
            """,
            (run_id,),
        ).fetchall()
    ]
    evidences = [
        dict(r)
        for r in conn.execute(
            """
            SELECT e.*, s.step_no FROM evidences e
            JOIN test_cases c ON e.case_id = c.id
            LEFT JOIN test_steps s ON e.step_id = s.id
            WHERE c.run_id = ?
            ORDER BY e.created_at DESC
            """,
            (run_id,),
        ).fetchall()
    ]

    steps_by_case: dict[str, list[dict[str, Any]]] = {}
    for s in steps:
        steps_by_case.setdefault(s["case_id"], []).append(s)

    ev_by_case: dict[str, list[dict[str, Any]]] = {}
    for e in evidences:
        ev_by_case.setdefault(e["case_id"], []).append(e)

    for c in cases:
        c["extra_fields"] = json.loads(c.get("extra_fields_json") or "[]")
        c["steps"] = steps_by_case.get(c["id"], [])
        c["evidences"] = ev_by_case.get(c["id"], [])
    return cases


def _load_single_case(conn, case_id: str) -> dict[str, Any] | None:
    row = conn.execute("SELECT * FROM test_cases WHERE id = ?", (case_id,)).fetchone()
    if not row:
        return None
    tc = dict(row)
    tc["extra_fields"] = json.loads(tc.get("extra_fields_json") or "[]")
    tc["steps"] = [
        dict(r)
        for r in conn.execute(
            "SELECT * FROM test_steps WHERE case_id = ? ORDER BY sort_order ASC", (case_id,)
        ).fetchall()
    ]
    tc["evidences"] = [
        dict(r)
        for r in conn.execute(
            """
            SELECT e.*, s.step_no FROM evidences e
            LEFT JOIN test_steps s ON e.step_id = s.id
            WHERE e.case_id = ?
            ORDER BY e.created_at DESC
            """,
            (case_id,),
        ).fetchall()
    ]
    return tc


def _insert_run_transaction(
    conn,
    *,
    name: str,
    description: str,
    original_filename: str,
    template_path: str,
    sheet_name: str,
    header_row: int,
    column_mapping: dict[str, int | None],
    warnings: list[str],
    cases: list[dict[str, Any]],
) -> str:
    run_id = str(uuid.uuid4())
    ts = now_iso()

    with conn:
        conn.execute(
            """
            INSERT INTO test_runs (
                id, name, description, original_filename, template_path,
                sheet_name, header_row, column_mapping_json, warnings_json, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                run_id,
                name,
                description,
                original_filename,
                template_path,
                sheet_name,
                header_row,
                json.dumps(column_mapping, ensure_ascii=False),
                json.dumps(warnings, ensure_ascii=False),
                ts,
                ts,
            ),
        )

        for idx, tc in enumerate(cases, start=1):
            case_id = str(uuid.uuid4())
            conn.execute(
                """
                INSERT INTO test_cases (
                    id, run_id, case_key, module, section, title, precondition, status, actual_result,
                    tester, executed_at, bug_ref, notes, initial_evidence_text, extra_fields_json,
                    source_start_row, source_end_row, sort_order, version, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                """,
                (
                    case_id,
                    run_id,
                    tc["caseKey"],
                    tc.get("module", ""),
                    tc.get("section", ""),
                    tc["title"],
                    tc.get("precondition", ""),
                    tc.get("status", "Pending"),
                    tc.get("actualResult", ""),
                    tc.get("tester", ""),
                    tc.get("executedAt", ""),
                    tc.get("bugRef", ""),
                    tc.get("notes", ""),
                    tc.get("initialEvidenceText", ""),
                    json.dumps(tc.get("extraFields") or [], ensure_ascii=False),
                    int(tc["sourceStartRow"]),
                    int(tc["sourceEndRow"]),
                    idx,
                    ts,
                ),
            )
            for s_idx, st in enumerate(tc.get("steps") or [], start=1):
                conn.execute(
                    """
                    INSERT INTO test_steps (
                        id, case_id, step_no, action, expected_result, actual_result,
                        step_status, source_row_index, sort_order
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(uuid.uuid4()),
                        case_id,
                        str(st.get("stepNo") or s_idx),
                        st.get("action", ""),
                        st.get("expectedResult", ""),
                        st.get("actualResult", ""),
                        st.get("stepStatus", ""),
                        int(st["sourceRowIndex"]),
                        s_idx,
                    ),
                )

    return run_id


@router.get("/health")
def health():
    return {"status": "ok", "runtime": "python-fastapi", "time": now_iso()}


@router.get("/meta")
def meta():
    return {
        "statuses": VALID_STATUSES,
        "mappingFields": MAPPING_FIELDS,
        "maxEvidenceBytes": MAX_EVIDENCE_BYTES,
        "maxExcelBytes": MAX_EXCEL_BYTES,
        "allowedEvidenceExts": sorted(ALLOWED_EVIDENCE_EXTS),
    }


@router.get("/sample-excel")
def download_sample_excel(template: str = Query("kiosk")):
    tpl = "kiosk" if template == "kiosk" else "multirow"
    data = generate_sample_uat_workbook_bytes(tpl)
    filename = (
        "Sample_UAT_Payment_Kiosk_Reconciliation.xlsx"
        if tpl == "kiosk"
        else "Sample_UAT_MultiRow_Merged.xlsx"
    )
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@router.post("/runs/sample", status_code=201)
def create_sample_run(payload: SampleRunRequest | None = None):
    tpl = payload.template if payload and payload.template in {"kiosk", "multirow"} else "kiosk"
    data = generate_sample_uat_workbook_bytes(tpl)
    original_filename = (
        "Sample_UAT_Payment_Kiosk_Reconciliation.xlsx"
        if tpl == "kiosk"
        else "Sample_UAT_MultiRow_Merged.xlsx"
    )
    template_path = save_template_bytes(data, original_filename)
    full_path = resolve_stored_path(template_path)

    inspected = inspect_workbook(full_path)
    cases, warnings = parse_workbook_for_import(
        full_path,
        inspected["selectedSheetName"],
        inspected["headerRow"],
        inspected["columnMapping"],
    )

    default_name = (
        "範例批次 — Payment Kiosk 財務對帳 UAT"
        if tpl == "kiosk"
        else "範例批次 — 企業網銀多列合併 UAT"
    )
    default_desc = (
        "脫敏示範：寬表 UAT Scope（含 Policy/Voucher/BUG JIRA No.、分區標題）與跨分頁 GL / LAC0060R02 VLOOKUP 對帳報表。"
        if tpl == "kiosk"
        else "內建示範：Summary 公式分頁、縱向合併儲存格多列步驟、未合併延續列與自訂額外欄位。"
    )
    run_name = (payload.name.strip() if payload and payload.name else "") or default_name

    conn = get_connection()
    try:
        run_id = _insert_run_transaction(
            conn,
            name=run_name,
            description=default_desc,
            original_filename=original_filename,
            template_path=template_path,
            sheet_name=inspected["selectedSheetName"],
            header_row=inspected["headerRow"],
            column_mapping=inspected["columnMapping"],
            warnings=warnings,
            cases=cases,
        )
        row = conn.execute("SELECT * FROM test_runs WHERE id = ?", (run_id,)).fetchone()
        return {"run": _serialize_run(conn, row)}
    except Exception:
        delete_stored_file(template_path)
        raise
    finally:
        conn.close()


@router.post("/import/inspect")
async def import_inspect(file: UploadFile = File(...)):
    cleanup_stale_temp_files()
    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="請選擇要匯入的 Excel 檔案（檔案不可為空）。")
    if len(raw_bytes) > MAX_EXCEL_BYTES:
        raise HTTPException(
            status_code=400,
            detail=f"檔案大小超過上限（最大 {MAX_EXCEL_BYTES // (1024 * 1024)} MB）。",
        )

    original_filename = sanitize_filename(file.filename)
    ext = Path(original_filename).suffix.lower()
    if ext == ".xls":
        raise HTTPException(status_code=400, detail="不支援舊版二進位 .xls 格式，請先於 Excel 另存為 .xlsx 後再匯入。")
    if ext not in {".xlsx", ".xlsm"}:
        raise HTTPException(status_code=400, detail=f"檔案格式不支援（收到「{ext or '無副檔名'}」），請上傳 .xlsx 或 .xlsm 檔案。")

    temp = save_temp_upload_bytes(raw_bytes, original_filename)
    try:
        inspection = inspect_workbook(temp["full_path"])
        file_warnings = []
        if ext == ".xlsm":
            file_warnings.append("偵測到 .xlsm 巨集檔案：匯出時將以 openpyxl keep_vba=True 保留原巨集結構，但仍建議匯出後於 Excel 覆核巨集運作。")
        return {
            "token": temp["token"],
            "originalFilename": original_filename,
            "fileWarnings": file_warnings,
            **inspection,
        }
    except ValueError as exc:
        delete_stored_file(temp["relative_path"])
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/import/preview")
def import_preview(payload: ImportPreviewRequest):
    temp = find_temp_file_by_token(payload.token)
    if not temp:
        raise HTTPException(status_code=404, detail="暫存檔案已過期或不存在，請重新上傳 Excel 檔案。")
    try:
        inspection = inspect_workbook(
            temp["full_path"],
            sheet_name=payload.sheetName,
            header_row=payload.headerRow,
            column_mapping=payload.columnMapping,
        )
        return {"token": payload.token, **inspection}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=f"預覽解析失敗：{exc}") from exc


@router.post("/import/commit", status_code=201)
def import_commit(payload: ImportCommitRequest):
    temp = find_temp_file_by_token(payload.token)
    if not temp:
        raise HTTPException(status_code=404, detail="暫存檔案已過期或不存在，請重新上傳 Excel 檔案。")

    clean_name = (payload.runName or "").strip()
    if not clean_name:
        raise HTTPException(status_code=400, detail="請填寫測試批次名稱（Test Run Name）。")
    if payload.headerRow < 1:
        raise HTTPException(status_code=400, detail="標題列行號必須為大於等於 1 的整數。")

    try:
        cases, warnings = parse_workbook_for_import(
            temp["full_path"],
            payload.sheetName,
            payload.headerRow,
            payload.columnMapping,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=f"匯入失敗：{exc}") from exc

    if not cases:
        raise HTTPException(
            status_code=400,
            detail="在所選工作表與標題列之後找不到任何可匯入的測試個案，請檢查標題列位置與欄位對應是否正確。",
        )

    raw_bytes = Path(temp["full_path"]).read_bytes()
    safe_orig = sanitize_filename(payload.originalFilename or "imported.xlsx")
    template_path = save_template_bytes(raw_bytes, safe_orig)

    conn = get_connection()
    try:
        run_id = _insert_run_transaction(
            conn,
            name=clean_name,
            description=(payload.description or "").strip(),
            original_filename=safe_orig,
            template_path=template_path,
            sheet_name=payload.sheetName,
            header_row=payload.headerRow,
            column_mapping=payload.columnMapping,
            warnings=warnings,
            cases=cases,
        )
        delete_stored_file(str(temp["relative_path"]))
        row = conn.execute("SELECT * FROM test_runs WHERE id = ?", (run_id,)).fetchone()
        return {"run": _serialize_run(conn, row)}
    except Exception:
        delete_stored_file(template_path)
        raise
    finally:
        conn.close()


@router.get("/runs")
def list_runs():
    conn = get_connection()
    try:
        rows = conn.execute("SELECT * FROM test_runs ORDER BY created_at DESC").fetchall()
        return {"runs": [_serialize_run(conn, r) for r in rows]}
    finally:
        conn.close()


@router.get("/runs/{run_id}")
def get_run(run_id: str):
    conn = get_connection()
    try:
        row = conn.execute("SELECT * FROM test_runs WHERE id = ?", (run_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="找不到指定的測試批次。")
        return {
            "run": _serialize_run(conn, row),
            "cases": _load_full_cases_for_run(conn, run_id),
        }
    finally:
        conn.close()


@router.delete("/runs/{run_id}")
def delete_run(run_id: str):
    conn = get_connection()
    try:
        row = conn.execute("SELECT * FROM test_runs WHERE id = ?", (run_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="找不到指定的測試批次。")
        template_path = row["template_path"]
        with conn:
            conn.execute("DELETE FROM test_runs WHERE id = ?", (run_id,))
        delete_stored_file(template_path)
        delete_run_directory(run_id)
        return {"deleted": True, "id": run_id}
    finally:
        conn.close()


@router.get("/cases/{case_id}")
def get_case(case_id: str):
    conn = get_connection()
    try:
        tc = _load_single_case(conn, case_id)
        if not tc:
            raise HTTPException(status_code=404, detail="找不到指定的測試個案。")
        return {"testCase": tc}
    finally:
        conn.close()


@router.get("/cases/{case_id}/references")
def get_case_cross_sheet_references(case_id: str):
    conn = get_connection()
    try:
        tc = _load_single_case(conn, case_id)
        if not tc:
            raise HTTPException(status_code=404, detail="找不到指定的測試個案。")
        run = conn.execute("SELECT * FROM test_runs WHERE id = ?", (tc["run_id"],)).fetchone()
        if not run:
            raise HTTPException(status_code=404, detail="找不到所屬的測試批次。")
        template_full = resolve_stored_path(run["template_path"])
        if not template_full.exists():
            raise HTTPException(status_code=404, detail="原始 Excel 母版檔案已遺失，無法查詢跨分頁對帳資料。")

        lookup_keys = extract_lookup_keys_for_case(tc)
        result = find_cross_sheet_references(template_full, run["sheet_name"], lookup_keys)
        return result
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    finally:
        conn.close()


@router.patch("/cases/{case_id}")
def update_case(case_id: str, payload: CasePatchRequest):
    conn = get_connection()
    try:
        existing = conn.execute("SELECT * FROM test_cases WHERE id = ?", (case_id,)).fetchone()
        if not existing:
            raise HTTPException(status_code=404, detail="找不到指定的測試個案。")

        if payload.expectedVersion is not None and int(payload.expectedVersion) != int(existing["version"]):
            return JSONResponse(
                status_code=409,
                content={
                    "error": "此測試個案已被其他同事更新，請重新載入最新資料後再儲存。",
                    "code": "VERSION_CONFLICT",
                    "latestCase": _load_single_case(conn, case_id),
                },
            )

        next_status = payload.status if payload.status is not None else existing["status"]
        if next_status not in VALID_STATUSES:
            raise HTTPException(
                status_code=400,
                detail=f"無效的測試狀態「{next_status}」，允許值為：{', '.join(VALID_STATUSES)}",
            )

        next_tester = payload.tester.strip() if payload.tester is not None else existing["tester"]
        next_bug_ref = payload.bug_ref.strip() if payload.bug_ref is not None else existing["bug_ref"]
        next_notes = payload.notes if payload.notes is not None else existing["notes"]
        next_actual = payload.actual_result if payload.actual_result is not None else existing["actual_result"]
        next_exec_at = payload.executed_at.strip() if payload.executed_at is not None else existing["executed_at"]

        if next_status != "Pending" and not next_exec_at:
            next_exec_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")

        if payload.steps is not None:
            for st in payload.steps:
                if st.step_status and st.step_status not in VALID_STATUSES:
                    raise HTTPException(status_code=400, detail=f"無效的步驟狀態「{st.step_status}」。")

        ts = now_iso()
        with conn:
            conn.execute(
                """
                UPDATE test_cases
                SET status = ?, actual_result = ?, tester = ?, executed_at = ?, bug_ref = ?, notes = ?,
                    version = version + 1, updated_at = ?
                WHERE id = ?
                """,
                (next_status, next_actual, next_tester, next_exec_at, next_bug_ref, next_notes, ts, case_id),
            )
            if payload.steps is not None:
                for st in payload.steps:
                    conn.execute(
                        "UPDATE test_steps SET actual_result = ?, step_status = ? WHERE id = ? AND case_id = ?",
                        (st.actual_result, st.step_status, st.id, case_id),
                    )
            conn.execute("UPDATE test_runs SET updated_at = ? WHERE id = ?", (ts, existing["run_id"]))

        updated = _load_single_case(conn, case_id)
        stats = _format_run_stats(conn, existing["run_id"])
        return {"testCase": updated, "stats": stats}
    finally:
        conn.close()


@router.post("/cases/{case_id}/evidences", status_code=201)
async def upload_evidence(
    case_id: str,
    file: UploadFile = File(...),
    caption: str = Form(""),
    uploadedBy: str = Form(""),
    stepId: str = Form(""),
):
    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="請選擇要上載的證據檔案（不可為空檔案）。")
    if len(raw_bytes) > MAX_EVIDENCE_BYTES:
        raise HTTPException(
            status_code=400,
            detail=f"證據檔案超過上限（單檔最大 {MAX_EVIDENCE_BYTES // (1024 * 1024)} MB）。",
        )

    original_name = sanitize_filename(file.filename)
    ext = Path(original_name).suffix.lower()
    if ext not in ALLOWED_EVIDENCE_EXTS:
        raise HTTPException(
            status_code=400,
            detail=f"不支援此證據格式「{ext or '無副檔名'}」。支援格式：{', '.join(sorted(ALLOWED_EVIDENCE_EXTS))}",
        )

    conn = get_connection()
    try:
        tc = conn.execute("SELECT * FROM test_cases WHERE id = ?", (case_id,)).fetchone()
        if not tc:
            raise HTTPException(status_code=404, detail="找不到指定的測試個案，無法上載證據。")

        clean_step_id = stepId.strip() or None
        if clean_step_id:
            st = conn.execute(
                "SELECT id FROM test_steps WHERE id = ? AND case_id = ?", (clean_step_id, case_id)
            ).fetchone()
            if not st:
                raise HTTPException(status_code=400, detail="所選的關聯步驟不屬於此測試個案。")

        stored_path = save_evidence_bytes(tc["run_id"], case_id, raw_bytes, original_name)
        ev_id = str(uuid.uuid4())
        ts = now_iso()

        with conn:
            conn.execute(
                """
                INSERT INTO evidences (
                    id, case_id, step_id, original_name, stored_path, mime_type,
                    size_bytes, caption, uploaded_by, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ev_id,
                    case_id,
                    clean_step_id,
                    original_name,
                    stored_path,
                    file.content_type or "application/octet-stream",
                    len(raw_bytes),
                    caption.strip()[:300],
                    uploadedBy.strip()[:100],
                    ts,
                ),
            )
            conn.execute("UPDATE test_runs SET updated_at = ? WHERE id = ?", (ts, tc["run_id"]))

        updated_case = _load_single_case(conn, case_id)
        stats = _format_run_stats(conn, tc["run_id"])
        evidence_obj = next((e for e in updated_case["evidences"] if e["id"] == ev_id), None)
        return {"evidence": evidence_obj, "testCase": updated_case, "stats": stats}
    finally:
        conn.close()


@router.patch("/evidences/{evidence_id}")
def update_evidence(evidence_id: str, payload: EvidencePatchRequest):
    conn = get_connection()
    try:
        ev = conn.execute("SELECT * FROM evidences WHERE id = ?", (evidence_id,)).fetchone()
        if not ev:
            raise HTTPException(status_code=404, detail="找不到指定的證據檔案。")

        next_caption = payload.caption.strip()[:300] if payload.caption is not None else ev["caption"]
        next_step_id = ev["step_id"]
        if payload.stepId is not None:
            candidate = payload.stepId.strip() or None
            if candidate:
                st = conn.execute(
                    "SELECT id FROM test_steps WHERE id = ? AND case_id = ?", (candidate, ev["case_id"])
                ).fetchone()
                if not st:
                    raise HTTPException(status_code=400, detail="指定的步驟不存在於此個案中。")
            next_step_id = candidate

        with conn:
            conn.execute(
                "UPDATE evidences SET caption = ?, step_id = ? WHERE id = ?",
                (next_caption, next_step_id, evidence_id),
            )

        return {"testCase": _load_single_case(conn, ev["case_id"])}
    finally:
        conn.close()


@router.get("/evidences/{evidence_id}/file")
def get_evidence_file(evidence_id: str, download: str = Query("0")):
    conn = get_connection()
    try:
        ev = conn.execute("SELECT * FROM evidences WHERE id = ?", (evidence_id,)).fetchone()
        if not ev:
            raise HTTPException(status_code=404, detail="找不到指定的證據檔案。")
        full_path = resolve_stored_path(ev["stored_path"])
        if not full_path.exists():
            raise HTTPException(status_code=404, detail="證據實體檔案已遺失，無法檢視。")

        disposition = "attachment" if download == "1" else "inline"
        encoded_name = quote(ev["original_name"])
        return FileResponse(
            path=str(full_path),
            media_type=ev["mime_type"] or "application/octet-stream",
            headers={"Content-Disposition": f"{disposition}; filename*=UTF-8''{encoded_name}"},
        )
    finally:
        conn.close()


@router.delete("/evidences/{evidence_id}")
def delete_evidence(evidence_id: str):
    conn = get_connection()
    try:
        ev = conn.execute("SELECT * FROM evidences WHERE id = ?", (evidence_id,)).fetchone()
        if not ev:
            raise HTTPException(status_code=404, detail="找不到指定的證據檔案。")
        tc = conn.execute("SELECT run_id FROM test_cases WHERE id = ?", (ev["case_id"],)).fetchone()
        with conn:
            conn.execute("DELETE FROM evidences WHERE id = ?", (evidence_id,))
        delete_stored_file(ev["stored_path"])
        updated_case = _load_single_case(conn, ev["case_id"])
        stats = _format_run_stats(conn, tc["run_id"]) if tc else None
        return {"deleted": True, "testCase": updated_case, "stats": stats}
    finally:
        conn.close()


@router.get("/runs/{run_id}/export")
def export_run(run_id: str):
    conn = get_connection()
    try:
        run_row = conn.execute("SELECT * FROM test_runs WHERE id = ?", (run_id,)).fetchone()
        if not run_row:
            raise HTTPException(status_code=404, detail="找不到指定的測試批次，無法匯出。")
        run = dict(run_row)
        template_full = resolve_stored_path(run["template_path"])
        if not template_full.exists():
            raise HTTPException(status_code=500, detail="原始 Excel 母版檔案遺失，無法執行無損匯出。")

        cases = _load_full_cases_for_run(conn, run_id)
        try:
            excel_bytes, is_xlsm = export_lossless_workbook(template_full, run, cases)
        except ValueError as exc:
            raise HTTPException(status_code=500, detail=f"無損匯出 Excel 失敗：{exc}") from exc

        base_name = Path(run["original_filename"]).stem
        date_stamp = datetime.now(timezone.utc).strftime("%Y%m%d")
        ext = ".xlsm" if is_xlsm else ".xlsx"
        export_name = f"{base_name}_UAT_{date_stamp}{ext}"
        encoded = quote(export_name)
        media_type = (
            "application/vnd.ms-excel.sheet.macroEnabled.12"
            if is_xlsm
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        return Response(
            content=excel_bytes,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="UAT_Export_{date_stamp}{ext}"; filename*=UTF-8\'\'{encoded}'
            },
        )
    finally:
        conn.close()


@router.get("/system/python")
def system_python_status():
    return get_runtime_status()


@router.get("/system/python/discover")
def system_python_discover():
    return {"candidates": discover_portable_pythons()}


@router.post("/system/python/browse")
def system_python_browse():
    try:
        selected = browse_python_file_native()
        return {"selectedPath": selected}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/system/python/verify")
def system_python_verify(payload: PythonPathRequest):
    try:
        info = inspect_python_executable(payload.pythonPath)
        return {"verification": info}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/system/python/save")
def system_python_save(payload: PythonSaveRequest):
    try:
        verification = None
        if payload.pythonPath.strip():
            verification = inspect_python_executable(payload.pythonPath)
        saved = save_python_config(payload.pythonPath, payload.dataDir)
        return {
            "config": saved,
            "verification": verification,
            "status": get_runtime_status(),
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@router.post("/system/python/install-deps")
def system_python_install_deps(payload: PythonPathRequest):
    try:
        result = install_requirements_into_python(payload.pythonPath)
        return result
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
