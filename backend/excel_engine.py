from __future__ import annotations

import io
import json
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

VALID_STATUSES = ["Pending", "Pass", "Fail", "Blocked", "N/A"]

MAPPING_FIELDS = [
    {"key": "caseId", "label": "個案編號 (Case ID)", "required": False},
    {"key": "module", "label": "模組／分類 (Module)", "required": False},
    {"key": "title", "label": "個案標題 (Title)", "required": False},
    {"key": "precondition", "label": "前置條件 (Precondition)", "required": False},
    {"key": "stepNo", "label": "步驟編號 (Step #)", "required": False},
    {"key": "stepAction", "label": "測試步驟 (Test Step)", "required": False},
    {"key": "expectedResult", "label": "預期結果 (Expected Result)", "required": False},
    {"key": "stepActualResult", "label": "實際結果 (Actual Result)", "required": False},
    {"key": "stepStatus", "label": "步驟狀態 (Step Status)", "required": False},
    {"key": "status", "label": "個案狀態 (Case Status)", "required": False},
    {"key": "tester", "label": "測試人員 (Tester)", "required": False},
    {"key": "executedAt", "label": "執行時間 (Executed At)", "required": False},
    {"key": "evidence", "label": "測試證據 (Evidence)", "required": False},
    {"key": "notes", "label": "備註 (Notes / Remarks)", "required": False},
]

HEADER_KEYWORDS: dict[str, list[str]] = {
    "caseId": ["case id", "tc id", "test case id", "tc_no", "tc no", "id", "個案編號", "案例編號", "測試編號", "編號"],
    "module": ["module", "feature", "category", "function", "area", "模組", "功能模組", "分類", "功能"],
    "title": ["test case title", "case title", "test case name", "scenario", "title", "summary", "個案標題", "測試標題", "測試項目", "測試名稱", "場景"],
    "precondition": ["precondition", "pre-condition", "prerequisite", "setup", "前置條件", "前提條件", "事前準備"],
    "stepNo": ["step #", "step no", "step id", "step num", "步驟編號", "步驟序號", "步序"],
    "stepAction": ["test step", "step action", "steps", "action", "procedure", "description", "測試步驟", "操作步驟", "執行步驟", "步驟說明", "步驟"],
    "expectedResult": ["expected result", "expected outcome", "expected", "預期結果", "期望結果", "預期行為"],
    "stepActualResult": ["step actual", "actual result", "actual outcome", "actual", "實際結果", "執行結果說明"],
    "stepStatus": ["step status", "step result", "步驟狀態", "步驟結果"],
    "status": ["case status", "overall status", "test status", "execution status", "status", "result", "pass/fail", "狀態", "測試狀態", "執行狀態", "個案狀態", "結果"],
    "tester": ["tester", "executed by", "tested by", "owner", "assignee", "測試人員", "測試者", "執行人", "負責人"],
    "executedAt": ["executed at", "execution date", "test date", "date", "執行日期", "執行時間", "測試日期"],
    "evidence": ["evidence", "screenshot", "attachment", "proof", "測試證據", "證據", "截圖", "附件"],
    "notes": ["notes", "remarks", "remark", "comment", "comments", "execution notes", "測試備註", "執行備註", "備註說明"],
}


def extract_cell_text(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        return str(int(val)) if val.is_integer() else str(val)
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    text = str(val).strip()
    # Do not treat raw formula strings as literal data values
    if text.startswith("="):
        return ""
    return text


def normalize_status(raw: str | None) -> str:
    s = (raw or "").strip().lower()
    if not s:
        return "Pending"
    if s in {"pass", "passed", "ok", "success", "通過", "成功"}:
        return "Pass"
    if s in {"fail", "failed", "ng", "error", "失敗", "不通過"}:
        return "Fail"
    if s in {"blocked", "block", "阻塞", "受阻", "暫停"}:
        return "Blocked"
    if s in {"n/a", "na", "not applicable", "skipped", "skip", "不適用", "略過"}:
        return "N/A"
    if s in {"pending", "not run", "untested", "todo", "待測", "未執行", "待執行"}:
        return "Pending"
    return "Pending"


def normalize_step_status(raw: str | None) -> str:
    s = (raw or "").strip()
    if not s:
        return ""
    norm = normalize_status(s)
    return "" if norm == "Pending" else norm


def build_merge_lookup(ws) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    """Map (row, col) -> (min_row, min_col, max_row, max_col) for every merged cell."""
    lookup: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for rng in ws.merged_cells.ranges:
        bounds = (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                lookup[(r, c)] = bounds
    return lookup


def _score_header_match(header_text: str, keywords: list[str]) -> int:
    normalized = header_text.strip().lower()
    if not normalized:
        return 0
    best = 0
    for kw in keywords:
        if normalized == kw:
            return 100
        if kw in normalized:
            best = max(best, 60 + min(len(kw) * 2, 30))
    return best


def extract_headers_for_row(ws, header_row_number: int, merge_lookup: dict) -> list[dict[str, Any]]:
    headers = []
    max_col = max(ws.max_column or 0, 1)
    for c in range(1, max_col + 1):
        bounds = merge_lookup.get((header_row_number, c))
        if bounds and bounds[0] == header_row_number and (header_row_number, c) != (bounds[0], bounds[1]):
            # Horizontal merged slave in header row
            continue
        text = extract_cell_text(ws.cell(header_row_number, c).value)
        if text:
            headers.append(
                {
                    "colIndex": c,
                    "colLetter": get_column_letter(c),
                    "label": text,
                }
            )
    return headers


def suggest_column_mapping(headers: list[dict[str, Any]]) -> dict[str, int | None]:
    mapping: dict[str, int | None] = {}
    used_cols: set[int] = set()

    field_order = [
        "caseId",
        "stepNo",
        "stepAction",
        "expectedResult",
        "stepActualResult",
        "stepStatus",
        "status",
        "title",
        "module",
        "precondition",
        "tester",
        "executedAt",
        "evidence",
        "notes",
    ]

    for field in field_order:
        keywords = HEADER_KEYWORDS.get(field, [])
        best_col = None
        best_score = 0
        for h in headers:
            if h["colIndex"] in used_cols:
                continue
            score = _score_header_match(h["label"], keywords)
            if score > best_score:
                best_score = score
                best_col = h["colIndex"]
        if best_col is not None and best_score >= 60:
            mapping[field] = best_col
            used_cols.add(best_col)
        else:
            mapping[field] = None

    return mapping


def detect_best_header_row(ws, merge_lookup: dict) -> int:
    max_scan = min(ws.max_row or 0, 25)
    best_row = 1
    best_score = -1

    for r in range(1, max_scan + 1):
        headers = extract_headers_for_row(ws, r, merge_lookup)
        if len(headers) < 2:
            continue
        matched_fields = set()
        for h in headers:
            for field, keywords in HEADER_KEYWORDS.items():
                if _score_header_match(h["label"], keywords) >= 60:
                    matched_fields.add(field)
        score = len(matched_fields) * 100 + min(len(headers), 20)
        if score > best_score:
            best_score = score
            best_row = r
    return best_row


def parse_cases_from_worksheet(
    ws,
    header_row_number: int,
    column_mapping: dict[str, int | None],
) -> tuple[list[dict[str, Any]], list[str]]:
    warnings: list[str] = []
    merge_lookup = build_merge_lookup(ws)

    def col(key: str) -> int | None:
        v = (column_mapping or {}).get(key)
        return int(v) if isinstance(v, (int, float)) and int(v) >= 1 else None

    case_id_col = col("caseId")
    title_col = col("title")
    step_action_col = col("stepAction")
    expected_col = col("expectedResult")
    step_no_col = col("stepNo")
    module_col = col("module")
    precondition_col = col("precondition")
    step_actual_col = col("stepActualResult")
    step_status_col = col("stepStatus")
    status_col = col("status")
    tester_col = col("tester")
    executed_at_col = col("executedAt")
    evidence_col = col("evidence")
    notes_col = col("notes")

    if not case_id_col and not title_col and not step_action_col:
        raise ValueError("請至少對應「個案編號 (Case ID)」、「個案標題 (Title)」或「測試步驟 (Test Step)」其中一個欄位。")

    def cell_merge_info(r: int, c: int | None) -> tuple[bool, tuple[int, int] | None]:
        if not c:
            return False, None
        bounds = merge_lookup.get((r, c))
        if not bounds:
            return False, None
        master = (bounds[0], bounds[1])
        is_slave = (r, c) != master
        return is_slave, master

    def read_text(r: int, c: int | None, skip_if_slave: bool = False) -> str:
        if not c:
            return ""
        is_slave, _ = cell_merge_info(r, c)
        if skip_if_slave and is_slave:
            return ""
        return extract_cell_text(ws.cell(r, c).value)

    cases: list[dict[str, Any]] = []
    current_case: dict[str, Any] | None = None
    current_id_master: tuple[int, int] | None = None
    current_title_master: tuple[int, int] | None = None
    empty_rows_skipped = 0

    for r in range(header_row_number + 1, (ws.max_row or 0) + 1):
        id_is_slave, id_master = cell_merge_info(r, case_id_col)
        raw_id = "" if (not case_id_col or id_is_slave) else extract_cell_text(ws.cell(r, case_id_col).value)

        title_is_slave, title_master = cell_merge_info(r, title_col)
        raw_title = "" if (not title_col or title_is_slave) else extract_cell_text(ws.cell(r, title_col).value)

        step_no = read_text(r, step_no_col)
        step_action = read_text(r, step_action_col)
        expected_result = read_text(r, expected_col)
        step_actual = read_text(r, step_actual_col, skip_if_slave=True)
        step_status = normalize_step_status(read_text(r, step_status_col, skip_if_slave=True)) if step_status_col else ""
        mod = read_text(r, module_col, skip_if_slave=True)
        precond = read_text(r, precondition_col, skip_if_slave=True)
        status_raw = read_text(r, status_col, skip_if_slave=True)
        tester = read_text(r, tester_col, skip_if_slave=True)
        executed_at = read_text(r, executed_at_col, skip_if_slave=True)
        evidence_text = read_text(r, evidence_col, skip_if_slave=True)
        notes = read_text(r, notes_col, skip_if_slave=True)

        has_step_data = bool(step_no or step_action or expected_result or step_actual)
        has_case_data = bool(raw_id or raw_title or mod or precond or status_raw or notes)

        if not has_step_data and not has_case_data and not id_is_slave and not title_is_slave:
            empty_rows_skipped += 1
            continue

        continues_by_id_merge = bool(id_is_slave and current_id_master and id_master == current_id_master)
        continues_by_title_merge = bool(
            not case_id_col and title_is_slave and current_title_master and title_master == current_title_master
        )
        continues_by_same_id = bool(
            case_id_col and not id_is_slave and raw_id and current_case and current_case["caseKey"] == raw_id
        )
        continues_by_blank_id = bool(
            case_id_col and not id_is_slave and not raw_id and not raw_title and current_case and has_step_data
        )
        continues_by_blank_title = bool(
            not case_id_col and title_col and not title_is_slave and not raw_title and current_case and has_step_data
        )

        is_continuation = current_case is not None and (
            continues_by_id_merge
            or continues_by_title_merge
            or continues_by_same_id
            or continues_by_blank_id
            or continues_by_blank_title
        )

        if is_continuation and current_case is not None:
            current_case["sourceEndRow"] = r
            current_case["steps"].append(
                {
                    "stepNo": step_no or str(len(current_case["steps"]) + 1),
                    "action": step_action,
                    "expectedResult": expected_result,
                    "actualResult": step_actual,
                    "stepStatus": step_status,
                    "sourceRowIndex": r,
                }
            )
        else:
            current_id_master = id_master if id_master else ((r, case_id_col) if case_id_col else None)
            current_title_master = title_master if title_master else ((r, title_col) if title_col else None)

            generated_key = raw_id or f"CASE-{len(cases) + 1:03d}"
            derived_title = raw_title or (step_action[:80] if step_action else f"未命名個案 (第 {r} 列)")

            current_case = {
                "caseKey": generated_key,
                "module": mod,
                "title": derived_title,
                "precondition": precond,
                "status": normalize_status(status_raw),
                "actualResult": step_actual,
                "tester": tester,
                "executedAt": executed_at,
                "notes": notes,
                "initialEvidenceText": evidence_text,
                "sourceStartRow": r,
                "sourceEndRow": r,
                "steps": [
                    {
                        "stepNo": step_no or "1",
                        "action": step_action,
                        "expectedResult": expected_result,
                        "actualResult": step_actual,
                        "stepStatus": step_status,
                        "sourceRowIndex": r,
                    }
                ],
            }
            cases.append(current_case)

    if empty_rows_skipped > 0:
        warnings.append(f"匯入時自動略過 {empty_rows_skipped} 列空白列。")

    return cases, warnings


def _load_workbook_safe(file_path: str | Path, keep_vba: bool = False):
    try:
        return openpyxl.load_workbook(str(file_path), data_only=False, keep_vba=keep_vba)
    except Exception as exc:
        raise ValueError(
            f"無法解析 Excel 檔案，請確認為有效的 .xlsx / .xlsm 格式（不支援加密或損毀檔案）。詳細原因：{exc}"
        ) from exc


def inspect_workbook(
    file_path: str | Path,
    sheet_name: str | None = None,
    header_row: int | None = None,
    column_mapping: dict[str, int | None] | None = None,
) -> dict[str, Any]:
    wb = _load_workbook_safe(file_path, keep_vba=False)
    try:
        if not wb.sheetnames:
            raise ValueError("此 Excel 檔案不含任何工作表。")

        sheets = []
        for name in wb.sheetnames:
            ws = wb[name]
            ml = build_merge_lookup(ws)
            detected_hr = detect_best_header_row(ws, ml)
            hdrs = extract_headers_for_row(ws, detected_hr, ml)
            suggested = suggest_column_mapping(hdrs)
            mapped_count = sum(1 for v in suggested.values() if v is not None)
            sheets.append(
                {
                    "name": name,
                    "rowCount": ws.max_row or 0,
                    "colCount": ws.max_column or 0,
                    "mergeCount": len(ws.merged_cells.ranges),
                    "detectedHeaderRow": detected_hr,
                    "mappedCount": mapped_count,
                }
            )

        selected_sheet = sheet_name if (sheet_name and sheet_name in wb.sheetnames) else None
        if not selected_sheet:
            ordered = sorted(sheets, key=lambda s: (s["mappedCount"], s["rowCount"]), reverse=True)
            selected_sheet = ordered[0]["name"]

        ws = wb[selected_sheet]
        selected_meta = next(s for s in sheets if s["name"] == selected_sheet)
        merge_lookup = build_merge_lookup(ws)

        effective_hr = (
            header_row
            if isinstance(header_row, int) and 1 <= header_row <= max(ws.max_row or 1, 1)
            else selected_meta["detectedHeaderRow"]
        )

        headers = extract_headers_for_row(ws, effective_hr, merge_lookup)
        effective_mapping = column_mapping if column_mapping is not None else suggest_column_mapping(headers)

        parsed_summary: dict[str, Any] = {
            "totalCases": 0,
            "totalSteps": 0,
            "multiRowCases": 0,
            "sampleCases": [],
            "warnings": [],
            "parseError": None,
        }
        try:
            cases, warnings = parse_cases_from_worksheet(ws, effective_hr, effective_mapping)
            parsed_summary = {
                "totalCases": len(cases),
                "totalSteps": sum(len(c["steps"]) for c in cases),
                "multiRowCases": sum(1 for c in cases if len(c["steps"]) > 1),
                "sampleCases": [
                    {
                        "caseKey": c["caseKey"],
                        "module": c["module"],
                        "title": c["title"],
                        "status": c["status"],
                        "stepCount": len(c["steps"]),
                        "rowRange": (
                            f"第 {c['sourceStartRow']} 列"
                            if c["sourceStartRow"] == c["sourceEndRow"]
                            else f"第 {c['sourceStartRow']}–{c['sourceEndRow']} 列"
                        ),
                    }
                    for c in cases[:5]
                ],
                "warnings": warnings,
                "parseError": None,
            }
        except Exception as exc:
            parsed_summary["parseError"] = str(exc)

        return {
            "sheets": sheets,
            "selectedSheetName": selected_sheet,
            "headerRow": effective_hr,
            "headers": headers,
            "columnMapping": effective_mapping,
            "parsedSummary": parsed_summary,
        }
    finally:
        wb.close()


def parse_workbook_for_import(
    file_path: str | Path,
    sheet_name: str,
    header_row: int,
    column_mapping: dict[str, int | None],
) -> tuple[list[dict[str, Any]], list[str]]:
    wb = _load_workbook_safe(file_path, keep_vba=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"找不到指定工作表「{sheet_name}」。")
        ws = wb[sheet_name]
        return parse_cases_from_worksheet(ws, header_row, column_mapping)
    finally:
        wb.close()


def write_cell_safe(ws, merge_lookup: dict, row_idx: int, col_idx: int | None, value: Any) -> None:
    if not col_idx or row_idx < 1:
        return
    bounds = merge_lookup.get((row_idx, col_idx))
    if bounds:
        ws.cell(bounds[0], bounds[1]).value = value
    else:
        ws.cell(row_idx, col_idx).value = value


def is_column_merged_across_case(merge_lookup: dict, start_row: int, end_row: int, col_idx: int) -> bool:
    if not col_idx or end_row <= start_row:
        return False
    b_start = merge_lookup.get((start_row, col_idx))
    b_end = merge_lookup.get((end_row, col_idx))
    return bool(b_start and b_end and (b_start[0], b_start[1]) == (b_end[0], b_end[1]))


def _format_evidence_list(tc: dict[str, Any]) -> str:
    uploaded = []
    for ev in tc.get("evidences") or []:
        step_prefix = f"[Step {ev['step_no']}] " if ev.get("step_no") else ""
        caption_part = f" ({ev['caption']})" if ev.get("caption") else ""
        uploaded.append(f"{step_prefix}{ev['original_name']}{caption_part}")

    initial = (tc.get("initial_evidence_text") or "").strip()
    if not uploaded:
        return initial

    joined = "; ".join(uploaded)
    if initial and initial not in joined:
        return f"{initial}; {joined}"
    return joined


def export_lossless_workbook(
    template_full_path: Path,
    run: dict[str, Any],
    cases: list[dict[str, Any]],
) -> tuple[bytes, bool]:
    is_xlsm = template_full_path.suffix.lower() == ".xlsm"
    wb = _load_workbook_safe(template_full_path, keep_vba=is_xlsm)
    try:
        # Ensure Excel automatically recalculates all formulas (e.g. Summary COUNTIF) on open
        wb.calculation.fullCalcOnLoad = True

        sheet_name = run["sheet_name"]
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"原始母版中找不到工作表「{sheet_name}」。")

        ws = wb[sheet_name]
        merge_lookup = build_merge_lookup(ws)
        col_map = json.loads(run.get("column_mapping_json") or "{}")

        def col(key: str) -> int | None:
            v = col_map.get(key)
            return int(v) if isinstance(v, (int, float)) and int(v) >= 1 else None

        status_col = col("status")
        tester_col = col("tester")
        exec_at_col = col("executedAt")
        notes_col = col("notes")
        evidence_col = col("evidence")
        actual_col = col("stepActualResult")
        step_status_col = col("stepStatus")

        for tc in cases:
            start_row = int(tc["source_start_row"])
            end_row = int(tc["source_end_row"])

            if status_col:
                write_cell_safe(ws, merge_lookup, start_row, status_col, tc.get("status", "Pending"))
            if tester_col:
                write_cell_safe(ws, merge_lookup, start_row, tester_col, tc.get("tester", ""))
            if exec_at_col and tc.get("executed_at"):
                write_cell_safe(ws, merge_lookup, start_row, exec_at_col, tc["executed_at"])
            if notes_col:
                write_cell_safe(ws, merge_lookup, start_row, notes_col, tc.get("notes", ""))
            if evidence_col:
                write_cell_safe(ws, merge_lookup, start_row, evidence_col, _format_evidence_list(tc))

            steps = tc.get("steps") or []
            if actual_col:
                if is_column_merged_across_case(merge_lookup, start_row, end_row, actual_col):
                    lines = [
                        f"[Step {s['step_no']}] {s['actual_result'].strip()}"
                        for s in steps
                        if (s.get("actual_result") or "").strip()
                    ]
                    val = "\n".join(lines) if lines else (tc.get("actual_result") or "")
                    write_cell_safe(ws, merge_lookup, start_row, actual_col, val)
                else:
                    for s in steps:
                        val = s.get("actual_result") or (tc.get("actual_result") or "" if len(steps) == 1 else "")
                        write_cell_safe(ws, merge_lookup, int(s["source_row_index"]), actual_col, val)

            if step_status_col:
                if is_column_merged_across_case(merge_lookup, start_row, end_row, step_status_col):
                    write_cell_safe(ws, merge_lookup, start_row, step_status_col, tc.get("status", "Pending"))
                else:
                    for s in steps:
                        write_cell_safe(ws, merge_lookup, int(s["source_row_index"]), step_status_col, s.get("step_status", ""))

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue(), is_xlsm
    finally:
        wb.close()


def generate_sample_uat_workbook_bytes() -> bytes:
    wb = openpyxl.Workbook()
    wb.calculation.fullCalcOnLoad = True

    # Sheet 1: Summary Dashboard with live Excel formulas
    summary = wb.active
    summary.title = "Summary"
    summary.merge_cells("A1:D1")
    summary["A1"] = "企業網銀 v2.4 — UAT 執行總覽（公式自動統計）"
    summary["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    summary["A1"].fill = PatternFill("solid", fgColor="1E3A8A")
    summary["A1"].alignment = Alignment(vertical="center", horizontal="center")
    summary.row_dimensions[1].height = 28

    summary.append([])
    summary.append(["指標 (Metric)", "數量 / 比率", "說明"])
    for c in range(1, 4):
        summary.cell(3, c).font = Font(bold=True)
        summary.cell(3, c).fill = PatternFill("solid", fgColor="E2E8F0")

    summary.append(["總個案數 (Total Cases)", "=COUNTA('Test Cases'!A5:A14)", "以主列 Case ID 計算"])
    summary.append(["通過 (Pass)", "=COUNTIF('Test Cases'!J5:J14,\"Pass\")", "狀態為 Pass 之個案"])
    summary.append(["失敗 (Fail)", "=COUNTIF('Test Cases'!J5:J14,\"Fail\")", "狀態為 Fail 之個案"])
    summary.append(["阻塞 (Blocked)", "=COUNTIF('Test Cases'!J5:J14,\"Blocked\")", "環境或相依問題阻斷"])
    summary.append(["待測 (Pending)", "=COUNTIF('Test Cases'!J5:J14,\"Pending\")", "尚未完成執行"])
    summary.append(["通過率 (Pass Rate)", "=IF((B5+B6)=0,0,B5/(B5+B6))", "Pass / (Pass + Fail)"])
    summary["B9"].number_format = "0.0%"

    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 16
    summary.column_dimensions["C"].width = 32

    # Sheet 2: Complex Multi-Row & Merged-Cell Test Cases
    ws = wb.create_sheet("Test Cases")
    ws.freeze_panes = "A5"

    ws.merge_cells("A1:O1")
    ws["A1"] = "UAT 測試腳本 — 轉帳與登入核心流程（支援多列步驟＋合併儲存格無損往返）"
    ws["A1"].font = Font(size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="0F172A")
    ws["A1"].alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[1].height = 26

    ws["A2"] = "測試環境：UAT-HK-01 ｜ 版本：v2.4.0-rc2 ｜ 提示：匯出後將保留本頁所有樣式、合併格、下拉選單與最右側業務自訂欄"
    ws["A2"].font = Font(italic=True, color="475569")

    headers = [
        "Case ID",
        "Module",
        "Test Case Title",
        "Precondition",
        "Step #",
        "Test Step",
        "Expected Result",
        "Actual Result",
        "Step Status",
        "Status",
        "Tester",
        "Executed At",
        "Evidence",
        "Notes",
        "業務分類標籤（未映射保留）",
    ]
    widths = [12, 16, 26, 24, 9, 34, 34, 30, 12, 13, 15, 20, 32, 24, 26]
    thin = Side(style="thin", color="CBD5E1")
    header_border = Border(top=thin, bottom=thin, left=thin, right=thin)

    ws.row_dimensions[4].height = 24
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(4, idx, h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1D4ED8")
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        cell.border = header_border
        ws.column_dimensions[get_column_letter(idx)].width = w

    rows_data = [
        # Case 1: TC-001 (Rows 5-7, vertically merged case columns)
        [
            "TC-001", "登入驗證", "雙重認證 (2FA) 登入流程", "測試帳號已啟用流動保安編碼",
            1, "輸入正確用戶名稱與密碼並點擊登入", "系統彈出 6 位數一次性密碼 (OTP) 驗證視窗", "", "", "Pending", "", "", "", "", "P0 必測路徑 — 請勿刪除",
        ],
        [
            None, None, None, None,
            2, "輸入有效的 6 位數 OTP 驗證碼", "驗證成功並建立登入 Session", "", "", None, None, None, None, None, None,
        ],
        [
            None, None, None, None,
            3, "確認跳轉至帳戶總覽頁", "正確顯示港幣結餘與最近 5 筆交易紀錄", "", "", None, None, None, None, None, None,
        ],
        # Case 2: TC-002 (Rows 8-10, unmerged continuation rows)
        [
            "TC-002", "轉數快 FPS", "港幣即時轉帳與限額檢查", "可用結餘 >= HKD 2,000，已設定收款人",
            1, "進入「轉數快 FPS」轉帳頁面", "顯示可用結餘與每日剩餘轉帳限額", "", "", "Pending", "", "", "", "", "需與財務部對帳",
        ],
        [
            "", "", "", "",
            2, "輸入收款人 FPS ID 及金額 HKD 500", "顯示遮罩後的收款人名稱預覽", "", "", "", "", "", "", "", "",
        ],
        [
            "", "", "", "",
            3, "通過生物認證確認轉帳", "產生參考編號並即時扣除帳戶結餘", "", "", "", "", "", "", "", "",
        ],
        # Case 3: TC-003 (Rows 11-12, vertically merged)
        [
            "TC-003", "轉數快 FPS", "超過每日轉帳上限攔截", "當日剩餘限額為 HKD 1,000",
            1, "輸入金額 HKD 5,000 並按下一步", "系統阻止送出並顯示清楚的「超過每日限額」提示", "", "", "Pending", "", "", "", "", "法遵檢核點 #C-08",
        ],
        [
            None, None, None, None,
            2, "點擊「調整限額」快捷連結", "正確導向交易限額設定頁且不丟失登入狀態", "", "", None, None, None, None, None, None,
        ],
        # Case 4: TC-004 (Row 13, single-row)
        [
            "TC-004", "電子結單", "下載上月 PDF 月結單", "帳號至少有 1 份歷史月結單",
            1, "選擇上月份月結單並點擊「下載 PDF」", "成功下載可正常開啟之加密 PDF 結單", "", "", "Pending", "", "", "", "", "法規要求留存截圖",
        ],
        # Case 5: TC-005 (Row 14, single-row)
        [
            "TC-005", "登入驗證", "連續輸入錯誤密碼 5 次鎖定帳號", "帳號狀態為正常啟用",
            1, "連續 5 次輸入錯誤密碼嘗試登入", "帳號被暫時鎖定 15 分鐘並寄發安全警示電郵", "", "", "Pending", "", "", "", "", "資安滲透覆核項",
        ],
    ]

    for offset, values in enumerate(rows_data):
        r = 5 + offset
        for c_idx, val in enumerate(values, start=1):
            cell = ws.cell(r, c_idx, val)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = header_border

    for col_letter in ["A", "B", "C", "D", "J", "K", "L", "M", "N", "O"]:
        ws.merge_cells(f"{col_letter}5:{col_letter}7")
        ws.merge_cells(f"{col_letter}11:{col_letter}12")

    dv = DataValidation(type="list", formula1='"Pending,Pass,Fail,Blocked,N/A"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("J5:J14")

    out = io.BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()
