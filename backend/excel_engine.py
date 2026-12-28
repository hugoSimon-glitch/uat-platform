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

from .ooxml_patcher import patch_workbook_bytes

VALID_STATUSES = ["Pending", "Pass", "Fail", "Blocked", "N/A"]

MAPPING_FIELDS = [
    {"key": "caseId", "label": "個案編號 (Case ID / Test Case No.)", "required": False},
    {"key": "module", "label": "系統／模組 (System / Module)", "required": False},
    {"key": "title", "label": "個案標題 (Title)", "required": False},
    {"key": "precondition", "label": "前置條件 (Precondition)", "required": False},
    {"key": "stepNo", "label": "步驟編號 (Step #)", "required": False},
    {"key": "stepAction", "label": "測試步驟 (Test Step)", "required": False},
    {"key": "expectedResult", "label": "預期結果 (Expected Result)", "required": False},
    {"key": "stepActualResult", "label": "實際結果 (Actual Result)", "required": False},
    {"key": "stepStatus", "label": "步驟狀態 (Step Status)", "required": False},
    {"key": "status", "label": "個案狀態 (Status)", "required": False},
    {"key": "tester", "label": "測試人員 (Tested by / Tester)", "required": False},
    {"key": "executedAt", "label": "執行時間 (Executed At)", "required": False},
    {"key": "bugRef", "label": "缺陷單號 (BUG JIRA No.)", "required": False},
    {"key": "evidence", "label": "測試證據 (Evidence)", "required": False},
    {"key": "notes", "label": "備註 (Remarks / Notes)", "required": False},
]

HEADER_KEYWORDS: dict[str, list[str]] = {
    "caseId": [
        "test case no.",
        "test case no",
        "test case id",
        "case id",
        "case no.",
        "case no",
        "tc id",
        "tc_no",
        "tc no",
        "id",
        "個案編號",
        "案例編號",
        "測試編號",
        "編號",
    ],
    "module": ["system", "module", "feature", "category", "function", "area", "系統", "模組", "功能模組", "分類", "功能"],
    "title": [
        "test case title",
        "case title",
        "test case name",
        "scenario",
        "title",
        "summary",
        "個案標題",
        "測試標題",
        "測試項目",
        "測試名稱",
        "場景",
    ],
    "precondition": ["precondition", "pre-condition", "prerequisite", "setup", "前置條件", "前提條件", "事前準備"],
    "stepNo": ["step #", "step no", "step id", "step num", "步驟編號", "步驟序號", "步序"],
    "stepAction": [
        "test step",
        "step action",
        "steps",
        "action",
        "procedure",
        "description",
        "測試步驟",
        "操作步驟",
        "執行步驟",
        "步驟說明",
        "步驟",
    ],
    "expectedResult": ["expected result", "expected outcome", "expected", "預期結果", "期望結果", "預期行為"],
    "stepActualResult": ["step actual", "actual result", "actual outcome", "actual", "實際結果", "執行結果說明"],
    "stepStatus": ["step status", "step result", "步驟狀態", "步驟結果"],
    "status": [
        "case status",
        "overall status",
        "test status",
        "execution status",
        "status",
        "result",
        "pass/fail",
        "狀態",
        "測試狀態",
        "執行狀態",
        "個案狀態",
        "結果",
    ],
    "tester": ["tested by", "tester", "executed by", "owner", "assignee", "測試人員", "測試者", "執行人", "負責人"],
    "executedAt": ["executed at", "execution date", "test date", "執行日期", "執行時間", "測試日期"],
    "bugRef": [
        "bug jira no.",
        "bug jira no",
        "jira no.",
        "jira no",
        "bug jira",
        "jira",
        "bug id",
        "defect id",
        "defect no",
        "bug no",
        "缺陷單號",
        "缺陷編號",
    ],
    "evidence": ["evidence", "screenshot", "attachment", "proof", "測試證據", "證據", "截圖", "附件"],
    "notes": ["notes", "remarks", "remark", "comment", "comments", "execution notes", "測試備註", "執行備註", "備註說明"],
}

# Business identifier header hints used to power cross-sheet reconciliation lookup
_LOOKUP_FIELD_HINTS = (
    "policy",
    "proposal",
    "voucher",
    "vch",
    "pol_no",
    "batch",
    "order",
    "ref",
    "account",
    "保單",
    "憑證",
)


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
    if text.startswith("="):
        return ""
    return text


def normalize_status(raw: str | None) -> str:
    s = (raw or "").strip().lower()
    if not s:
        return "Pending"
    if s in {"pass", "passed", "ok", "success", "as expected", "通過", "成功"}:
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
    lookup: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for rng in ws.merged_cells.ranges:
        bounds = (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                lookup[(r, c)] = bounds
    return lookup


def _score_header_match(header_text: str, keywords: list[str]) -> int:
    normalized = " ".join(header_text.strip().lower().split())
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
    max_col = min(max(ws.max_column or 0, 1), 80)
    for c in range(1, max_col + 1):
        bounds = merge_lookup.get((header_row_number, c))
        if bounds and bounds[0] == header_row_number and (header_row_number, c) != (bounds[0], bounds[1]):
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
        "bugRef",
        "stepNo",
        "stepAction",
        "expectedResult",
        "stepActualResult",
        "stepStatus",
        "status",
        "tester",
        "title",
        "module",
        "precondition",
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
        score = len(matched_fields) * 100 + min(len(headers), 25)
        if score > best_score:
            best_score = score
            best_row = r
    return best_row


def _detect_initial_section(ws, header_row_number: int) -> str:
    """Look directly above the header row (e.g. Row 1 orange banner) for an initial section label."""
    if header_row_number <= 1:
        return ""
    for r in range(header_row_number - 1, max(0, header_row_number - 3), -1):
        non_empty = []
        for c in range(1, min((ws.max_column or 1) + 1, 12)):
            t = extract_cell_text(ws.cell(r, c).value)
            if t:
                non_empty.append(t)
        if len(non_empty) == 1 and len(non_empty[0]) <= 120:
            return non_empty[0]
    return ""


def parse_cases_from_worksheet(
    ws,
    header_row_number: int,
    column_mapping: dict[str, int | None],
) -> tuple[list[dict[str, Any]], list[str]]:
    warnings: list[str] = []
    merge_lookup = build_merge_lookup(ws)
    headers = extract_headers_for_row(ws, header_row_number, merge_lookup)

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
    bug_ref_col = col("bugRef")
    evidence_col = col("evidence")
    notes_col = col("notes")

    if not case_id_col and not title_col and not step_action_col:
        raise ValueError("請至少對應「個案編號 (Case ID / Test Case No.)」、「個案標題 (Title)」或「測試步驟 (Test Step)」其中一個欄位。")

    mapped_cols = {
        c
        for c in (
            case_id_col,
            title_col,
            step_action_col,
            expected_col,
            step_no_col,
            module_col,
            precondition_col,
            step_actual_col,
            step_status_col,
            status_col,
            tester_col,
            executed_at_col,
            bug_ref_col,
            evidence_col,
            notes_col,
        )
        if c is not None
    }
    unmapped_headers = [h for h in headers if h["colIndex"] not in mapped_cols]

    def cell_merge_info(r: int, c: int | None) -> tuple[bool, bool, tuple[int, int] | None]:
        """Return (is_any_slave, is_vertical_slave, master_coord)."""
        if not c:
            return False, False, None
        bounds = merge_lookup.get((r, c))
        if not bounds:
            return False, False, None
        master = (bounds[0], bounds[1])
        is_any_slave = (r, c) != master
        is_vertical_slave = bounds[0] < r
        return is_any_slave, is_vertical_slave, master

    def read_text(r: int, c: int | None, skip_if_slave: bool = False) -> str:
        if not c:
            return ""
        is_slave, _, _ = cell_merge_info(r, c)
        if skip_if_slave and is_slave:
            return ""
        return extract_cell_text(ws.cell(r, c).value)

    def read_extra_fields(r: int) -> list[dict[str, str]]:
        fields: list[dict[str, str]] = []
        for h in unmapped_headers:
            val = read_text(r, h["colIndex"], skip_if_slave=True)
            if val:
                fields.append(
                    {
                        "label": h["label"],
                        "colLetter": h["colLetter"],
                        "value": val,
                    }
                )
        return fields

    def is_section_banner_row(r: int, raw_id: str, raw_title: str, has_step_data: bool) -> str | None:
        """Detect horizontal section divider rows like 'Kiosk - Manual' or 'Refund'."""
        if raw_id or raw_title or has_step_data:
            return None
        # Case 1: Horizontal merge spanning >= 3 columns starting on this row
        first_bounds = merge_lookup.get((r, 1))
        if first_bounds and first_bounds[0] == r and (first_bounds[3] - first_bounds[1]) >= 2:
            txt = extract_cell_text(ws.cell(r, 1).value)
            if txt:
                return txt
        # Case 2: Only 1 populated cell across the entire row (and Case ID / status / tester are empty)
        populated = []
        for h in headers:
            t = read_text(r, h["colIndex"], skip_if_slave=True)
            if t:
                populated.append((h["colIndex"], t))
        if len(populated) == 1 and populated[0][0] <= 2 and len(populated[0][1]) <= 120:
            return populated[0][1]
        return None

    def is_repeated_header_row(r: int) -> bool:
        """Skip repeated sub-section header rows (identical to header_row)."""
        if not headers:
            return False
        matches = 0
        for h in headers[:6]:
            if extract_cell_text(ws.cell(r, h["colIndex"]).value).lower() == h["label"].lower():
                matches += 1
        return matches >= min(3, len(headers))

    cases: list[dict[str, Any]] = []
    current_case: dict[str, Any] | None = None
    current_id_master: tuple[int, int] | None = None
    current_title_master: tuple[int, int] | None = None
    current_section = _detect_initial_section(ws, header_row_number)
    empty_rows_skipped = 0
    section_rows_detected = 0

    for r in range(header_row_number + 1, (ws.max_row or 0) + 1):
        if is_repeated_header_row(r):
            continue

        id_is_slave, id_is_vslave, id_master = cell_merge_info(r, case_id_col)
        raw_id = "" if (not case_id_col or id_is_slave) else extract_cell_text(ws.cell(r, case_id_col).value)

        title_is_slave, title_is_vslave, title_master = cell_merge_info(r, title_col)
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
        bug_ref = read_text(r, bug_ref_col, skip_if_slave=True)
        evidence_text = read_text(r, evidence_col, skip_if_slave=True)
        notes = read_text(r, notes_col, skip_if_slave=True)
        extra_fields = read_extra_fields(r)

        has_step_data = bool(step_no or step_action or expected_result or step_actual)
        has_case_data = bool(raw_id or raw_title or mod or precond or status_raw or bug_ref or notes or extra_fields)

        if not has_step_data and not has_case_data and not id_is_vslave and not title_is_vslave:
            empty_rows_skipped += 1
            continue

        banner_text = is_section_banner_row(r, raw_id, raw_title, has_step_data)
        if banner_text and not id_is_vslave and not title_is_vslave:
            current_section = banner_text
            current_case = None
            current_id_master = None
            current_title_master = None
            section_rows_detected += 1
            continue

        continues_by_id_merge = bool(id_is_vslave and current_id_master and id_master == current_id_master)
        continues_by_title_merge = bool(
            not case_id_col and title_is_vslave and current_title_master and title_master == current_title_master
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

            if raw_title:
                derived_title = raw_title
            elif step_action:
                derived_title = step_action[:90]
            elif extra_fields:
                preview_parts = [f["value"] for f in extra_fields[:3]]
                if mod:
                    preview_parts.insert(1, mod)
                derived_title = " · ".join(preview_parts)[:100]
            else:
                derived_title = f"{generated_key} (第 {r} 列)"

            current_case = {
                "caseKey": generated_key,
                "module": mod,
                "section": current_section,
                "title": derived_title,
                "precondition": precond,
                "status": normalize_status(status_raw),
                "actualResult": step_actual,
                "tester": tester,
                "executedAt": executed_at,
                "bugRef": bug_ref,
                "notes": notes,
                "initialEvidenceText": evidence_text,
                "extraFields": extra_fields,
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
    if section_rows_detected > 0:
        warnings.append(f"偵測到 {section_rows_detected} 個表內分區標題列（已歸類為個案所屬分區，未誤建假個案）。")

    return cases, warnings


def _load_workbook_safe(file_path: str | Path, read_only: bool = False, data_only: bool = False):
    try:
        return openpyxl.load_workbook(str(file_path), read_only=read_only, data_only=data_only)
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
    wb = _load_workbook_safe(file_path, read_only=False, data_only=False)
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
            # Small bonus for sheets explicitly named "UAT Scope" / "Test Cases"
            name_low = name.lower()
            name_bonus = 3 if any(k in name_low for k in ("uat", "scope", "test case", "testcase")) else 0
            sheets.append(
                {
                    "name": name,
                    "rowCount": ws.max_row or 0,
                    "colCount": ws.max_column or 0,
                    "mergeCount": len(ws.merged_cells.ranges),
                    "detectedHeaderRow": detected_hr,
                    "mappedCount": mapped_count,
                    "_rank": mapped_count + name_bonus,
                }
            )

        selected_sheet = sheet_name if (sheet_name and sheet_name in wb.sheetnames) else None
        if not selected_sheet:
            ordered = sorted(sheets, key=lambda s: (s["_rank"], s["mappedCount"], min(s["rowCount"], 500)), reverse=True)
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
            "extraFieldCount": 0,
            "sampleCases": [],
            "warnings": [],
            "parseError": None,
        }
        try:
            cases, warnings = parse_cases_from_worksheet(ws, effective_hr, effective_mapping)
            mapped_cols = {int(v) for v in effective_mapping.values() if isinstance(v, (int, float)) and int(v) >= 1}
            extra_field_count = sum(1 for h in headers if h["colIndex"] not in mapped_cols)
            parsed_summary = {
                "totalCases": len(cases),
                "totalSteps": sum(len(c["steps"]) for c in cases),
                "multiRowCases": sum(1 for c in cases if len(c["steps"]) > 1),
                "extraFieldCount": extra_field_count,
                "sampleCases": [
                    {
                        "caseKey": c["caseKey"],
                        "module": c["module"],
                        "section": c["section"],
                        "title": c["title"],
                        "status": c["status"],
                        "stepCount": len(c["steps"]),
                        "extraCount": len(c["extraFields"]),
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

        clean_sheets = [{k: v for k, v in s.items() if k != "_rank"} for s in sheets]
        return {
            "sheets": clean_sheets,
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
    wb = _load_workbook_safe(file_path, read_only=False, data_only=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"找不到指定工作表「{sheet_name}」。")
        ws = wb[sheet_name]
        return parse_cases_from_worksheet(ws, header_row, column_mapping)
    finally:
        wb.close()


def _is_column_merged_across_case(merge_lookup: dict, start_row: int, end_row: int, col_idx: int) -> bool:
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
    """Byte-level lossless export using OOXML selective worksheet patching.

    Only the mapped columns inside `run['sheet_name']` are patched; all other
    worksheets, PivotTables, pivotCaches, AutoFilters, VLOOKUPs, customXml
    sensitivity labels, and VBA macros are preserved 100% byte-for-byte.
    """
    is_xlsm = template_full_path.suffix.lower() == ".xlsm"
    sheet_name = run["sheet_name"]
    col_map = json.loads(run.get("column_mapping_json") or "{}")

    def col(key: str) -> int | None:
        v = col_map.get(key)
        return int(v) if isinstance(v, (int, float)) and int(v) >= 1 else None

    status_col = col("status")
    tester_col = col("tester")
    exec_at_col = col("executedAt")
    bug_ref_col = col("bugRef")
    notes_col = col("notes")
    evidence_col = col("evidence")
    actual_col = col("stepActualResult")
    step_status_col = col("stepStatus")

    # Read merge ranges of ONLY the target sheet quickly to decide merged vs per-step actualResult
    merge_lookup: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    if actual_col or step_status_col:
        wb = _load_workbook_safe(template_full_path, read_only=False, data_only=False)
        try:
            if sheet_name not in wb.sheetnames:
                raise ValueError(f"原始母版中找不到工作表「{sheet_name}」。")
            merge_lookup = build_merge_lookup(wb[sheet_name])
        finally:
            wb.close()

    cell_updates: dict[tuple[int, int], Any] = {}

    for tc in cases:
        start_row = int(tc["source_start_row"])
        end_row = int(tc["source_end_row"])

        if status_col:
            cell_updates[(start_row, status_col)] = tc.get("status", "Pending")
        if tester_col:
            cell_updates[(start_row, tester_col)] = tc.get("tester", "")
        if exec_at_col and tc.get("executed_at"):
            cell_updates[(start_row, exec_at_col)] = tc["executed_at"]
        if bug_ref_col:
            cell_updates[(start_row, bug_ref_col)] = tc.get("bug_ref", "")
        if notes_col:
            cell_updates[(start_row, notes_col)] = tc.get("notes", "")
        # Honor A2: only write Evidence if the template actually has a mapped Evidence column
        if evidence_col:
            cell_updates[(start_row, evidence_col)] = _format_evidence_list(tc)

        steps = tc.get("steps") or []
        if actual_col:
            if _is_column_merged_across_case(merge_lookup, start_row, end_row, actual_col):
                lines = [
                    f"[Step {s['step_no']}] {s['actual_result'].strip()}"
                    for s in steps
                    if (s.get("actual_result") or "").strip()
                ]
                val = "\n".join(lines) if lines else (tc.get("actual_result") or "")
                cell_updates[(start_row, actual_col)] = val
            else:
                for s in steps:
                    val = s.get("actual_result") or (tc.get("actual_result") or "" if len(steps) == 1 else "")
                    cell_updates[(int(s["source_row_index"]), actual_col)] = val

        if step_status_col:
            if _is_column_merged_across_case(merge_lookup, start_row, end_row, step_status_col):
                cell_updates[(start_row, step_status_col)] = tc.get("status", "Pending")
            else:
                for s in steps:
                    cell_updates[(int(s["source_row_index"]), step_status_col)] = s.get("step_status", "")

    patched_bytes = patch_workbook_bytes(template_full_path, sheet_name, cell_updates)
    return patched_bytes, is_xlsm


def extract_lookup_keys_for_case(tc: dict[str, Any]) -> list[dict[str, str]]:
    """Build exact business identifier tokens (Case Key, Policy No, Voucher, etc.) for cross-sheet lookup."""
    keys: list[dict[str, str]] = []
    seen: set[str] = set()

    def add_key(label: str, raw_val: str, min_len: int = 2) -> None:
        v = (raw_val or "").strip()
        if len(v) < min_len:
            return
        low = v.lower()
        if low in seen:
            return
        seen.add(low)
        keys.append({"label": label, "value": v})

    add_key("Case ID", tc.get("case_key", ""), min_len=2)

    extra_fields = tc.get("extra_fields") or []
    for f in extra_fields:
        lbl = (f.get("label") or "").lower()
        val = (f.get("value") or "").strip()
        if not val:
            continue
        if any(h in lbl for h in _LOOKUP_FIELD_HINTS):
            # Avoid overly generic single-word/short tokens
            add_key(f["label"], val, min_len=4)

    return keys


def find_cross_sheet_references(
    template_full_path: Path,
    source_sheet_name: str,
    lookup_keys: list[dict[str, str]],
    max_rows_per_sheet: int = 15,
    max_scan_rows_per_sheet: int = 15000,
) -> dict[str, Any]:
    """Stream-scan all other sheets in the workbook for rows matching this case's keys (Policy / Case ID / Voucher)."""
    if not lookup_keys:
        return {"lookupKeys": [], "sheets": [], "totalMatches": 0}

    key_map = {k["value"].lower(): k for k in lookup_keys}
    # Also match numeric IDs with/without leading zeros (e.g. DB prop_no `000020379321` <-> Excel `20379321`)
    for k in lookup_keys:
        v = k["value"].strip()
        if v.isdigit() and len(v) >= 5:
            stripped = v.lstrip("0")
            if len(stripped) >= 5 and stripped not in key_map:
                key_map[stripped] = k
    key_set = set(key_map.keys())

    # Use read_only=True + data_only=True so even 15-sheet, 7,000-row workbooks scan in <0.5s
    wb = _load_workbook_safe(template_full_path, read_only=True, data_only=True)
    matched_sheets: list[dict[str, Any]] = []
    total_matches = 0

    try:
        for name in wb.sheetnames:
            if name == source_sheet_name:
                continue
            ws = wb[name]
            sheet_matches: list[dict[str, Any]] = []
            truncated = False

            # Track nearest recent header-like row (handles multi-block GL sheets cleanly!)
            recent_header: list[str] | None = None
            first_header: list[str] | None = None

            for r_idx, raw_row in enumerate(ws.iter_rows(values_only=True), start=1):
                if r_idx > max_scan_rows_per_sheet:
                    break
                if not raw_row:
                    continue

                # Trim trailing empty cells for speed & cleaner display
                last_non_empty = -1
                for i in range(len(raw_row) - 1, -1, -1):
                    if raw_row[i] is not None and str(raw_row[i]).strip() != "":
                        last_non_empty = i
                        break
                if last_non_empty < 0:
                    continue

                cells_text = [extract_cell_text(raw_row[i]) for i in range(min(last_non_empty + 1, 35))]

                # Detect header-like row (mostly non-numeric short text labels, >= 3 populated cells)
                non_empty_texts = [t for t in cells_text if t]
                if len(non_empty_texts) >= 3:
                    alpha_labels = sum(
                        1
                        for t in non_empty_texts
                        if len(t) <= 36 and any(ch.isalpha() for ch in t) and not t.replace(".", "").replace("-", "").isdigit()
                    )
                    if alpha_labels / len(non_empty_texts) >= 0.75:
                        # Avoid misclassifying a data row that matches one of our keys as a header
                        if not any(t.lower() in key_set for t in non_empty_texts):
                            recent_header = cells_text
                            if first_header is None:
                                first_header = cells_text

                matched_hits = []
                for col_i, txt in enumerate(cells_text):
                    if not txt:
                        continue
                    low = txt.lower()
                    hit_key = key_map.get(low)
                    if not hit_key and txt.isdigit() and len(txt) >= 5:
                        hit_key = key_map.get(txt.lstrip("0"))
                    if hit_key:
                        matched_hits.append(f"{hit_key['label']}={txt}")

                if matched_hits:
                    if len(sheet_matches) >= max_rows_per_sheet:
                        truncated = True
                        break
                    hdr = recent_header or first_header or []
                    pairs = []
                    for col_i, txt in enumerate(cells_text):
                        if not txt:
                            continue
                        col_label = hdr[col_i] if col_i < len(hdr) and hdr[col_i] else f"{get_column_letter(col_i + 1)} 欄"
                        pairs.append({"col": get_column_letter(col_i + 1), "label": col_label, "value": txt})

                    sheet_matches.append(
                        {
                            "rowIndex": r_idx,
                            "matchedBy": sorted(set(matched_hits)),
                            "pairs": pairs,
                        }
                    )

            if sheet_matches:
                total_matches += len(sheet_matches)
                matched_sheets.append(
                    {
                        "sheetName": name,
                        "matchCount": len(sheet_matches),
                        "truncated": truncated,
                        "rows": sheet_matches,
                    }
                )
    finally:
        wb.close()

    return {
        "lookupKeys": lookup_keys,
        "sheets": matched_sheets,
        "totalMatches": total_matches,
    }


def generate_kiosk_sample_workbook_bytes() -> bytes:
    """Generate a realistic Payment Kiosk / Financial Reconciliation UAT workbook (mock anonymized data)."""
    wb = openpyxl.Workbook()
    wb.calculation.fullCalcOnLoad = True

    thin = Side(style="thin", color="CBD5E1")
    border = Border(top=thin, bottom=thin, left=thin, right=thin)

    # Sheet 1: UAT Scope (Wide-table master control sheet)
    ws = wb.active
    ws.title = "UAT Scope"
    ws.freeze_panes = "C3"

    ws.merge_cells("A1:P1")
    ws["A1"] = "Premium Collection - Manual"
    ws["A1"].font = Font(size=12, bold=True, color="0F172A")
    ws["A1"].fill = PatternFill("solid", fgColor="F59E0B")
    ws["A1"].alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[1].height = 24

    headers = [
        "Proposal / Policy",
        "Test Case No.",
        "System",
        "Voucher",
        "Batch",
        "Credit Card",
        "NB/ Renewal",
        "Card type",
        "Bank Charge",
        "Pmt Amt (in pol ccy)",
        "Paid Date",
        "Expected Result",
        "Tested by",
        "Status",
        "BUG JIRA No.",
        "Remarks",
    ]
    widths = [18, 14, 14, 14, 12, 20, 12, 14, 12, 18, 13, 18, 14, 12, 16, 22]

    ws.row_dimensions[2].height = 24
    for idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(2, idx, h)
        c.font = Font(bold=True, color="0F172A")
        c.fill = PatternFill("solid", fgColor="BFDBFE")
        c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        c.border = border
        ws.column_dimensions[get_column_letter(idx)].width = w

    manual_rows = [
        ["90100001", "M01", "CashierApp", "V00016540", "YEOC1701", "401200******0020", "NB", "Local VM", 0, 7997.18, "10/10/2025", "As Expected", "Alice Chan", "", "", "23-Oct-25"],
        ["90100002", "M02", "CashierApp", "V00016547", "YEOC1701", "461654******8050", "NB", "Overseas VM", 62.38, 2290.26, "09/10/2025", "As Expected", "Alice Chan", "", "", "23-Oct-25"],
        ["90100003", "M03", "CashierApp", "V00016541", "YEOC1701", "512345******0000", "NB", "Local VM", 0, 802.40, "10/10/2025", "As Expected", "Bob Wong", "", "", "23-Oct-25"],
    ]
    for offset, rdata in enumerate(manual_rows):
        r = 3 + offset
        for c_i, val in enumerate(rdata, start=1):
            cell = ws.cell(r, c_i, val)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    # Mid-sheet orange section divider row!
    ws.merge_cells("A7:P7")
    ws["A7"] = "Kiosk - Refund"
    ws["A7"].font = Font(size=12, bold=True, color="0F172A")
    ws["A7"].fill = PatternFill("solid", fgColor="F59E0B")
    ws["A7"].alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[7].height = 24

    refund_rows = [
        ["90100011", "M11", "PaymentKiosk", "V00016601", "YEOC1702", "401200******1188", "Renewal", "Local VM", 0, 1002.24, "12/10/2025", "GL Refund Balanced", "Alice Chan", "", "", ""],
        ["90100012", "M12", "PaymentKiosk", "V00016602", "YEOC1702", "461654******9921", "Renewal", "Overseas VM", 18.50, 564.56, "12/10/2025", "GL Refund Balanced", "Bob Wong", "", "", ""],
    ]
    for offset, rdata in enumerate(refund_rows):
        r = 8 + offset
        for c_i, val in enumerate(rdata, start=1):
            cell = ws.cell(r, c_i, val)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    dv = DataValidation(type="list", formula1='"Pending,Pass,Fail,Blocked,N/A"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("N3:N9")

    # Separator tab
    sep = wb.create_sheet("Collection -->")
    sep["A1"] = "Supporting GL & Reconciliation Reports -->"

    # Sheet 3: GL (green tab, multi-block layout mirroring real accounting extracts)
    gl = wb.create_sheet("GL")
    gl.sheet_properties.tabColor = "84CC16"
    gl["A1"] = "Kiosk - Manual GL Extract"
    gl["A1"].fill = PatternFill("solid", fgColor="FACC15")
    gl["A1"].font = Font(bold=True)

    gl_headers = ["sun_cd", "sun_desc", "pol_no", "acct_cd", "ccy", "tran_amt_base", "vch_no", "Test Case No."]
    gl.append([])
    gl.append(gl_headers)
    gl.append(["339400", "Prem Suspense-Proposal", "90100001", "2115110002", "USD", -7997.18, "V00016540", "=VLOOKUP(C3,'UAT Scope'!$A:$P,2,FALSE)"])
    gl.append(["135000", "Sundry Debtors-Bank Chg", "90100001", "1192110001", "HKD", 87.97, "V00016540", "M01"])
    gl.append(["142300", "SCB HKD Clearing", "90100001", "111061070H", "HKD", 7909.21, "V00016540", "M01"])
    gl.append([])
    gl.append(gl_headers)
    gl.append(["339400", "Prem Suspense-Proposal", "90100002", "2115110002", "USD", -2227.88, "V00016547", "=VLOOKUP(C8,'UAT Scope'!$A:$P,2,FALSE)"])
    gl.append(["477200", "Overseas Card Fee Income", "90100002", "2193120001", "HKD", -62.38, "V00016547", "M02"])
    gl.append([])
    gl.append(gl_headers)
    gl.append(["339400", "Policy Payable Refund", "90100011", "2115110009", "HKD", 1002.24, "V00016601", "M11"])

    # Sheet 4: LAC0060R02 (Reconciliation Report with cross-sheet VLOOKUP)
    rep = wb.create_sheet("LAC0060R02")
    rep.sheet_properties.tabColor = "84CC16"
    rep.append(["Auth Date", "Auth Cd", "Payment Total", "Admin Fee", "Policy Ref", "Test Case No.", "Voucher", "UAT Status (VLOOKUP)"])
    rep.append(["17/10/2025", "233001", 7997.18, 0, "90100001", "M01", "V00016540", "=VLOOKUP(E2,'UAT Scope'!$A:$P,14,FALSE)"])
    rep.append(["17/10/2025", "233002", 2290.26, 62.38, "90100002", "M02", "V00016547", "=VLOOKUP(E3,'UAT Scope'!$A:$P,14,FALSE)"])
    rep.append(["17/10/2025", "233003", 802.40, 0, "90100003", "M03", "V00016541", "=VLOOKUP(E4,'UAT Scope'!$A:$P,14,FALSE)"])
    rep.append(["18/10/2025", "233011", 1002.24, 0, "90100011", "M11", "V00016601", "=VLOOKUP(E5,'UAT Scope'!$A:$P,14,FALSE)"])

    out = io.BytesIO()
    wb.save(out)
    wb.close()
    return out.getvalue()


def generate_sample_uat_workbook_bytes(template: str = "multirow") -> bytes:
    if template == "kiosk":
        return generate_kiosk_sample_workbook_bytes()

    wb = openpyxl.Workbook()
    wb.calculation.fullCalcOnLoad = True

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
        [
            "TC-003", "轉數快 FPS", "超過每日轉帳上限攔截", "當日剩餘限額為 HKD 1,000",
            1, "輸入金額 HKD 5,000 並按下一步", "系統阻止送出並顯示清楚的「超過每日限額」提示", "", "", "Pending", "", "", "", "", "法遵檢核點 #C-08",
        ],
        [
            None, None, None, None,
            2, "點擊「調整限額」快捷連結", "正確導向交易限額設定頁且不丟失登入狀態", "", "", None, None, None, None, None, None,
        ],
        [
            "TC-004", "電子結單", "下載上月 PDF 月結單", "帳號至少有 1 份歷史月結單",
            1, "選擇上月份月結單並點擊「下載 PDF」", "成功下載可正常開啟之加密 PDF 結單", "", "", "Pending", "", "", "", "", "法規要求留存截圖",
        ],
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
