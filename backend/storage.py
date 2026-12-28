from __future__ import annotations

import re
import shutil
import time
import uuid
from pathlib import Path

from .db import get_data_dir

MAX_EVIDENCE_BYTES = 15 * 1024 * 1024  # 15 MB
MAX_EXCEL_BYTES = 25 * 1024 * 1024  # 25 MB

ALLOWED_EVIDENCE_EXTS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".gif",
    ".pdf",
    ".txt",
    ".log",
    ".csv",
    ".json",
}


def sanitize_filename(name: str | None) -> str:
    base = Path(name or "file").name
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", base).strip()
    return cleaned or "file"


def _ensure_subdir(*segments: str) -> Path:
    target = get_data_dir().joinpath(*segments)
    target.mkdir(parents=True, exist_ok=True)
    return target


def save_template_bytes(data: bytes, original_name: str) -> str:
    target_dir = _ensure_subdir("templates")
    ext = Path(original_name).suffix.lower() or ".xlsx"
    file_name = f"{uuid.uuid4()}{ext}"
    (target_dir / file_name).write_bytes(data)
    return str(Path("templates") / file_name)


def save_evidence_bytes(run_id: str, case_id: str, data: bytes, original_name: str) -> str:
    target_dir = _ensure_subdir("evidence", run_id, case_id)
    ext = Path(original_name).suffix.lower()
    file_name = f"{uuid.uuid4()}{ext}"
    (target_dir / file_name).write_bytes(data)
    return str(Path("evidence") / run_id / case_id / file_name)


def save_temp_upload_bytes(data: bytes, original_name: str) -> dict[str, str]:
    target_dir = _ensure_subdir("tmp")
    token = str(uuid.uuid4())
    ext = Path(original_name).suffix.lower() or ".xlsx"
    file_name = f"{token}{ext}"
    full_path = target_dir / file_name
    full_path.write_bytes(data)
    return {
        "token": token,
        "relative_path": str(Path("tmp") / file_name),
        "full_path": str(full_path),
    }


def resolve_stored_path(relative_path: str) -> Path:
    root = get_data_dir().resolve()
    full = (root / relative_path).resolve()
    try:
        full.relative_to(root)
    except ValueError as exc:
        raise ValueError("無效的檔案路徑") from exc
    return full


def find_temp_file_by_token(token: str | None) -> dict[str, Path | str] | None:
    if not token or not re.fullmatch(r"[0-9a-fA-F-]{36}", token):
        return None
    tmp_dir = _ensure_subdir("tmp")
    for entry in tmp_dir.iterdir():
        if entry.is_file() and entry.name.startswith(f"{token}."):
            return {
                "relative_path": str(Path("tmp") / entry.name),
                "full_path": entry,
            }
    return None


def delete_stored_file(relative_path: str | None) -> None:
    if not relative_path:
        return
    try:
        full = resolve_stored_path(relative_path)
        if full.exists() and full.is_file():
            full.unlink()
    except Exception:
        pass


def delete_run_directory(run_id: str) -> None:
    try:
        full = resolve_stored_path(str(Path("evidence") / run_id))
        if full.exists() and full.is_dir():
            shutil.rmtree(full, ignore_errors=True)
    except Exception:
        pass


def cleanup_stale_temp_files(max_age_seconds: int = 7200) -> None:
    try:
        tmp_dir = _ensure_subdir("tmp")
        now = time.time()
        for entry in tmp_dir.iterdir():
            if entry.is_file() and (now - entry.stat().st_mtime) > max_age_seconds:
                entry.unlink(missing_ok=True)
    except Exception:
        pass
