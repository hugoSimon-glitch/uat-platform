from __future__ import annotations

import json
import os
import sqlite3
from datetime import datetime, timezone
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_DATA_DIR = BASE_DIR / "data"
PYTHON_CONFIG_PATH = BASE_DIR / "python_location.json"


def get_data_dir() -> Path:
    env_dir = os.environ.get("UAT_DATA_DIR")
    if env_dir:
        data_dir = Path(env_dir).resolve()
    else:
        configured = ""
        if PYTHON_CONFIG_PATH.exists():
            try:
                cfg = json.loads(PYTHON_CONFIG_PATH.read_text(encoding="utf-8"))
                if isinstance(cfg, dict):
                    configured = str(cfg.get("dataDir") or "").strip()
            except Exception:
                configured = ""
        data_dir = Path(configured).resolve() if configured else DEFAULT_DATA_DIR
    data_dir.mkdir(parents=True, exist_ok=True)
    return data_dir


def now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%f")[:-3] + "Z"


def get_connection() -> sqlite3.Connection:
    db_path = get_data_dir() / "uat.sqlite"
    conn = sqlite3.connect(str(db_path), timeout=5.0, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA busy_timeout = 5000;")
    try:
        conn.execute("PRAGMA journal_mode = WAL;")
    except sqlite3.OperationalError:
        conn.execute("PRAGMA journal_mode = DELETE;")
    return conn


def init_db() -> None:
    conn = get_connection()
    try:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS test_runs (
                id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                description TEXT NOT NULL DEFAULT '',
                original_filename TEXT NOT NULL,
                template_path TEXT NOT NULL,
                sheet_name TEXT NOT NULL,
                header_row INTEGER NOT NULL,
                column_mapping_json TEXT NOT NULL,
                warnings_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS test_cases (
                id TEXT PRIMARY KEY,
                run_id TEXT NOT NULL REFERENCES test_runs(id) ON DELETE CASCADE,
                case_key TEXT NOT NULL,
                module TEXT NOT NULL DEFAULT '',
                section TEXT NOT NULL DEFAULT '',
                title TEXT NOT NULL,
                precondition TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'Pending',
                actual_result TEXT NOT NULL DEFAULT '',
                tester TEXT NOT NULL DEFAULT '',
                executed_at TEXT NOT NULL DEFAULT '',
                bug_ref TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                initial_evidence_text TEXT NOT NULL DEFAULT '',
                extra_fields_json TEXT NOT NULL DEFAULT '[]',
                source_start_row INTEGER NOT NULL,
                source_end_row INTEGER NOT NULL,
                sort_order INTEGER NOT NULL,
                version INTEGER NOT NULL DEFAULT 1,
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_test_cases_run_id ON test_cases(run_id, sort_order);

            CREATE TABLE IF NOT EXISTS test_steps (
                id TEXT PRIMARY KEY,
                case_id TEXT NOT NULL REFERENCES test_cases(id) ON DELETE CASCADE,
                step_no TEXT NOT NULL,
                action TEXT NOT NULL DEFAULT '',
                expected_result TEXT NOT NULL DEFAULT '',
                actual_result TEXT NOT NULL DEFAULT '',
                step_status TEXT NOT NULL DEFAULT '',
                source_row_index INTEGER NOT NULL,
                sort_order INTEGER NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_test_steps_case_id ON test_steps(case_id, sort_order);

            CREATE TABLE IF NOT EXISTS evidences (
                id TEXT PRIMARY KEY,
                case_id TEXT NOT NULL REFERENCES test_cases(id) ON DELETE CASCADE,
                step_id TEXT NULL REFERENCES test_steps(id) ON DELETE SET NULL,
                original_name TEXT NOT NULL,
                stored_path TEXT NOT NULL,
                mime_type TEXT NOT NULL,
                size_bytes INTEGER NOT NULL,
                caption TEXT NOT NULL DEFAULT '',
                uploaded_by TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_evidences_case_id ON evidences(case_id, created_at);
            """
        )

        # Safe idempotent schema migrations for existing SQLite databases
        existing_cols = {
            r["name"] for r in conn.execute("PRAGMA table_info(test_cases)").fetchall()
        }
        for col_name, col_def in (
            ("section", "TEXT NOT NULL DEFAULT ''"),
            ("bug_ref", "TEXT NOT NULL DEFAULT ''"),
            ("extra_fields_json", "TEXT NOT NULL DEFAULT '[]'"),
        ):
            if col_name not in existing_cols:
                conn.execute(f"ALTER TABLE test_cases ADD COLUMN {col_name} {col_def};")

        conn.commit()
    finally:
        conn.close()
