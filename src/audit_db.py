"""
SQLite audit log: account, message_id, subject, draft_id, task_ids, created_at, error_message.
"""
import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from loguru import logger

SCHEMA = """
CREATE TABLE IF NOT EXISTS processed_emails (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_email TEXT NOT NULL,
    message_id TEXT NOT NULL,
    subject TEXT,
    draft_id TEXT,
    task_ids TEXT,
    created_at TEXT NOT NULL,
    error_message TEXT
);
CREATE INDEX IF NOT EXISTS idx_processed_emails_message_id ON processed_emails(message_id);
"""


def _ensure_db(db_path: str | Path) -> sqlite3.Connection:
    path = Path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path))
    conn.executescript(SCHEMA)
    return conn


def log_processed(
    db_path: str | Path,
    account_email: str,
    message_id: str,
    subject: str = "",
    draft_id: str | None = None,
    task_ids: list[str] | None = None,
    error_message: str | None = None,
) -> None:
    """Insert one audit record (success or error)."""
    conn = _ensure_db(db_path)
    try:
        task_ids_json = json.dumps(task_ids or []) if task_ids else None
        conn.execute(
            """
            INSERT INTO processed_emails
            (account_email, message_id, subject, draft_id, task_ids, created_at, error_message)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                account_email,
                message_id,
                subject or "",
                draft_id,
                task_ids_json,
                datetime.utcnow().isoformat(),
                error_message,
            ),
        )
        conn.commit()
    except Exception as e:
        logger.warning("Audit DB insert failed: {}", e)
    finally:
        conn.close()


def log_skipped(
    db_path: str | Path,
    account_email: str,
    message_id: str,
    subject: str = "",
    reason: str = "",
) -> None:
    """Log an email that was skipped (e.g. triage: no action required)."""
    log_processed(
        db_path,
        account_email=account_email,
        message_id=message_id,
        subject=subject,
        error_message=f"[skipped] {reason}" if reason else "[skipped]",
    )
