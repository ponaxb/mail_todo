"""
DB for Option B: email_responses (proposed reply + status), response_tasks (proposed tasks).
Draft/To Do created only when status -> accepted (via API/UI).
"""
import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from loguru import logger

SCHEMA = """
CREATE TABLE IF NOT EXISTS email_responses (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_email TEXT NOT NULL,
    message_id TEXT NOT NULL,
    subject TEXT,
    sender TEXT,
    received_at TEXT,
    proposed_subject TEXT,
    proposed_body TEXT,
    created_at TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'processed',
    summary_sent_at TEXT,
    draft_id TEXT,
    error_message TEXT
);
CREATE INDEX IF NOT EXISTS idx_email_responses_message_id ON email_responses(message_id);
CREATE INDEX IF NOT EXISTS idx_email_responses_status ON email_responses(status);
CREATE INDEX IF NOT EXISTS idx_email_responses_summary_sent ON email_responses(summary_sent_at);

CREATE TABLE IF NOT EXISTS response_tasks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email_response_id INTEGER,
    skipped_email_id INTEGER,
    account_email TEXT NOT NULL,
    message_id TEXT NOT NULL,
    task_title TEXT NOT NULL,
    due_date TEXT,
    due_time TEXT DEFAULT '09:00',
    created_at TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'processed',
    summary_sent_at TEXT,
    todo_task_id TEXT,
    FOREIGN KEY (email_response_id) REFERENCES email_responses(id),
    FOREIGN KEY (skipped_email_id) REFERENCES skipped_emails(id)
);
CREATE INDEX IF NOT EXISTS idx_response_tasks_email_response_id ON response_tasks(email_response_id);
CREATE INDEX IF NOT EXISTS idx_response_tasks_status ON response_tasks(status);

CREATE TABLE IF NOT EXISTS summaries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_email TEXT NOT NULL,
    summary_json TEXT NOT NULL,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS skipped_emails (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_email TEXT NOT NULL,
    message_id TEXT NOT NULL,
    subject TEXT,
    reason TEXT,
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_skipped_emails_message_id ON skipped_emails(message_id);
"""


def _ensure_db(db_path: str | Path) -> sqlite3.Connection:
    path = Path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path))
    conn.executescript(SCHEMA)
    conn.row_factory = sqlite3.Row
    # Migration: add due_time if missing; allow nullable email_response_id; add skipped_email_id (existing DBs)
    try:
        cur = conn.execute("PRAGMA table_info(response_tasks)")
        rows = cur.fetchall()
        cols = [r[1] for r in rows]
        has_due_time = "due_time" in cols
        has_skipped_email_id = "skipped_email_id" in cols
        # SQLite table_info: (cid, name, type, notnull, dflt_value, pk)
        email_response_id_notnull = any(r[1] == "email_response_id" and r[3] for r in rows)
        if not has_due_time:
            conn.execute("ALTER TABLE response_tasks ADD COLUMN due_time TEXT DEFAULT '09:00'")
            conn.commit()
            cur = conn.execute("PRAGMA table_info(response_tasks)")
            rows = cur.fetchall()
            cols = [r[1] for r in rows]
            has_due_time = True
        if not has_skipped_email_id:
            conn.execute("ALTER TABLE response_tasks ADD COLUMN skipped_email_id INTEGER REFERENCES skipped_emails(id)")
            conn.commit()
            conn.execute("CREATE INDEX IF NOT EXISTS idx_response_tasks_skipped_email_id ON response_tasks(skipped_email_id)")
            conn.commit()
        if email_response_id_notnull:
            cur = conn.execute("PRAGMA table_info(response_tasks)")
            rows = cur.fetchall()
            cols = [r[1] for r in rows]
            has_skipped = "skipped_email_id" in cols
            conn.execute("""
                CREATE TABLE response_tasks_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    email_response_id INTEGER,
                    skipped_email_id INTEGER,
                    account_email TEXT NOT NULL,
                    message_id TEXT NOT NULL,
                    task_title TEXT NOT NULL,
                    due_date TEXT,
                    due_time TEXT DEFAULT '09:00',
                    created_at TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'processed',
                    summary_sent_at TEXT,
                    todo_task_id TEXT,
                    FOREIGN KEY (email_response_id) REFERENCES email_responses(id),
                    FOREIGN KEY (skipped_email_id) REFERENCES skipped_emails(id)
                )
            """)
            if has_skipped:
                conn.execute("""
                    INSERT INTO response_tasks_new
                    (id, email_response_id, skipped_email_id, account_email, message_id, task_title, due_date, due_time, created_at, status, summary_sent_at, todo_task_id)
                    SELECT id, email_response_id, skipped_email_id, account_email, message_id, task_title, due_date, COALESCE(due_time, '09:00'), created_at, status, summary_sent_at, todo_task_id
                    FROM response_tasks
                """)
            else:
                conn.execute("""
                    INSERT INTO response_tasks_new
                    (id, email_response_id, account_email, message_id, task_title, due_date, due_time, created_at, status, summary_sent_at, todo_task_id)
                    SELECT id, email_response_id, account_email, message_id, task_title, due_date, COALESCE(due_time, '09:00'), created_at, status, summary_sent_at, todo_task_id
                    FROM response_tasks
                """)
            conn.execute("DROP TABLE response_tasks")
            conn.execute("ALTER TABLE response_tasks_new RENAME TO response_tasks")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_response_tasks_email_response_id ON response_tasks(email_response_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_response_tasks_skipped_email_id ON response_tasks(skipped_email_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_response_tasks_status ON response_tasks(status)")
            conn.commit()
        # Ensure index on skipped_email_id exists (new DBs have column from schema but no index in schema)
        cur = conn.execute("PRAGMA table_info(response_tasks)")
        if "skipped_email_id" in [r[1] for r in cur.fetchall()]:
            conn.execute("CREATE INDEX IF NOT EXISTS idx_response_tasks_skipped_email_id ON response_tasks(skipped_email_id)")
            conn.commit()
    except Exception as e:
        logger.warning("Migration response_tasks: {}", e)
    return conn


def _resolve_path(db_path: str | Path, base: Path | None = None) -> Path:
    p = Path(db_path)
    if p.is_absolute():
        return p
    return (base or Path.cwd()) / p


def get_processed_message_ids(db_path: str | Path, message_ids: list[str]) -> set[str]:
    """
    Return the subset of message_ids that are already in email_responses or skipped_emails.
    Used as the single source of truth for 'already processed' (no processed_emails.json).
    """
    if not message_ids:
        return set()
    seen: set[str] = set()
    conn = _ensure_db(db_path)
    try:
        # Batch to stay under SQLite parameter limit (~999)
        chunk = 500
        for i in range(0, len(message_ids), chunk):
            part = message_ids[i : i + chunk]
            placeholders = ",".join("?" * len(part))
            cur = conn.execute(
                f"""
                SELECT message_id FROM email_responses WHERE message_id IN ({placeholders})
                UNION
                SELECT message_id FROM skipped_emails WHERE message_id IN ({placeholders})
                """,
                part + part,
            )
            for row in cur.fetchall():
                seen.add(row[0])
        return seen
    finally:
        conn.close()


# ---- Inserts (Option B: only DB, no draft/task yet) ----

def insert_email_response(
    db_path: str | Path,
    account_email: str,
    message_id: str,
    subject: str,
    sender: str,
    received_at: str,
    proposed_subject: str,
    proposed_body: str,
    status: str = "processed",
    error_message: str | None = None,
) -> int | None:
    """Insert one email response row. Returns id or None."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute(
            """
            INSERT INTO email_responses
            (account_email, message_id, subject, sender, received_at, proposed_subject, proposed_body, created_at, status, error_message)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                account_email,
                message_id,
                subject or "",
                sender or "",
                received_at,
                proposed_subject or "",
                proposed_body or "",
                datetime.utcnow().isoformat(),
                status,
                error_message,
            ),
        )
        conn.commit()
        return cur.lastrowid
    except Exception as e:
        logger.warning("Insert email_response failed: {}", e)
        return None
    finally:
        conn.close()


def insert_response_tasks(
    db_path: str | Path,
    email_response_id: int,
    account_email: str,
    message_id: str,
    tasks: list[dict],
    default_due: str | None = None,
) -> list[int]:
    """Insert task rows for an email response. tasks = [{ title, due_date }]. Returns list of ids."""
    conn = _ensure_db(db_path)
    ids: list[int] = []
    try:
        for t in tasks:
            title = (t.get("title") or "").strip()
            if not title:
                continue
            due = t.get("due_date") or default_due or ""
            due_time = (t.get("due_time") or "09:00").strip() or "09:00"
            cur = conn.execute(
                """
                INSERT INTO response_tasks (email_response_id, account_email, message_id, task_title, due_date, due_time, created_at, status)
                VALUES (?, ?, ?, ?, ?, ?, ?, 'processed')
                """,
                (email_response_id, account_email, message_id, title, due or None, due_time, datetime.utcnow().isoformat()),
            )
            if cur.lastrowid:
                ids.append(cur.lastrowid)
        conn.commit()
    except Exception as e:
        logger.warning("Insert response_tasks failed: {}", e)
    finally:
        conn.close()
    return ids


def log_skipped(
    db_path: str | Path,
    account_email: str,
    message_id: str,
    subject: str = "",
    reason: str = "",
) -> int | None:
    """Log an email skipped (by triage or user). Returns the inserted skipped_emails.id, or None on failure."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute(
            """
            INSERT INTO skipped_emails (account_email, message_id, subject, reason, created_at)
            VALUES (?, ?, ?, ?, ?)
            """,
            (account_email, message_id, subject or "", reason or "", datetime.utcnow().isoformat()),
        )
        conn.commit()
        return cur.lastrowid
    except Exception as e:
        logger.warning("Log skipped failed: {}", e)
        return None
    finally:
        conn.close()


# ---- Queries for summary job (Option A: processed and not yet summarized) ----

def get_processed_for_summary(db_path: str | Path) -> tuple[list[dict], list[dict]]:
    """Returns (email_responses, response_tasks) where status='processed' and summary_sent_at IS NULL."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute(
            "SELECT * FROM email_responses WHERE status = 'processed' AND summary_sent_at IS NULL ORDER BY created_at"
        )
        emails = [dict(row) for row in cur.fetchall()]
        cur = conn.execute(
            "SELECT * FROM response_tasks WHERE status = 'processed' AND summary_sent_at IS NULL ORDER BY created_at"
        )
        tasks = [dict(row) for row in cur.fetchall()]
        return emails, tasks
    finally:
        conn.close()


def store_summary(db_path: str | Path, account_email: str, summary_json: dict) -> int | None:
    """Store summary JSON. Returns summary id."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute(
            "INSERT INTO summaries (account_email, summary_json, created_at) VALUES (?, ?, ?)",
            (account_email, json.dumps(summary_json), datetime.utcnow().isoformat()),
        )
        conn.commit()
        return cur.lastrowid
    except Exception as e:
        logger.warning("Store summary failed: {}", e)
        return None
    finally:
        conn.close()


def mark_summary_sent(db_path: str | Path, email_ids: list[int], task_ids: list[int]) -> None:
    """Set summary_sent_at = now() for the given email_response and response_task ids."""
    conn = _ensure_db(db_path)
    now = datetime.utcnow().isoformat()
    try:
        if email_ids:
            placeholders = ",".join("?" * len(email_ids))
            conn.execute(f"UPDATE email_responses SET summary_sent_at = ? WHERE id IN ({placeholders})", [now] + email_ids)
        if task_ids:
            placeholders = ",".join("?" * len(task_ids))
            conn.execute(f"UPDATE response_tasks SET summary_sent_at = ? WHERE id IN ({placeholders})", [now] + task_ids)
        conn.commit()
    except Exception as e:
        logger.warning("Mark summary sent failed: {}", e)
    finally:
        conn.close()


# ---- Accept: load by id, create draft + tasks, update status ----

def get_email_response(db_path: str | Path, response_id: int) -> dict | None:
    """Get one email_response by id."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute("SELECT * FROM email_responses WHERE id = ?", (response_id,))
        row = cur.fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def get_response_tasks(db_path: str | Path, email_response_id: int) -> list[dict]:
    """Get all response_tasks for an email_response."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute("SELECT * FROM response_tasks WHERE email_response_id = ?", (email_response_id,))
        return [dict(row) for row in cur.fetchall()]
    finally:
        conn.close()


def update_response_status(
    db_path: str | Path,
    response_id: int,
    status: str,
    draft_id: str | None = None,
) -> None:
    """Update email_response status (and optional draft_id)."""
    conn = _ensure_db(db_path)
    try:
        if draft_id is not None:
            conn.execute(
                "UPDATE email_responses SET status = ?, draft_id = ? WHERE id = ?",
                (status, draft_id, response_id),
            )
        else:
            conn.execute("UPDATE email_responses SET status = ? WHERE id = ?", (status, response_id))
        conn.commit()
    finally:
        conn.close()


def update_task_status(
    db_path: str | Path,
    task_id: int,
    status: str,
    todo_task_id: str | None = None,
) -> None:
    """Update response_task status (and optional todo_task_id)."""
    conn = _ensure_db(db_path)
    try:
        if todo_task_id is not None:
            conn.execute(
                "UPDATE response_tasks SET status = ?, todo_task_id = ? WHERE id = ?",
                (status, todo_task_id, task_id),
            )
        else:
            conn.execute("UPDATE response_tasks SET status = ? WHERE id = ?", (status, task_id))
        conn.commit()
    finally:
        conn.close()


def update_task_due(
    db_path: str | Path,
    task_id: int,
    due_date: str | None = None,
    due_time: str | None = None,
) -> None:
    """Update response_task due_date and/or due_time."""
    conn = _ensure_db(db_path)
    try:
        if due_date is not None and due_time is not None:
            conn.execute(
                "UPDATE response_tasks SET due_date = ?, due_time = ? WHERE id = ?",
                (due_date, due_time, task_id),
            )
        elif due_date is not None:
            conn.execute("UPDATE response_tasks SET due_date = ? WHERE id = ?", (due_date, task_id))
        elif due_time is not None:
            conn.execute("UPDATE response_tasks SET due_time = ? WHERE id = ?", (due_time, task_id))
        conn.commit()
    finally:
        conn.close()


def get_pending_responses(db_path: str | Path) -> list[dict]:
    """Returns list of processed email_responses with their response_tasks (for UI). Each item: response dict + 'tasks' list."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute(
            "SELECT * FROM email_responses WHERE status = 'processed' ORDER BY received_at DESC"
        )
        responses = [dict(row) for row in cur.fetchall()]
        out = []
        for r in responses:
            rid = r["id"]
            cur = conn.execute("SELECT * FROM response_tasks WHERE email_response_id = ? ORDER BY id", (rid,))
            r["tasks"] = [dict(row) for row in cur.fetchall()]
            out.append(r)
        return out
    finally:
        conn.close()


def get_response_task(db_path: str | Path, task_id: int) -> dict | None:
    """Get one response_task by id."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute("SELECT * FROM response_tasks WHERE id = ?", (task_id,))
        row = cur.fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def skip_response(db_path: str | Path, response_id: int) -> bool:
    """
    Skip this email: record in skipped_emails (so it won't be re-processed), reparent its
    response_tasks to that skipped_emails row (email_response_id = NULL, skipped_email_id = id),
    then delete the email_response row. Returns True if skipped, False if not found.
    """
    row = get_email_response(db_path, response_id)
    if not row:
        return False
    account_email = row.get("account_email") or ""
    message_id = row.get("message_id") or ""
    subject = row.get("subject") or ""
    skipped_id = log_skipped(db_path, account_email, message_id, subject, reason="Skipped by user")
    conn = _ensure_db(db_path)
    try:
        if skipped_id is not None:
            conn.execute(
                "UPDATE response_tasks SET email_response_id = NULL, skipped_email_id = ? WHERE email_response_id = ?",
                (skipped_id, response_id),
            )
        conn.execute("DELETE FROM email_responses WHERE id = ?", (response_id,))
        conn.commit()
    finally:
        conn.close()
    return True


def delete_email_response(db_path: str | Path, response_id: int) -> None:
    """Delete email_response and orphan its response_tasks (set email_response_id = NULL)."""
    conn = _ensure_db(db_path)
    try:
        conn.execute("UPDATE response_tasks SET email_response_id = NULL WHERE email_response_id = ?", (response_id,))
        conn.execute("DELETE FROM email_responses WHERE id = ?", (response_id,))
        conn.commit()
    finally:
        conn.close()


def delete_response_task(db_path: str | Path, task_id: int) -> None:
    """Delete one response_task row."""
    conn = _ensure_db(db_path)
    try:
        conn.execute("DELETE FROM response_tasks WHERE id = ?", (task_id,))
        conn.commit()
    finally:
        conn.close()


def get_last_summary_at(db_path: str | Path) -> str | None:
    """Return created_at of the most recent summary (for stats 'since last summary'). None if no summaries yet."""
    conn = _ensure_db(db_path)
    try:
        cur = conn.execute("SELECT MAX(created_at) FROM summaries")
        row = cur.fetchone()
        val = row[0] if row else None
        return val if val else None
    finally:
        conn.close()


def get_stats(db_path: str | Path, since_iso: str | None = None) -> dict:
    """Return counts for UI: mails_processed (email_responses), mails_skipped (skipped_emails).
    If since_iso is set (e.g. last summary time), counts only rows with created_at > since_iso (since last summary)."""
    conn = _ensure_db(db_path)
    try:
        if since_iso:
            cur = conn.execute("SELECT COUNT(*) FROM email_responses WHERE created_at > ?", (since_iso,))
            mails_processed = cur.fetchone()[0]
            cur = conn.execute("SELECT COUNT(*) FROM skipped_emails WHERE created_at > ?", (since_iso,))
            mails_skipped = cur.fetchone()[0]
        else:
            cur = conn.execute("SELECT COUNT(*) FROM email_responses")
            mails_processed = cur.fetchone()[0]
            cur = conn.execute("SELECT COUNT(*) FROM skipped_emails")
            mails_skipped = cur.fetchone()[0]
        return {"mails_processed": mails_processed, "mails_skipped": mails_skipped}
    finally:
        conn.close()
