"""
Digest summary job (Option A): only processed and not yet summarized.
At 10:00 and 15:00 CET: get rows, LLM summarize, store summary, mark rows, send HTML to OUTLOOK_USER_EMAIL.
"""
from pathlib import Path

from loguru import logger

from .draft_generator import create_draft_from_reply
from .ollama_client import OllamaClient
from .outlook_client import OutlookClient
from .responses_db import (
    get_processed_for_summary,
    get_email_response,
    get_response_tasks,
    mark_summary_sent,
    store_summary,
    update_response_status,
    update_task_status,
)
from .todo_client import MicrosoftTodoClient


def _tomorrow_iso(timezone: str = "UTC") -> str:
    from datetime import datetime, timedelta
    from zoneinfo import ZoneInfo
    try:
        tz = ZoneInfo(timezone)
    except Exception:
        tz = ZoneInfo("UTC")
    return (datetime.now(tz) + timedelta(days=1)).date().strftime("%Y-%m-%d")


def _escape(s: str) -> str:
    """Escape for HTML text content."""
    if not s:
        return ""
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _account_section_html(
    account_label: str,
    emails: list[dict],
    tasks: list[dict],
) -> str:
    """One section per account: heading + table (same structure as UI)."""
    table = _digest_table_html(emails, tasks)
    heading = _escape(account_label)
    return f"<h2 style='margin-top:1.2em;margin-bottom:0.5em;'>{heading}</h2>\n{table}"


def _digest_table_html(emails: list[dict], tasks: list[dict]) -> str:
    """Build digest email HTML with same structure as UI: one row per email, headers Original email | Proposed answer | Proposed task(s)."""
    if not emails:
        return "<p>No pending items.</p>"
    # Group tasks by email_response_id
    tasks_by_response: dict[int, list[dict]] = {}
    for t in tasks:
        rid = t.get("email_response_id")
        if rid is not None:
            tasks_by_response.setdefault(rid, []).append(t)
    rows = []
    for e in emails:
        rid = e.get("id")
        received = e.get("received_at") or ""
        sender = _escape(e.get("sender") or "")
        subject = _escape(e.get("subject") or "(No subject)")
        body = _escape((e.get("proposed_body") or "")[:500])
        if len((e.get("proposed_body") or "")) > 500:
            body += "..."
        task_list = tasks_by_response.get(rid, [])
        task_items = "".join(
            f"<li><strong>{_escape(t.get('task_title') or '')}</strong> (due: {_escape(t.get('due_date') or '')})</li>"
            for t in task_list
        )
        tasks_cell = f"<ul>{task_items}</ul>" if task_items else "<p><em>No proposed tasks.</em></p>"
        rows.append(
            f"<tr>"
            f"<td style='padding:8px;border:1px solid #ccc;vertical-align:top;'><div style='font-size:0.85em;color:#666;'>Received: {_escape(received)}</div><div style='font-size:0.85em;'>From: {sender}</div><div style='font-weight:bold;'>{subject}</div></td>"
            f"<td style='padding:8px;border:1px solid #ccc;vertical-align:top;'><div style='white-space:pre-wrap;'>{body or '(No proposed body)'}</div></td>"
            f"<td style='padding:8px;border:1px solid #ccc;vertical-align:top;'>{tasks_cell}</td>"
            f"</tr>"
        )
    table = (
        "<table style='border-collapse:collapse;width:100%;'>"
        "<thead><tr>"
        "<th style='padding:8px;border:1px solid #ccc;text-align:left;'>Original email</th>"
        "<th style='padding:8px;border:1px solid #ccc;text-align:left;'>Proposed answer</th>"
        "<th style='padding:8px;border:1px solid #ccc;text-align:left;'>Proposed task(s)</th>"
        "</tr></thead><tbody>"
        + "".join(rows)
        + "</tbody></table>"
    )
    return table


def _summary_to_html(summary_json: dict) -> str:
    """Build HTML body from digest summary JSON (legacy list format)."""
    emails = summary_json.get("email_summaries") or []
    tasks = summary_json.get("task_summaries") or []
    parts = []
    if emails:
        parts.append("<h3>Emails</h3><ul>")
        for e in emails:
            subj = e.get("subject", "")
            summ = e.get("summary", "")
            parts.append(f"<li><strong>{subj}</strong><br>{summ}</li>")
        parts.append("</ul>")
    if tasks:
        parts.append("<h3>Tasks</h3><ul>")
        for t in tasks:
            title = t.get("title", "")
            summ = t.get("summary", "")
            due = t.get("due_date", "")
            parts.append(f"<li><strong>{title}</strong> (due: {due})<br>{summ}</li>")
        parts.append("</ul>")
    if not parts:
        return "<p>No pending items.</p>"
    return "\n".join(parts)


def _digest_web_url(config: dict) -> str:
    """Base URL for the app (dashboard). Prefer agent.web_url, else base of outlook.redirect_uri."""
    agent = config.get("agent", {})
    url = (agent.get("web_url") or "").strip()
    if url:
        return url.rstrip("/")
    outlook_cfg = config.get("outlook", {})
    redirect = (outlook_cfg.get("redirect_uri") or "").strip()
    if redirect:
        # e.g. http://localhost:8000/auth/callback -> http://localhost:8000
        base = redirect.split("/auth")[0].rstrip("/") if "/auth" in redirect else redirect
        if base:
            return base
    return "http://localhost:8000"


def _wrap_digest_with_header(html_body: str, web_url: str) -> str:
    """Prepend a top-right link to the webpage so the summary email always contains it."""
    link = _escape(web_url).replace("'", "&#39;")
    header = (
        "<div style='width:100%;margin-bottom:1em;'>"
        "<div style='text-align:right;'>"
        f"<a href='{link}' style='color:#2563eb;text-decoration:none;font-weight:500;'>Open dashboard</a>"
        "</div></div>\n"
    )
    return header + html_body


def _account_email_to_label(outlook_accounts: list[dict]) -> dict[str, str]:
    """Build map account_email (lower) -> display name from outlook_accounts (get_me per account)."""
    out: dict[str, str] = {}
    for acc in outlook_accounts:
        name = (acc.get("name") or "").strip() or "Account"
        try:
            me = acc["outlook"].get_me()
            mail = (me.get("mail") or me.get("userPrincipalName") or "").strip().lower()
            if mail:
                out[mail] = name
        except Exception:
            pass
    return out


def run_combined_digest(
    outlook_accounts: list[dict],
    ollama: OllamaClient,
    config: dict,
    summary_time: str,
) -> None:
    """
    One digest email with one section per account. Gets all processed-not-summarized rows,
    groups by account_email, builds HTML sections, sends one email (using first account's Outlook).
    """
    agent = config.get("agent", {})
    if agent.get("fetch_only"):
        logger.info("Digest skipped (fetch_only); no LLM.")
        return
    base = Path(__file__).resolve().parent.parent
    _db_path = agent.get("db_path", "data/email_agent.db")
    db_path = (base / _db_path) if not Path(_db_path).is_absolute() else Path(_db_path)
    recipient = (agent.get("summary_recipient") or "").strip()
    if not recipient:
        logger.warning("No summary_recipient configured; skipping digest.")
        return

    emails, tasks = get_processed_for_summary(db_path)
    if not emails and not tasks:
        logger.info("Digest: no processed items to summarize.")
        return

    # Group by account_email
    emails_by_account: dict[str, list[dict]] = {}
    for e in emails:
        key = (e.get("account_email") or "").strip() or "_unknown"
        emails_by_account.setdefault(key, []).append(e)
    # Tasks per account: those whose email_response_id belongs to that account's emails
    tasks_by_account: dict[str, list[dict]] = {}
    for acc_key in emails_by_account:
        response_ids = {e["id"] for e in emails_by_account[acc_key]}
        tasks_by_account[acc_key] = [t for t in tasks if t.get("email_response_id") in response_ids]

    account_email_to_label = _account_email_to_label(outlook_accounts)
    # Account order: same as config (outlook_accounts), then _unknown last
    config_order_emails: list[str] = []
    for acc in outlook_accounts:
        try:
            me = acc["outlook"].get_me()
            mail = (me.get("mail") or me.get("userPrincipalName") or "").strip().lower()
            if mail:
                config_order_emails.append(mail)
        except Exception:
            pass
    section_order = [e for e in config_order_emails if e in emails_by_account]
    section_order += sorted([k for k in emails_by_account if k not in config_order_emails], key=lambda x: (x == "_unknown", x.lower()))

    sections: list[str] = []
    for account_email in section_order:
        account_emails = emails_by_account[account_email]
        account_tasks = tasks_by_account.get(account_email, [])
        label = account_email_to_label.get(account_email.lower(), account_email) if account_email != "_unknown" else "Other"
        sections.append(_account_section_html(label, account_emails, account_tasks))

    html_body = "\n".join(sections)
    web_url = _digest_web_url(config)
    html_body = _wrap_digest_with_header(html_body, web_url)

    # Optional: LLM summarize and store (one summary per account or combined)
    try:
        for account_email, account_emails in emails_by_account.items():
            account_tasks = tasks_by_account.get(account_email, [])
            emails_text = "\n".join(
                f"- Subject: {e.get('subject', '')} | Proposed reply: {(e.get('proposed_body') or '')[:200]}..."
                for e in account_emails
            )
            tasks_text = "\n".join(
                f"- {t.get('task_title', '')} (due: {t.get('due_date', '')})"
                for t in account_tasks
            )
            summary_json = ollama.summarize_digest(emails_text, tasks_text)
            store_summary(db_path, account_email if account_email != "_unknown" else recipient, summary_json)
    except Exception as e:
        logger.warning("Digest LLM/store skipped: {}", e)

    email_ids = [e["id"] for e in emails]
    task_ids = [t["id"] for t in tasks]
    mark_summary_sent(db_path, email_ids, task_ids)

    subject = f"Email Agent Digest – {summary_time}"
    # Send using first account that has token
    outlook_to_send = None
    for acc in outlook_accounts:
        try:
            diag = acc["outlook"].get_auth_diagnostics()
            if diag.get("cache_file_exists") and diag.get("cache_has_refresh_token"):
                outlook_to_send = acc["outlook"]
                break
        except Exception:
            pass
    if not outlook_to_send:
        logger.warning("No account with token to send digest; skipping send.")
        return
    try:
        outlook_to_send.send_mail(to=recipient, subject=subject, body=html_body, body_type="HTML")
        logger.info("Digest (by account) sent to {} at {}", recipient, summary_time)
    except Exception as e:
        logger.error("Failed to send digest: {}", e)


def run_digest_summary(
    outlook: OutlookClient,
    ollama: OllamaClient,
    config: dict,
    summary_time: str,
    account_email_filter: str | None = None,
) -> None:
    """
    Get processed rows not yet summarized (optionally for one account) → LLM summarize → store summary → mark rows → send HTML email.
    When account_email_filter is set, only that account's rows are included (single-account mode).
    """
    agent = config.get("agent", {})
    if agent.get("fetch_only"):
        logger.info("Digest skipped (fetch_only); no LLM.")
        return
    base = Path(__file__).resolve().parent.parent
    _db_path = agent.get("db_path", "data/email_agent.db")
    db_path = (base / _db_path) if not Path(_db_path).is_absolute() else Path(_db_path)
    recipient = (agent.get("summary_recipient") or "").strip()
    if not recipient:
        logger.warning("No summary_recipient (OUTLOOK_USER_EMAIL) configured; skipping digest.")
        return

    emails, tasks = get_processed_for_summary(db_path)
    if account_email_filter:
        key = account_email_filter.strip().lower()
        emails = [e for e in emails if (e.get("account_email") or "").strip().lower() == key]
        tasks = [t for t in tasks if (t.get("account_email") or "").strip().lower() == key]
    if not emails and not tasks:
        logger.info("Digest: no processed items to summarize.")
        return

    # Same structure as UI: one row per email, headers Original email | Proposed answer | Proposed task(s)
    html_body = _digest_table_html(emails, tasks)
    web_url = _digest_web_url(config)
    html_body = _wrap_digest_with_header(html_body, web_url)

    # Optional: LLM summarize and store for records (email body is the table above)
    try:
        emails_text = "\n".join(
            f"- Subject: {e.get('subject', '')} | Proposed reply: {(e.get('proposed_body') or '')[:200]}..."
            for e in emails
        )
        tasks_text = "\n".join(
            f"- {t.get('task_title', '')} (due: {t.get('due_date', '')})"
            for t in tasks
        )
        summary_json = ollama.summarize_digest(emails_text, tasks_text)
        store_summary(db_path, account_email_filter or recipient, summary_json)
    except Exception as e:
        logger.warning("Digest LLM/store skipped: {}", e)

    email_ids = [e["id"] for e in emails]
    task_ids = [t["id"] for t in tasks]
    mark_summary_sent(db_path, email_ids, task_ids)
    subject = f"Email Agent Digest – {summary_time}"
    try:
        outlook.send_mail(to=recipient, subject=subject, body=html_body, body_type="HTML")
        logger.info("Digest sent to {} at {}", recipient, summary_time)
    except Exception as e:
        logger.error("Failed to send digest: {}", e)


def create_draft_only(
    outlook: OutlookClient,
    db_path: Path,
    response_id: int,
) -> dict:
    """
    Create Outlook draft only for this response; update DB status and draft_id.
    Returns { draft_id } or { error }.
    """
    row = get_email_response(db_path, response_id)
    if not row:
        return {"error": "Response not found"}
    if row.get("status") != "processed":
        return {"error": f"Response status is '{row.get('status')}', not 'processed'"}

    sender = row.get("sender") or ""
    proposed_subject = row.get("proposed_subject") or ""
    proposed_body = row.get("proposed_body") or ""
    message_id = (row.get("message_id") or "").strip()

    if not (proposed_body or proposed_subject):
        return {"error": "No proposed reply to create draft from"}

    try:
        draft = create_draft_from_reply(
            outlook, sender, proposed_subject, proposed_body,
            original_message_id=message_id or None,
        )
    except Exception as e:
        return {"error": f"Draft failed: {e}"}

    if not draft or not draft.get("id"):
        return {"error": "Draft creation returned no id"}

    draft_id = draft["id"]
    web_link = (draft.get("webLink") or "").strip()
    if not web_link:
        try:
            full = outlook.get_message(draft_id)
            web_link = (full.get("webLink") or "").strip()
        except Exception:
            pass

    update_response_status(db_path, response_id, "accepted", draft_id=draft_id)
    result = {"draft_id": draft_id}
    if web_link:
        result["web_link"] = web_link
    # Deep link to open draft in Outlook app (desktop/phone/tablet) if installed
    result["outlook_app_link"] = f"ms-outlook://emails/message/{draft_id}"
    return result


def create_task_only(
    todo_client: MicrosoftTodoClient,
    db_path: Path,
    task_id: int,
    timezone: str = "Europe/Paris",
) -> dict:
    """
    Create one Microsoft To Do task from response_task; update DB status and todo_task_id.
    Returns { todo_task_id } or { error }.
    """
    from .responses_db import get_response_task

    row = get_response_task(db_path, task_id)
    if not row:
        return {"error": "Task not found"}
    if row.get("status") != "processed":
        return {"error": f"Task status is '{row.get('status')}', not 'processed'"}

    title = row.get("task_title") or ""
    due_date = row.get("due_date")
    due_time = (row.get("due_time") or "09:00").strip() or "09:00"

    if not title:
        return {"error": "Task has no title"}

    task = todo_client.create_task(
        title=title,
        due_date=due_date,
        due_time=due_time,
        timezone=timezone,
    )
    if not task or not task.get("id"):
        return {"error": "To Do create failed"}

    update_task_status(db_path, task_id, "accepted", todo_task_id=task["id"])
    return {"todo_task_id": task["id"]}


def accept_response(
    outlook: OutlookClient,
    todo_client: MicrosoftTodoClient,
    db_path: Path,
    response_id: int,
    timezone: str = "UTC",
) -> dict:
    """
    When status -> accepted: create Outlook draft and Microsoft To Do tasks, update DB.
    Returns { draft_id, task_ids, error? }.
    """
    row = get_email_response(db_path, response_id)
    if not row:
        return {"error": "Response not found"}
    if row.get("status") != "processed":
        return {"error": f"Response status is '{row.get('status')}', not 'processed'"}

    sender = row.get("sender") or ""
    proposed_subject = row.get("proposed_subject") or ""
    proposed_body = row.get("proposed_body") or ""
    default_due = _tomorrow_iso(timezone)

    draft_id = None
    message_id = (row.get("message_id") or "").strip()
    if proposed_body or proposed_subject:
        try:
            draft = create_draft_from_reply(
                outlook, sender, proposed_subject, proposed_body,
                original_message_id=message_id or None,
            )
            if draft and draft.get("id"):
                draft_id = draft["id"]
        except Exception as e:
            return {"error": f"Draft failed: {e}"}

    task_rows = get_response_tasks(db_path, response_id)
    todo_ids = []
    for t in task_rows:
        title = t.get("task_title") or ""
        due = t.get("due_date") or default_due
        due_time = (t.get("due_time") or "09:00").strip() or "09:00"
        task = todo_client.create_task(title=title, due_date=due, due_time=due_time, timezone=timezone)
        if task and task.get("id"):
            todo_ids.append(task["id"])
            update_task_status(db_path, t["id"], "accepted", todo_task_id=task["id"])

    update_response_status(db_path, response_id, "accepted", draft_id=draft_id)
    return {"draft_id": draft_id, "task_ids": todo_ids}
