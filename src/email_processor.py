"""
Main email processing workflow (Option B):
1. Fetch from Prioritized folder only.
2. Triage (LLM): requires_action? Skip ads, lists, CC/BCC with no action.
3. If yes: LLM reply + tasks (structured JSON) → only write to DB (no draft, no To Do).
4. When status -> "accepted" (via API/UI), create draft and To Do tasks.
5. Notification email on success or error.
"""
import time
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from loguru import logger

from .data_masking import apply_masking_from_config
from .ollama_client import OllamaClient
from .outlook_client import OutlookClient
from .responses_db import (
    get_processed_message_ids,
    insert_email_response,
    insert_response_tasks,
    log_skipped,
)
from .summary_generator import DailyStats
from .todo_client import MicrosoftTodoClient


def _sender_address(msg: dict) -> str:
    """Extract sender email from message."""
    from_ = msg.get("from", {}) or {}
    addr = from_.get("emailAddress", {}) or {}
    return (addr.get("address") or "").strip()


def _subject(msg: dict) -> str:
    return (msg.get("subject") or "").strip()


def _format_recipients(recipients: list | None) -> str:
    """Format To/Cc/Bcc list for triage: 'name <address>' or 'address' per recipient."""
    if not recipients:
        return ""
    parts = []
    for r in recipients:
        addr_obj = r.get("emailAddress") or {}
        address = (addr_obj.get("address") or "").strip()
        name = (addr_obj.get("name") or "").strip()
        if name and address:
            parts.append(f"{name} <{address}>")
        elif address:
            parts.append(address)
        elif name:
            parts.append(name)
    return ", ".join(parts)


def _body_from_message(msg: dict) -> str:
    """Extract plain-text body from Graph message dict (same logic as OutlookClient.get_message_body)."""
    body = msg.get("body", {}) or {}
    if body.get("contentType") == "text":
        return (body.get("content") or "").strip()
    import re
    html = (body.get("content") or "").strip()
    return re.sub(r"<[^>]+>", " ", html).strip()


def _received_at(msg: dict) -> str:
    """ISO datetime when message was received."""
    return (msg.get("receivedDateTime") or msg.get("createdDateTime") or "").strip() or datetime.utcnow().isoformat()


def _tomorrow_iso(timezone: str = "UTC") -> str:
    """Return tomorrow's date as YYYY-MM-DD in the given timezone."""
    try:
        tz = ZoneInfo(timezone)
    except Exception:
        tz = ZoneInfo("UTC")
    tomorrow = (datetime.now(tz) + timedelta(days=1)).date()
    return tomorrow.strftime("%Y-%m-%d")


def _append_error(stats: DailyStats, message: str, max_entries: int = 10) -> None:
    """Append a short error reason to stats.error_messages for the poll-done log."""
    messages = getattr(stats, "error_messages", [])
    stats.error_messages = (messages + [message])[-max_entries:]


def _send_notification(outlook: OutlookClient, to: str, subject: str, body: str) -> None:
    """Send notification email (success or error)."""
    if not to:
        return
    try:
        outlook.send_mail(to=to, subject=subject, body=body, body_type="Text")
        logger.info("Notification sent to {}", to)
    except Exception as e:
        logger.warning("Failed to send notification: {}", e)


def process_inbox(
    outlook: OutlookClient,
    ollama: OllamaClient,
    todo_client: MicrosoftTodoClient,
    config: dict,
    stats: DailyStats | None = None,
    account_label: str | None = None,
) -> DailyStats:
    """
    Poll Prioritized folder → triage → reply+tasks → only write to DB (Option B).
    No draft or To Do created here; created when status -> accepted via API.
    """
    agent = config.get("agent", {})
    base = Path(__file__).resolve().parent.parent
    use_focused_inbox = agent.get("use_focused_inbox", False)
    prioritized_folder = agent.get("prioritized_folder", "Prioritized")
    earliest_date = (agent.get("earliest_date") or "").strip()
    fetch_only = agent.get("fetch_only", False)
    _db_path = agent.get("db_path", "data/email_agent.db")
    db_path = (base / _db_path) if not Path(_db_path).is_absolute() else Path(_db_path)
    notification_email = agent.get("notification_email", "").strip()
    notification_on_error = agent.get("notification_on_error", True)
    notification_on_success = agent.get("notification_on_success", True)
    skip_own_emails = agent.get("skip_own_emails", True)
    messages_per_poll = min(1000, max(1, int(agent.get("messages_per_poll", 30))))
    _max = agent.get("max_process_per_poll", 0)
    try:
        max_process_per_poll = max(0, int(_max)) if _max is not None else 0
    except (TypeError, ValueError):
        max_process_per_poll = 0
    # Cap how many messages we consider (triage) per poll so we don't triage the whole backlog
    _consider = agent.get("max_consider_per_poll")
    if _consider is not None:
        try:
            max_consider_per_poll = max(1, int(_consider))
        except (TypeError, ValueError):
            max_consider_per_poll = (max_process_per_poll * 10) if max_process_per_poll else 0
    else:
        max_consider_per_poll = (max_process_per_poll * 10) if max_process_per_poll else 0
    ollama_delay_seconds = max(0.0, float(agent.get("ollama_delay_seconds", 0)))
    timezone = agent.get("timezone", "UTC")
    default_due = _tomorrow_iso(timezone)

    if stats is None:
        stats = DailyStats()

    try:
        me = outlook.get_me()
        account_email = (me.get("mail") or me.get("userPrincipalName") or "").strip()
    except Exception:
        account_email = ""

    if use_focused_inbox:
        folder_id = "inbox"
        filter_query = "inferenceClassification eq 'focused'"
    else:
        folder_id = outlook.get_folder_id_by_name(prioritized_folder) if prioritized_folder else None
        filter_query = None
    # receivedDateTime in filter (first) so we can use $orderby=receivedDateTime desc for newest-first
    date_filter = f"receivedDateTime ge {(earliest_date or '1970-01-01')}T00:00:00Z"
    filter_query = f"{date_filter} and {filter_query}" if filter_query else date_filter
    if not folder_id:
        logger.warning(
            "Prioritized folder '{}' not found; create it in Outlook or set agent.prioritized_folder (or use agent.use_focused_inbox: true).",
            prioritized_folder,
        )
        return stats

    try:
        messages = outlook.list_messages(
            folder=folder_id,
            top=messages_per_poll,
            filter_query=filter_query,
            order_by="receivedDateTime desc",
        )
    except Exception as e:
        logger.error("Failed to list messages from Prioritized folder: {}", e)
        stats.error_count += 1
        _append_error(stats, f"List messages: {e!s}")
        return stats

    batch_ids = [m.get("id") for m in messages if m.get("id")]
    processed_ids = get_processed_message_ids(db_path, batch_ids)
    # Only consider messages not yet in DB
    to_consider = [m for m in messages if m.get("id") and m.get("id") not in processed_ids]
    new_count_total = len(to_consider)
    # Cap how many we consider this poll so we don't triage the whole backlog (only when limit is on)
    if max_consider_per_poll and new_count_total > max_consider_per_poll:
        to_consider = to_consider[:max_consider_per_poll]
        logger.info(
            "Capping consideration to first {} messages this poll ({} new total)",
            max_consider_per_poll,
            new_count_total,
        )
    logger.info("Fetched {} messages from folder ({} new)", len(messages), new_count_total)
    if new_count_total == 0 and not fetch_only:
        logger.info("No new messages; Ollama not called this poll.")
    if max_process_per_poll:
        logger.info(
            "max_process_per_poll={}: at most {} new rows in email_responses this run (skipped_emails don't count)",
            max_process_per_poll,
            max_process_per_poll,
        )

    responses_this_poll = 0  # only counts inserts into email_responses
    for msg in to_consider:
        if max_process_per_poll and responses_this_poll >= max_process_per_poll:
            break
        msg_id = msg.get("id")
        if not msg_id:
            continue

        sender = _sender_address(msg)
        subject = _subject(msg)
        received_at = _received_at(msg)

        if skip_own_emails and (
            subject.startswith("Email Agent Digest – ")
            or subject.startswith("Email Agent: ")
            or (account_email and sender and sender.lower() == account_email.lower())
        ):
            log_skipped(db_path, account_email, msg_id, subject, reason="skip_own_emails")
            logger.debug("Skipping own email: {} (from {})", subject, sender or "?")
            continue

        if fetch_only:
            insert_email_response(
                db_path, account_email, msg_id, subject, sender, received_at,
                "", "", status="fetched",
            )
            stats.processed_count += 1
            responses_this_poll += 1
            logger.info("Fetched (no LLM): {} - {}", subject, sender)
            continue

        try:
            full_msg = outlook.get_message(msg_id)
            body_content = _body_from_message(full_msg)
            to_line = _format_recipients(full_msg.get("toRecipients"))
            cc_line = _format_recipients(full_msg.get("ccRecipients"))
            bcc_line = _format_recipients(full_msg.get("bccRecipients"))
        except Exception as e:
            logger.warning("Failed to get message for {}: {}", msg_id, e)
            stats.error_count += 1
            _append_error(stats, f"Get message '{subject[:40]}': {e!s}")
            insert_email_response(
                db_path, account_email, msg_id, subject, sender, received_at,
                "", "", status="error", error_message=str(e),
            )
            if notification_on_error:
                _send_notification(
                    outlook, notification_email, "Email Agent: Error",
                    f"Error processing email '{subject}': {e}",
                )
            responses_this_poll += 1
            continue

        masking_result = apply_masking_from_config(body_content, config)
        # Tell triage which account/mailbox is the recipient so it can match To/Cc and decide relevance
        recipient_line = f"Recipient (this mailbox): {account_email}"
        if account_label and account_label.strip():
            recipient_line = f"Recipient (account: {account_label.strip()}): {account_email}"
        header_lines = [recipient_line, f"From: {sender}", f"To: {to_line or '(none)'}", f"Cc: {cc_line or '(none)'}"]
        if bcc_line:
            header_lines.append(f"Bcc: {bcc_line}")
        header_lines.append(f"Subject: {subject}")
        masked_text = "\n".join(header_lines) + "\n\n" + masking_result.text

        logger.info("Calling Ollama triage for: {}", subject)
        try:
            triage = ollama.triage_email(masked_text[:4000])
            if ollama_delay_seconds > 0:
                time.sleep(ollama_delay_seconds)
        except Exception as e:
            logger.warning("Triage failed for {}: {}", msg_id, e)
            stats.error_count += 1
            _append_error(stats, f"Triage '{subject[:40]}': {e!s}")
            insert_email_response(
                db_path, account_email, msg_id, subject, sender, received_at,
                "", "", status="error", error_message=f"Triage: {e}",
            )
            if notification_on_error:
                _send_notification(
                    outlook, notification_email, "Email Agent: Error",
                    f"Triage failed for '{subject}': {e}",
                )
            responses_this_poll += 1
            continue

        if not triage.get("requires_action"):
            logger.info("Skipped (no action): {} - {}", subject, triage.get("reason", ""))
            log_skipped(db_path, account_email, msg_id, subject, reason=triage.get("reason", ""))
            continue

        logger.info("Calling Ollama reply_and_tasks for: {}", subject)
        try:
            result = ollama.reply_and_tasks(masked_text)
            if ollama_delay_seconds > 0:
                time.sleep(ollama_delay_seconds)
        except Exception as e:
            logger.warning("Reply+tasks failed for {}: {}", msg_id, e)
            stats.error_count += 1
            _append_error(stats, f"Reply/tasks '{subject[:40]}': {e!s}")
            insert_email_response(
                db_path, account_email, msg_id, subject, sender, received_at,
                "", "", status="error", error_message=f"LLM: {e}",
            )
            if notification_on_error:
                _send_notification(
                    outlook, notification_email, "Email Agent: Error",
                    f"Reply/tasks failed for '{subject}': {e}",
                )
            responses_this_poll += 1
            continue

        reply_subject = result.get("reply_subject") or f"Re: {subject}"
        reply_body = result.get("reply_body") or ""
        tasks_list = result.get("tasks") or []

        # Option B: only write to DB (no draft, no To Do)
        response_id = insert_email_response(
            db_path,
            account_email=account_email,
            message_id=msg_id,
            subject=subject,
            sender=sender,
            received_at=received_at,
            proposed_subject=reply_subject,
            proposed_body=reply_body,
            status="processed",
        )
        if response_id and tasks_list:
            insert_response_tasks(
                db_path,
                email_response_id=response_id,
                account_email=account_email,
                message_id=msg_id,
                tasks=tasks_list,
                default_due=default_due,
            )

        stats.processed_count += 1
        stats.action_items_count += len(tasks_list)
        stats.add_detail(sender, subject, "Processed", len(tasks_list))

        if notification_on_success:
            _send_notification(
                outlook,
                notification_email,
                "Email Agent: Processed",
                f"Processed: '{subject}'\nProposed reply and {len(tasks_list)} task(s) saved. Accept via API/UI to create draft and To Do tasks.",
            )

        responses_this_poll += 1

    stats.last_run = datetime.utcnow()
    stats.messages_this_run = responses_this_poll
    return stats


def send_daily_summary(
    outlook: OutlookClient,
    config: dict,
    stats: DailyStats,
    summary_time: str,
) -> None:
    """Legacy: draft summary. Replaced by run_digest_summary (10:00/15:00 CET, HTML to OUTLOOK_USER_EMAIL)."""
    from .summary_generator import format_summary_email, get_summary_subject
    agent = config.get("agent", {})
    recipient = agent.get("summary_recipient") or ""
    if not recipient:
        logger.warning("No summary_recipient configured; skipping summary email.")
        return
    subject = get_summary_subject(summary_time)
    body = format_summary_email(stats, summary_time, agent.get("timezone", "UTC"))
    try:
        outlook.create_draft(
            to_recipients=[{"emailAddress": {"address": recipient}}],
            subject=subject,
            body=body,
            body_type="Text",
        )
        logger.info("Summary draft created for {}", summary_time)
    except Exception as e:
        logger.error("Failed to send summary: {}", e)
