"""
Daily summary: aggregate stats (processed, high priority, tasks, drafts, errors)
and format as email body. Sent at configured times (e.g. 12:00, 17:00).
"""
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any


@dataclass
class DailyStats:
    """Accumulated stats for summary."""
    processed_count: int = 0
    messages_this_run: int = 0  # set by process_inbox: how many messages handled this poll
    high_priority_count: int = 0
    action_items_count: int = 0
    tasks_created_count: int = 0
    draft_replies_count: int = 0
    error_count: int = 0
    error_messages: list[str] = field(default_factory=list)  # short reasons for logging
    last_run: datetime | None = None
    details: list[dict] = field(default_factory=list)

    def add_detail(self, sender: str, subject: str, status: str, actions_count: int) -> None:
        self.details.append({
            "sender": sender,
            "subject": subject,
            "status": status,
            "actions_count": actions_count,
        })


def format_summary_email(
    stats: DailyStats,
    summary_time: str,
    timezone: str = "UTC",
) -> str:
    """Format summary as plain-text email body."""
    now = stats.last_run or datetime.utcnow()
    date_str = now.strftime("%Y-%m-%d")
    body = f"""📧 Email Agent Summary - {date_str} {summary_time}

Processed Emails: {stats.processed_count}
High Priority: {stats.high_priority_count}
Action Items Extracted: {stats.action_items_count}
Tasks Created: {stats.tasks_created_count}
Draft Replies: {stats.draft_replies_count}

Details:
"""
    for d in stats.details:
        body += f"- {d.get('sender', '')} - {d.get('subject', '')} - Status: {d.get('status', '')} - Actions: {d.get('actions_count', 0)} items\n"

    body += f"""
Errors: {stats.error_count}
Last run: {stats.last_run.isoformat() if stats.last_run else 'N/A'}
"""
    return body


def get_summary_subject(summary_time: str) -> str:
    """Subject line for summary email."""
    return f"Email Agent Summary - {summary_time}"
