"""
Draft reply generation: build Re: subject and body from LLM suggested reply,
then create Outlook draft (via outlook_client).
"""
from typing import Any


def build_draft_subject(original_subject: str) -> str:
    """Return 'Re: <subject>' if not already Re:."""
    s = (original_subject or "").strip()
    if s.lower().startswith("re:"):
        return s
    return f"Re: {s}"


def build_draft_body(
    suggested_reply: str,
    original_sender: str | None = None,
    append_signature: bool = False,
) -> str:
    """Build draft body from LLM suggested reply. Optionally add greeting/signature."""
    body = (suggested_reply or "").strip()
    if not body:
        return ""
    if original_sender and not body.lower().startswith(("hi ", "hello ", "dear ")):
        # Optional: prepend "Hi <name>," from sender
        pass
    return body


def create_draft_from_analysis(
    outlook_client: Any,
    message_id: str,
    original_subject: str,
    original_sender_address: str,
    suggested_reply: str,
) -> dict | None:
    """
    Create an Outlook draft from analysis. Returns draft message dict or None.
    """
    subject = build_draft_subject(original_subject)
    body = build_draft_body(suggested_reply, original_sender=original_sender_address)
    if not body:
        return None
    to_recipients = [{"emailAddress": {"address": original_sender_address}}]
    draft = outlook_client.create_draft(
        to_recipients=to_recipients,
        subject=subject,
        body=body,
        body_type="Text",
    )
    return draft


def create_draft_from_reply(
    outlook_client: Any,
    original_sender_address: str,
    reply_subject: str,
    reply_body: str,
    original_message_id: str | None = None,
) -> dict | None:
    """
    Create an Outlook draft from structured reply (subject + body).
    If original_message_id is provided, creates a reply draft linked to the original message (same thread).
    Otherwise creates a standalone draft.
    Returns draft dict or None.
    """
    if not (reply_body or reply_subject):
        return None
    if original_message_id and original_message_id.strip():
        draft = outlook_client.create_reply_draft(
            original_message_id=original_message_id.strip(),
            body=reply_body.strip(),
            body_type="Text",
        )
        return draft
    to_recipients = [{"emailAddress": {"address": original_sender_address}}]
    draft = outlook_client.create_draft(
        to_recipients=to_recipients,
        subject=reply_subject.strip(),
        body=reply_body.strip(),
        body_type="Text",
    )
    return draft
