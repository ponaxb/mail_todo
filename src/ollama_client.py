"""
Ollama API client: analyze email (importance, action items), generate reply.
Supports local Ollama (no API key) or remote URL. Returns structured JSON.
"""
import json
import re
from typing import Any

import httpx
from loguru import logger

# Default prompt for analysis (structured output)
ANALYSIS_PROMPT = """Analyze this email and respond with a JSON object only (no other text).
Use exactly this structure:
{{
  "importance": "high" | "medium" | "low",
  "action_items": ["item1", "item2"],
  "deadline": "date or null if none",
  "suggested_reply": "Brief professional reply text (1-3 sentences)"
}}

Email:
---
{email_text}
---
Respond with only the JSON object."""

REPLY_PROMPT = """Based on this email, write a short professional reply (1-3 sentences). Reply only with the reply text, no quotes or labels.

Email:
---
{email_text}
---
Reply:"""

# Triage: does this email require the recipient's action?
TRIAGE_PROMPT = """You are given an email with: Recipient (account: <name>): <email> — the mailbox being checked (e.g. personal / pontus.axblom@outlook.com or beatlab / pontus.axblom@vasculrhealth.com); then From, To, Cc, Bcc, Subject, and body.
The recipient is the person whose inbox this is (the Recipient line); they may appear in To or in Cc/Bcc. Decide whether this email requires action from that recipient (something they need to do or reply to). Use To/Cc/Bcc to see whether the recipient is addressed as primary (To) or copied (Cc/Bcc); do not skip solely because they are in Cc—use content and addressing together.
Set requires_action true if: the email is directed at the recipient (e.g. by name or "you"), or asks them to do something (reply, review, send, confirm), or contains a direct request involving them.
Set requires_action false only when: the email is clearly not for the recipient (e.g. directed only at others with no request or relevance to them), or it is an ad/newsletter/mailing-list/automated notification with no direct request to the recipient, or it is purely informational with no ask.
Respond with a JSON object only (no other text):
{{
  "requires_action": true or false,
  "reason": "Brief reason (e.g. 'Direct request for reply' or 'Addressed to recipient in Cc' or 'Newsletter')"
}}

Email (headers and excerpt):
---
{email_text}
---
Respond with only the JSON object."""

# Full reply + tasks (structured, default due tomorrow)
REPLY_AND_TASKS_PROMPT = """You are helping the recipient reply to this email and create follow-up tasks.
Write a reply in a professional, concise style that relates to the email content.
Also extract actionable tasks from the email (e.g. "Send pitcheck to X", "Review document by Friday").
Use ISO date for due_date (YYYY-MM-DD). If the email does not specify a due date, use tomorrow's date.
Respond with a JSON object only (no other text):
{{
  "reply_subject": "Re: <original subject or similar>",
  "reply_body": "The reply text in 1-4 sentences.",
  "tasks": [
    {{ "title": "Task title", "due_date": "YYYY-MM-DD" }}
  ]
}}

Email:
---
{email_text}
---
Respond with only the JSON object."""

# Digest summary: one bullet + two sentences per email, one bullet + one sentence + due date per task
DIGEST_SUMMARY_PROMPT = """Summarize these pending emails and tasks for a daily digest.
For each email: one bullet point and two sentences.
For each task: one bullet point, one sentence, and the due date.
Respond with a JSON object only (no other text):
{{
  "email_summaries": [
    {{ "subject": "Email subject", "summary": "Bullet and two sentences." }}
  ],
  "task_summaries": [
    {{ "title": "Task title", "summary": "Bullet and one sentence.", "due_date": "YYYY-MM-DD" }}
  ]
}}

Pending emails (subject, proposed reply excerpt):
---
{emails_text}
---

Pending tasks (title, due_date):
---
{tasks_text}
---
Respond with only the JSON object."""


class OllamaClient:
    """Client for Ollama-compatible API (local or remote)."""

    def __init__(
        self,
        api_url: str,
        model: str = "llama2",
        temperature: float = 0.7,
        api_key: str | None = None,
        think: str | bool | None = None,
        triage_model: str | None = None,
        reply_model: str | None = None,
        digest_model: str | None = None,
    ):
        self.api_url = api_url.rstrip("/")
        self.model = model
        self.temperature = temperature
        self.api_key = api_key or ""
        self.think = think  # "low" | "medium" | "high" | True | False for reasoning models
        self.triage_model = triage_model  # evaluation: requires_action? If unset, use model
        self.reply_model = reply_model  # proposal: reply + tasks. If unset, use model
        self.digest_model = digest_model  # digest summary. If unset, use model
        self._client = httpx.Client(timeout=120.0)

    def _headers(self) -> dict[str, str]:
        h = {"Content-Type": "application/json"}
        if self.api_key:
            h["Authorization"] = f"Bearer {self.api_key}"
        return h

    def _post_completion(self, prompt: str, model: str | None = None) -> str:
        """Send prompt and return raw response text. model overrides self.model when provided."""
        url = f"{self.api_url}/api/generate"
        payload: dict[str, Any] = {
            "model": model or self.model,
            "prompt": prompt,
            "stream": False,
            "format": "json",
            "options": {"temperature": self.temperature},
        }
        if self.think is not None:
            payload["think"] = self.think
        try:
            resp = self._client.post(
                url,
                json=payload,
                headers=self._headers(),
            )
            try:
                body = (resp.text or "").strip()
            except Exception as read_err:
                body = getattr(read_err, "args", [""]) and str(read_err.args[0]) if read_err.args else str(read_err)
                if "requires_action" not in body and "{" not in body:
                    raise
                body = body.strip()
            logger.info("Ollama raw response (status={}): {!r}", resp.status_code, (body[:800] if body else "(empty)"))
            if resp.status_code >= 400:
                logger.warning("Ollama HTTP {}; body: {!r}", resp.status_code, body[:800])
                if body and ("requires_action" in body or "{" in body):
                    return body
                resp.raise_for_status()
            try:
                data = json.loads(body) if body else {}
            except json.JSONDecodeError:
                return body
            raw = data.get("response", "")
            out = (raw if isinstance(raw, str) else "").strip()
            return out if out else body
        except httpx.HTTPError as e:
            body = ""
            if hasattr(e, "response") and e.response is not None:
                try:
                    body = (e.response.text or "").strip()
                except Exception:
                    body = str(e)[:2000]
            if not body:
                body = str(e)[:2000]
            logger.warning("Ollama HTTP error; body: {!r}", body[:800] if body else "(none)")
            if body and ("requires_action" in body or "{" in body):
                return body
            logger.error("Ollama API error: {}", e)
            raise
        except Exception as e:
            err_str = str(e)
            if "requires_action" in err_str or "{" in err_str:
                logger.warning("Ollama non-HTTP error (using message as body): {!r}", err_str[:300])
                return err_str
            raise

    def _extract_json(self, text: str) -> dict:
        """Extract first JSON object from model output. Handles markdown code blocks and fragments."""
        text = text.strip()
        # Strip markdown code block if present
        if "```" in text:
            match = re.search(r"```(?:json)?\s*(\{[\s\S]*?\})\s*```", text)
            if match:
                text = match.group(1)
        text = text.strip()
        # Find {...}
        start = text.find("{")
        if start == -1:
            return {}
        depth = 0
        end = -1
        for i in range(start, len(text)):
            if text[i] == "{":
                depth += 1
            elif text[i] == "}":
                depth -= 1
                if depth == 0:
                    end = i + 1
                    break
        if end == -1:
            return {}
        try:
            return json.loads(text[start:end])
        except json.JSONDecodeError:
            return {}

    def analyze_email(self, email_text: str) -> dict[str, Any]:
        """
        Analyze email: importance, action_items, deadline, suggested_reply.
        Returns dict with keys importance, action_items, deadline, suggested_reply.
        """
        prompt = ANALYSIS_PROMPT.format(email_text=email_text[:8000])
        raw = self._post_completion(prompt)
        out = self._extract_json(raw)
        return {
            "importance": out.get("importance", "medium"),
            "action_items": out.get("action_items") or [],
            "deadline": out.get("deadline"),
            "suggested_reply": out.get("suggested_reply", ""),
        }

    def generate_reply(self, email_text: str) -> str:
        """Generate a short reply to the email. Returns plain text."""
        prompt = REPLY_PROMPT.format(email_text=email_text[:8000])
        return self._post_completion(prompt).strip()

    def triage_email(self, email_text: str) -> dict[str, Any]:
        """Returns { requires_action: bool, reason: str }. If requires_action is True, process the email."""
        try:
            prompt = TRIAGE_PROMPT.format(email_text=email_text[:4000])
            raw = self._post_completion(prompt, model=self.triage_model or self.model)
            out = self._extract_json(raw)
            if not out and raw:
                # Fragment or invalid JSON: look for requires_action pattern
                if re.search(r'"requires_action"\s*:\s*false', raw, re.IGNORECASE):
                    return {"requires_action": False, "reason": "parsed_fragment"}
                if re.search(r'"requires_action"\s*:\s*true', raw, re.IGNORECASE):
                    return {"requires_action": True, "reason": "parsed_fragment"}
                if '"requires_action"' in raw or "'requires_action'" in raw:
                    return {"requires_action": True, "reason": "parsed_fragment_incomplete"}
            return {
                "requires_action": bool(out.get("requires_action", True)),
                "reason": str(out.get("reason", "") or "").strip() or "unknown",
            }
        except Exception as e:
            err_str = str(e)
            if "requires_action" in err_str:
                if re.search(r'"requires_action"\s*:\s*false', err_str, re.IGNORECASE):
                    return {"requires_action": False, "reason": "parsed_from_error"}
                return {"requires_action": True, "reason": "parsed_from_error"}
            logger.warning("Triage parse/API error, skipping as no action: {}", e)
            return {"requires_action": False, "reason": f"triage_error: {e!s}"}

    def reply_and_tasks(self, email_text: str) -> dict[str, Any]:
        """Returns { reply_subject, reply_body, tasks: [{ title, due_date }] }. Default due_date is tomorrow if missing."""
        prompt = REPLY_AND_TASKS_PROMPT.format(email_text=email_text[:8000])
        raw = self._post_completion(prompt, model=self.reply_model or self.model)
        out = self._extract_json(raw)
        tasks = out.get("tasks") or []
        if not isinstance(tasks, list):
            tasks = []
        return {
            "reply_subject": str(out.get("reply_subject") or "Re: (no subject)").strip(),
            "reply_body": str(out.get("reply_body") or "").strip(),
            "tasks": [{"title": str(t.get("title", "")), "due_date": str(t.get("due_date", "") or "")} for t in tasks],
        }

    def summarize_digest(self, emails_text: str, tasks_text: str) -> dict[str, Any]:
        """Returns { email_summaries: [{ subject, summary }], task_summaries: [{ title, summary, due_date }] }."""
        digest_model = self.digest_model or self.model
        prompt = DIGEST_SUMMARY_PROMPT.format(
            emails_text=emails_text[:6000],
            tasks_text=tasks_text[:4000],
        )
        raw = self._post_completion(prompt, model=digest_model)
        out = self._extract_json(raw)
        return {
            "email_summaries": out.get("email_summaries") or [],
            "task_summaries": out.get("task_summaries") or [],
        }

    def close(self) -> None:
        self._client.close()

    def __enter__(self) -> "OllamaClient":
        return self

    def __exit__(self, *args: Any) -> None:
        self.close()
