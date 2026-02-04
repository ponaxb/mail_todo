"""
Any.do API client: create tasks from action items.
Supports either API key (Bearer) or OAuth 2.0 (get_access_token callable).
"""
from typing import Any, Callable

import httpx
from loguru import logger


class AnyDoClient:
    """Client for Any.do API (create tasks). Use api_key or get_access_token, not both."""

    def __init__(
        self,
        api_url: str,
        api_key: str = "",
        get_access_token: Callable[[], str | None] | None = None,
    ):
        self.api_url = api_url.rstrip("/")
        self.api_key = api_key or ""
        self._get_access_token = get_access_token
        self._client = httpx.Client(timeout=30.0)

    def _get_bearer_token(self) -> str | None:
        """Return Bearer token: from OAuth or static API key."""
        if self._get_access_token:
            return self._get_access_token()
        if self.api_key:
            return self.api_key
        return None

    @property
    def is_configured(self) -> bool:
        """True if we have a way to authenticate (API key or OAuth token provider)."""
        if self._get_access_token:
            return self._get_bearer_token() is not None
        return bool(self.api_key)

    def _headers(self) -> dict[str, str]:
        token = self._get_bearer_token()
        if not token:
            return {"Content-Type": "application/json"}
        return {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }

    def create_task(
        self,
        title: str,
        description: str | None = None,
        due_date: str | None = None,
        priority: int | None = None,
    ) -> dict | None:
        """
        Create a task. due_date: ISO date string. priority: 1–3 (1 high).
        Returns created task dict or None on failure.
        """
        if not self._get_bearer_token():
            logger.warning("Any.do: no API key or OAuth token. Visit /anydo/auth to connect.")
            return None
        payload: dict[str, Any] = {"title": title}
        if description:
            payload["notes"] = description
        if due_date:
            payload["dueDate"] = due_date
        if priority is not None:
            payload["priority"] = priority
        try:
            resp = self._client.post(
                f"{self.api_url}/me/tasks",
                json=payload,
                headers=self._headers(),
            )
            resp.raise_for_status()
            return resp.json()
        except httpx.HTTPError as e:
            logger.warning("Any.do create task failed: {}", e)
            return None

    def create_tasks_from_actions(
        self,
        action_items: list[str],
        email_context: str | None = None,
        due_date: str | None = None,
    ) -> list[dict]:
        """Create one task per action item; optional email_context in description."""
        created = []
        for item in action_items:
            title = item.strip()
            if not title:
                continue
            desc = email_context if email_context else None
            task = self.create_task(title=title, description=desc, due_date=due_date)
            if task:
                created.append(task)
        return created

    def close(self) -> None:
        self._client.close()

    def __enter__(self) -> "AnyDoClient":
        return self

    def __exit__(self, *args: Any) -> None:
        self.close()
