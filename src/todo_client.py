"""
Microsoft To Do (Graph API): list task lists, create tasks.
Uses the same Outlook/Graph token (Tasks.ReadWrite scope).
"""
from datetime import datetime
from typing import Any

from loguru import logger

from .outlook_client import OutlookClient


def _parse_date(s: str) -> str | None:
    """Return ISO date string YYYY-MM-DD or None. If invalid, return None."""
    s = (s or "").strip()
    if not s:
        return None
    try:
        # Accept YYYY-MM-DD
        if len(s) >= 10:
            datetime.strptime(s[:10], "%Y-%m-%d")
            return s[:10]
    except ValueError:
        pass
    return None


def _parse_time(s: str) -> str:
    """Return HH:MM or HH:MM:SS from string; default 09:00."""
    s = (s or "").strip()
    if not s:
        return "09:00"
    # Accept 9, 09, 9:00, 09:00, 09:00:00
    parts = s.replace(".", ":").split(":")
    if len(parts) >= 2:
        try:
            h, m = int(parts[0]) % 24, int(parts[1]) % 60
            return f"{h:02d}:{m:02d}:00"
        except (ValueError, TypeError):
            pass
    elif len(parts) == 1 and parts[0].isdigit():
        try:
            h = int(parts[0]) % 24
            return f"{h:02d}:00:00"
        except (ValueError, TypeError):
            pass
    return "09:00:00"


class MicrosoftTodoClient:
    """Create tasks in Microsoft To Do via Graph API (same token as Outlook)."""

    def __init__(self, outlook: OutlookClient, list_name: str = ""):
        self._outlook = outlook
        self._list_name = (list_name or "").strip()
        self._list_id: str | None = None

    def _get_list_id(self) -> str | None:
        """Resolve task list by name or use default (first list)."""
        if self._list_id:
            return self._list_id
        try:
            data = self._outlook.graph_request("GET", "/me/todo/lists")
            lists = data.get("value", [])
            if not lists:
                logger.warning("No Microsoft To Do lists found")
                return None
            if self._list_name:
                for lst in lists:
                    if lst.get("displayName", "").strip().lower() == self._list_name.lower():
                        self._list_id = lst.get("id")
                        return self._list_id
            # Default: first list
            self._list_id = lists[0].get("id")
            return self._list_id
        except Exception as e:
            logger.warning("Failed to get To Do lists: {}", e)
            return None

    def create_task(
        self,
        title: str,
        due_date: str | None = None,
        due_time: str | None = None,
        timezone: str = "Europe/Paris",
    ) -> dict | None:
        """Create a task. due_date: YYYY-MM-DD; due_time: HH:MM or 09:00 (default 9 am). timezone: IANA e.g. Europe/Paris (CET). Returns task dict or None."""
        list_id = self._get_list_id()
        if not list_id:
            return None
        body: dict[str, Any] = {"title": title}
        if due_date:
            parsed_date = _parse_date(due_date)
            if parsed_date:
                time_str = _parse_time(due_time or "09:00")
                if len(time_str) == 5:
                    time_str = time_str + ":00"
                from zoneinfo import ZoneInfo
                from datetime import datetime as dt
                try:
                    tz = ZoneInfo(timezone)
                except Exception:
                    tz = ZoneInfo("Europe/Paris")
                try:
                    dt_naive = dt.strptime(f"{parsed_date} {time_str}", "%Y-%m-%d %H:%M:%S")
                    dt_local = dt_naive.replace(tzinfo=tz)
                    iso = dt_local.strftime("%Y-%m-%dT%H:%M:%S")
                    body["dueDateTime"] = {"dateTime": iso, "timeZone": timezone}
                except ValueError:
                    body["dueDateTime"] = {"dateTime": f"{parsed_date}T09:00:00", "timeZone": timezone}
        try:
            return self._outlook.graph_request(
                "POST",
                f"/me/todo/lists/{list_id}/tasks",
                json=body,
            )
        except Exception as e:
            logger.warning("To Do create task failed: {}", e)
            return None

    def create_tasks(self, tasks: list[dict], default_due_date: str | None = None) -> list[str]:
        """Create tasks from list of { title, due_date }. Returns list of created task IDs."""
        created_ids: list[str] = []
        for t in tasks:
            title = (t.get("title") or "").strip()
            if not title:
                continue
            due = t.get("due_date") or default_due_date
            task = self.create_task(title=title, due_date=due)
            if task and task.get("id"):
                created_ids.append(task["id"])
        return created_ids
