"""
APScheduler: poll inbox at interval, run daily summaries at configured times.
"""
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.interval import IntervalTrigger
from loguru import logger

from .digest_summary import run_combined_digest, run_digest_summary
from .email_processor import process_inbox
from .summary_generator import DailyStats


def _parse_time(t: str) -> tuple[int, int]:
    """Parse 'HH:MM' or 'H:MM' to (hour, minute)."""
    parts = t.strip().split(":")
    h = int(parts[0]) if parts else 0
    m = int(parts[1]) if len(parts) > 1 else 0
    return h, m


def _parse_summary_days(agent: dict) -> str | None:
    """
    Parse agent.summary_days into CronTrigger day_of_week (e.g. 'mon-fri', '0,1,2,3,4', or None for every day).
    Values: "all" or empty → None; "weekdays" → "mon-fri"; "weekends" → "sat,sun";
    list of 0-6 or "mon"-"sun" → comma-separated.
    """
    raw = agent.get("summary_days")
    if raw is None:
        return None
    if isinstance(raw, str):
        s = raw.strip().lower()
        if not s or s == "all":
            return None
        if s == "weekdays":
            return "mon-fri"
        if s == "weekends":
            return "sat,sun"
        # Single day name
        if s in ("mon", "tue", "wed", "thu", "fri", "sat", "sun"):
            return s
        return None
    if isinstance(raw, list):
        if not raw:
            return None
        parts = []
        for x in raw:
            if isinstance(x, int) and 0 <= x <= 6:
                parts.append(str(x))
            elif isinstance(x, str):
                day = x.strip().lower()
                if day in ("mon", "tue", "wed", "thu", "fri", "sat", "sun"):
                    parts.append(day)
        if not parts:
            return None
        return ",".join(parts)
    return None


def setup_scheduler(
    config: dict,
    outlook_accounts: list[dict],
    ollama_client: Any,
    get_stats: Any,
    set_stats: Any,
) -> BackgroundScheduler:
    """
    Create and start scheduler: interval poll + cron for summaries.
    outlook_accounts: list of {"name": str, "outlook": OutlookClient, "todo_client": MicrosoftTodoClient}.
    """
    agent = config.get("agent", {})
    poll_interval = agent.get("poll_interval_seconds", 300)
    summary_times = agent.get("summary_times", ["12:00", "17:00"])
    summary_days = _parse_summary_days(agent)
    timezone = agent.get("timezone", "UTC")

    scheduler = BackgroundScheduler(timezone=timezone)

    def run_poll() -> None:
        started_at = datetime.now()
        try:
            logger.info("Polling inbox...")
            stats = get_stats()
            total_new = 0
            total_errors = 0
            all_error_messages: list[str] = []
            for acc in outlook_accounts:
                name, outlook, todo_client = acc["name"], acc["outlook"], acc["todo_client"]
                try:
                    diag = outlook.get_auth_diagnostics()
                    has_token = diag.get("has_access_token_in_memory") or (
                        diag.get("cache_file_exists") and diag.get("cache_has_refresh_token")
                    )
                    if not has_token:
                        logger.debug("Skipping account '{}': no token; visit /auth?account={}", name, name)
                        continue
                    new_stats = process_inbox(
                        outlook,
                        ollama_client,
                        todo_client,
                        config,
                        stats=stats,
                        account_label=acc.get("name"),
                    )
                    set_stats(new_stats)
                    stats = new_stats
                    total_new += new_stats.messages_this_run
                    total_errors += new_stats.error_count
                    all_error_messages.extend(getattr(new_stats, "error_messages", []))
                except Exception as e:
                    if "No valid token" in str(e):
                        logger.debug("Skipping account '{}': no token; visit /auth?account={}", name, name)
                    else:
                        logger.exception("Poll failed for account '{}': {}", name, e)
                        total_errors += 1
                        all_error_messages.append(f"Account '{name}': {e!s}")
            stats.messages_this_run = total_new
            set_stats(stats)
            err_detail = "; ".join(all_error_messages[-5:]) if all_error_messages else ""
            logger.info(
                "Poll done: {} new email_responses this run ({} total), {} errors{}",
                total_new,
                stats.processed_count,
                total_errors,
                f" — {err_detail}" if err_detail else "",
            )
            # If this run took longer than the poll interval, a trigger was likely skipped (max_instances=1).
            # Run one catch-up poll in a few seconds so we don't miss a cycle.
            elapsed = (datetime.now() - started_at).total_seconds()
            if elapsed >= poll_interval and scheduler.running:
                run_date = datetime.now() + timedelta(seconds=3)
                scheduler.add_job(
                    run_poll,
                    "date",
                    run_date=run_date,
                    id="poll_catchup",
                    replace_existing=True,
                    max_instances=1,
                )
                logger.debug("Poll took {:.0f}s (>= {}s); scheduled catch-up run in 3s", elapsed, poll_interval)
        except Exception as e:
            logger.exception("Poll job failed: {}", e)

    def run_summary(summary_time: str) -> None:
        try:
            if len(outlook_accounts) > 1:
                # One digest email with one section per account
                run_combined_digest(outlook_accounts, ollama_client, config, summary_time)
            else:
                # Single account: one digest email
                acc = outlook_accounts[0]
                diag = acc["outlook"].get_auth_diagnostics()
                has_token = diag.get("has_access_token_in_memory") or (
                    diag.get("cache_file_exists") and diag.get("cache_has_refresh_token")
                )
                if has_token:
                    run_digest_summary(acc["outlook"], ollama_client, config, summary_time)
                else:
                    logger.debug("Skipping summary: no token")
        except Exception as e:
            logger.exception("Summary job failed: {}", e)

    scheduler.add_job(
        run_poll,
        IntervalTrigger(seconds=poll_interval),
        id="poll_inbox",
        replace_existing=True,
        next_run_time=datetime.now(),
        max_instances=1,
        coalesce=True,
    )

    for t in summary_times:
        h, m = _parse_time(t)
        job_kw: dict[str, Any] = {
            "hour": h,
            "minute": m,
            "id": f"summary_{t.replace(':', '_')}",
            "replace_existing": True,
        }
        if summary_days is not None:
            job_kw["day_of_week"] = summary_days
        scheduler.add_job(
            lambda st=t: run_summary(st),
            "cron",
            **job_kw,
        )

    scheduler.start()
    days_info = f" on days {summary_days}" if summary_days else ""
    logger.info(
        "Scheduler started: poll every {}s, summaries at {}{}",
        poll_interval,
        summary_times,
        days_info,
    )
    return scheduler
