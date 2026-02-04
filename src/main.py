"""
Email Agent entry point: load config, OAuth callback server, scheduler, health endpoint.
"""
import os
from datetime import datetime
from pathlib import Path
from typing import Any

from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from loguru import logger
from uvicorn import Config, Server

from .config import get_config
from .digest_summary import accept_response, create_draft_only, create_task_only, run_combined_digest, run_digest_summary
from .email_processor import process_inbox
from .summary_generator import DailyStats
from .outlook_client import OutlookClient
from .ollama_client import OllamaClient
from .todo_client import MicrosoftTodoClient
from .anydo_client import AnyDoClient
from .anydo_oauth import AnyDoOAuth
from .scheduler import setup_scheduler
from .responses_db import (
    get_pending_responses,
    get_stats as get_db_stats,
    get_email_response,
    get_response_task,
    skip_response,
    delete_email_response,
    delete_response_task,
    update_task_due,
)

# Global state for OAuth token cache path and scheduler
_config: dict | None = None
_outlook: OutlookClient | None = None
_todo_client: MicrosoftTodoClient | None = None
_outlook_accounts: list[dict] = []  # [{"name": str, "outlook": OutlookClient, "todo_client": MicrosoftTodoClient}, ...]
_ollama: OllamaClient | None = None
_anydo: AnyDoClient | None = None
_anydo_oauth: AnyDoOAuth | None = None
_scheduler: Any = None
_daily_stats = DailyStats()


def _get_stats() -> DailyStats:
    return _daily_stats


def _set_stats(stats: DailyStats) -> None:
    global _daily_stats
    _daily_stats = stats


def _outlook_todo_for_account_email(account_email: str) -> tuple[OutlookClient | None, MicrosoftTodoClient | None]:
    """Return (outlook, todo_client) for the given account_email (mailbox address). Used when accepting/draft/task for a response from multi-account."""
    if not account_email or not _outlook_accounts:
        return _outlook, _todo_client
    if len(_outlook_accounts) == 1:
        return _outlook_accounts[0]["outlook"], _outlook_accounts[0]["todo_client"]
    email_lower = account_email.strip().lower()
    for acc in _outlook_accounts:
        try:
            me = acc["outlook"].get_me()
            mail = (me.get("mail") or me.get("userPrincipalName") or "").strip().lower()
            if mail == email_lower:
                return acc["outlook"], acc["todo_client"]
        except Exception:
            continue
    return _outlook, _todo_client


def _is_outlook_placeholder(val: str, *, allow_short_tenant: bool = False) -> bool:
    """Treat empty or common placeholder values as 'not configured' so app can start without Outlook."""
    if not val or not isinstance(val, str):
        return True
    v = val.strip().lower()
    if v in ("x", "your-tenant-id", "your-client-id", "your-client-secret", "your-tenant-id-here"):
        return True
    # Valid short tenant values for Azure AD (multi-tenant / personal accounts)
    if allow_short_tenant and v in ("common", "organizations", "consumers"):
        return False
    # Tenant IDs are usually GUIDs (36 chars); client_id/secret are long. Very short = likely placeholder.
    if len(v) < 10:
        return True
    return False


def _ensure_clients() -> None:
    global _config, _outlook, _ollama, _todo_client, _outlook_accounts, _anydo, _anydo_oauth
    if _config is not None:
        return
    _config = get_config()
    base = Path(__file__).resolve().parent.parent
    data_dir = base / "data"
    data_dir.mkdir(parents=True, exist_ok=True)

    outlook_cfg = _config.get("outlook", {})
    tenant_id = (outlook_cfg.get("tenant_id") or "").strip()
    client_id = (outlook_cfg.get("client_id") or "").strip()
    client_secret = (outlook_cfg.get("client_secret") or "").strip()
    outlook_configured = not (
        _is_outlook_placeholder(tenant_id, allow_short_tenant=True)
        or _is_outlook_placeholder(client_id)
        or _is_outlook_placeholder(client_secret)
    )

    if not outlook_configured:
        _outlook = None
        _todo_client = None
        _outlook_accounts = []
        t_set = bool((outlook_cfg.get("tenant_id") or "").strip())
        c_set = bool((outlook_cfg.get("client_id") or "").strip())
        s_set = bool((outlook_cfg.get("client_secret") or "").strip())
        t_ph = _is_outlook_placeholder(tenant_id, allow_short_tenant=True)
        c_ph = _is_outlook_placeholder(client_id)
        s_ph = _is_outlook_placeholder(client_secret)
        logger.info(
            "Outlook not configured (missing or placeholder credentials). "
            "Set MICROSOFT_TENANT_ID, MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET to enable. "
            "Current: tenant_id=%s%s, client_id=%s%s, client_secret=%s%s",
            "set" if t_set else "missing",
            "(placeholder)" if t_set and t_ph else "",
            "set" if c_set else "missing",
            "(placeholder)" if c_set and c_ph else "",
            "set" if s_set else "missing",
            "(placeholder)" if s_set and s_ph else "",
        )
    else:
        agent_cfg = _config.get("agent", {})
        accounts_cfg = agent_cfg.get("accounts")
        if isinstance(accounts_cfg, list) and len(accounts_cfg) > 0:
            # Multi-account: one Outlook + Todo client per account (same app credentials, different token file)
            _outlook_accounts = []
            for i, acct in enumerate(accounts_cfg):
                if isinstance(acct, dict):
                    name = (acct.get("name") or f"account_{i}").strip() or f"account_{i}"
                    token_file = acct.get("token_file") or f"outlook_tokens_{name}.json"
                else:
                    name = str(acct).strip() or f"account_{i}"
                    token_file = f"outlook_tokens_{name}.json"
                token_path = data_dir / token_file if not Path(token_file).is_absolute() else Path(token_file)
                outlook = OutlookClient(
                    tenant_id=tenant_id,
                    client_id=client_id,
                    client_secret=client_secret,
                    redirect_uri=outlook_cfg.get("redirect_uri", ""),
                    scopes=outlook_cfg.get("scopes"),
                    token_cache_path=token_path,
                )
                todo_client = MicrosoftTodoClient(outlook, list_name=agent_cfg.get("todo_list_name", ""))
                _outlook_accounts.append({"name": name, "outlook": outlook, "todo_client": todo_client})
            _outlook = _outlook_accounts[0]["outlook"]
            _todo_client = _outlook_accounts[0]["todo_client"]
        else:
            # Single-account (backward compatible)
            token_cache = data_dir / "outlook_tokens.json"
            _outlook = OutlookClient(
                tenant_id=tenant_id,
                client_id=client_id,
                client_secret=client_secret,
                redirect_uri=outlook_cfg.get("redirect_uri", ""),
                scopes=outlook_cfg.get("scopes"),
                token_cache_path=token_cache,
            )
            _todo_client = MicrosoftTodoClient(_outlook, list_name=agent_cfg.get("todo_list_name", ""))
            _outlook_accounts = [{"name": "default", "outlook": _outlook, "todo_client": _todo_client}]

    ollama_cfg = _config.get("ollama", {})
    _ollama = OllamaClient(
        api_url=ollama_cfg.get("api_url", "http://localhost:11434"),
        model=ollama_cfg.get("model", "llama2"),
        temperature=ollama_cfg.get("temperature", 0.7),
        api_key=ollama_cfg.get("api_key") or None,
        think=ollama_cfg.get("think"),
        triage_model=ollama_cfg.get("triage_model") or None,
        reply_model=ollama_cfg.get("reply_model") or None,
        digest_model=ollama_cfg.get("digest_model") or None,
    )

    anydo_cfg = _config.get("anydo", {})
    anydo_oauth_cfg = anydo_cfg.get("oauth") or {}
    api_key = anydo_cfg.get("api_key", "")
    oauth_client_id = anydo_oauth_cfg.get("client_id", "")
    oauth_client_secret = anydo_oauth_cfg.get("client_secret", "")
    oauth_redirect_uri = anydo_oauth_cfg.get("redirect_uri", "")

    if oauth_client_id and oauth_client_secret and oauth_redirect_uri:
        _anydo_oauth = AnyDoOAuth(
            client_id=oauth_client_id,
            client_secret=oauth_client_secret,
            redirect_uri=oauth_redirect_uri,
            token_cache_path=data_dir / "anydo_tokens.json",
        )
        _anydo = AnyDoClient(
            api_url=anydo_cfg.get("api_url", ""),
            api_key="",
            get_access_token=_anydo_oauth.get_valid_access_token,
        )
    else:
        _anydo_oauth = None
        _anydo = AnyDoClient(
            api_url=anydo_cfg.get("api_url", ""),
            api_key=api_key,
        )


def _start_scheduler() -> None:
    global _scheduler
    if _scheduler is not None:
        return
    _ensure_clients()
    _scheduler = setup_scheduler(
        _config,
        _outlook_accounts,
        _ollama,
        get_stats=_get_stats,
        set_stats=_set_stats,
    )


# Logging from config
def _configure_logging() -> None:
    cfg = get_config()
    log_cfg = cfg.get("logging", {})
    level = log_cfg.get("level", "INFO")
    log_file = log_cfg.get("file", "logs/email_agent.log")
    rotation = log_cfg.get("rotation", "1 day")
    retention = log_cfg.get("retention", "7 days")
    base = Path(__file__).resolve().parent.parent
    log_path = base / log_file
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logger.add(
        str(log_path),
        level=level,
        rotation=rotation,
        retention=retention,
    )


app = FastAPI(title="Email Agent", description="Outlook + Ollama + Microsoft To Do")


@app.on_event("startup")
def startup() -> None:
    _configure_logging()
    _ensure_clients()
    try:
        _start_scheduler()
    except ValueError as e:
        if "No valid token" in str(e):
            logger.warning(
                "OAuth not completed. Visit /auth to get login URL, then /auth/callback?code=... after login."
            )
        else:
            raise


@app.get("/health")
def health() -> dict:
    """Health check for Docker and load balancers."""
    return {"status": "ok", "service": "email-agent"}


# Default sample for Ollama test (no Outlook needed)
_OLLAMA_TEST_SAMPLE = """From: boss@company.com
Subject: Action needed

Please review the attached document and send feedback by Friday. Also book the meeting room for next week."""


@app.get("/api/test-ollama")
@app.post("/api/test-ollama")
async def test_ollama(request: Request) -> dict:
    """Test Ollama: triage + reply_and_tasks on sample or provided email text. GET = default sample; POST body = { \"email_text\": \"...\" }."""
    _ensure_clients()
    if _ollama is None:
        return {"error": "Ollama client not initialized"}
    email_text = _OLLAMA_TEST_SAMPLE
    if request.method == "POST" and request.headers.get("content-type", "").startswith("application/json"):
        try:
            body = await request.json()
            if body.get("email_text"):
                email_text = body["email_text"]
        except Exception:
            pass
    try:
        triage = _ollama.triage_email(email_text[:4000])
        reply_and_tasks = None
        if triage.get("requires_action"):
            reply_and_tasks = _ollama.reply_and_tasks(email_text[:8000])
        return {"triage": triage, "reply_and_tasks": reply_and_tasks}
    except Exception as e:
        logger.exception("Ollama test failed")
        return {"error": str(e), "triage": None, "reply_and_tasks": None}


def _outlook_env_check() -> dict:
    """Return whether MICROSOFT_* env vars are set (no values). Use to debug 'Outlook not configured'."""
    t = (os.environ.get("MICROSOFT_TENANT_ID") or "").strip()
    c = (os.environ.get("MICROSOFT_CLIENT_ID") or "").strip()
    s = (os.environ.get("MICROSOFT_CLIENT_SECRET") or "").strip()
    return {
        "MICROSOFT_TENANT_ID_set": bool(t),
        "MICROSOFT_CLIENT_ID_set": bool(c),
        "MICROSOFT_CLIENT_SECRET_set": bool(s),
        "hint_docker": "If using Docker, run with: docker run --env-file .env ... or use docker-compose (loads .env from project root).",
    }


@app.get("/auth/env-check")
def auth_env_check() -> dict:
    """
    Check if MICROSOFT_* env vars reach the app (no secrets returned).
    Use this to debug 'Outlook not configured' when you have set .env or env vars.
    """
    return _outlook_env_check()


@app.get("/auth/status")
def auth_status(test: bool = False) -> dict:
    """
    Auth diagnostics: token in memory, cache has refresh_token, last 401 from Graph.
    Use ?test=1 to validate the token against Graph (adds token_valid and token_error).
    """
    _ensure_clients()
    if not _outlook:
        out = {"error": "Outlook not configured", "message": "Set MICROSOFT_TENANT_ID, MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET."}
        out.update(_outlook_env_check())
        return out
    out = dict(_outlook.get_auth_diagnostics())
    if test:
        valid, err = _outlook.test_token()
        out["token_valid"] = valid
        if err:
            out["token_error"] = err
    return out


def _list_mail_folders() -> dict:
    """List Outlook mail folder display names and ids."""
    _ensure_clients()
    if not _outlook:
        return {"error": "Outlook not configured", "folders": []}
    try:
        folders = _outlook.list_folders()
        return {
            "folders": [{"displayName": f.get("displayName"), "id": f.get("id")} for f in folders],
            "hint": "Set agent.prioritized_folder in config to one of the displayName values (exact match, case-insensitive).",
        }
    except Exception as e:
        return {"error": str(e), "folders": []}


@app.get("/folders")
@app.get("/api/folders")
def list_mail_folders() -> dict:
    """List Outlook mail folder display names and ids. Use the exact displayName in config agent.prioritized_folder."""
    return _list_mail_folders()


@app.get("/auth")
def auth_url(account: str | None = None) -> dict:
    """Return OAuth URL to authorize Outlook. Use ?account=name for multi-account. User visits URL, then /auth/callback?code=...&state=..."""
    _ensure_clients()
    if not _outlook_accounts:
        return {"error": "Outlook not configured", "message": "Set MICROSOFT_TENANT_ID, MICROSOFT_CLIENT_ID, MICROSOFT_CLIENT_SECRET."}
    if len(_outlook_accounts) > 1:
        if not account:
            names = [a["name"] for a in _outlook_accounts]
            return {
                "accounts": names,
                "message": "Specify account: GET /auth?account=<name>. Then visit auth_url and sign in; callback will use state to store token for that account.",
                "example": f"GET /auth?account={names[0]}",
            }
        entry = next((a for a in _outlook_accounts if a["name"] == account), None)
        if not entry:
            return {"error": f"Unknown account: {account}", "accounts": [a["name"] for a in _outlook_accounts]}
        url = entry["outlook"].get_auth_url(state=account)
        return {"auth_url": url, "account": account, "message": f"Visit auth_url and sign in with the mailbox for '{account}'. Callback will store token for this account."}
    # Single account
    url = _outlook.get_auth_url(state="default")
    return {"auth_url": url, "message": "Visit auth_url in browser, then call /auth/callback?code=...&state=..."}


@app.get("/auth/accounts")
def auth_accounts_status(test: bool = False) -> dict:
    """
    List configured accounts and whether each has a token (for multi-account setup).
    Use ?test=1 to validate each token against Graph (GET /me); adds token_valid and token_error per account.
    """
    _ensure_clients()
    if not _outlook_accounts:
        return {"accounts": [], "message": "Outlook not configured."}
    out = []
    for a in _outlook_accounts:
        diag = a["outlook"].get_auth_diagnostics()
        has_token = diag.get("has_access_token_in_memory") or diag.get("cache_has_refresh_token")
        entry = {
            "name": a["name"],
            "has_token": has_token,
            "cache_file_exists": diag.get("cache_file_exists"),
        }
        if test and has_token:
            valid, err = a["outlook"].test_token()
            entry["token_valid"] = valid
            if err:
                entry["token_error"] = err
        out.append(entry)
    return {"accounts": out}


@app.get("/auth/callback")
async def auth_callback(request: Request) -> dict:
    """Exchange ?code=...&state=... for tokens. State is account name in multi-account mode. Code is single-use."""
    code = request.query_params.get("code")
    state = (request.query_params.get("state") or "").strip() or "default"
    if not code:
        return {"error": "Missing code. Use ?code=... from redirect (and state=account name if multi-account)."}
    _ensure_clients()
    if not _outlook_accounts:
        return {"error": "Outlook not configured", "accounts": []}
    entry = next((a for a in _outlook_accounts if a["name"] == state), None)
    if not entry:
        return {"error": f"Unknown account state: {state}", "accounts": [a["name"] for a in _outlook_accounts]}
    outlook = entry["outlook"]
    try:
        result = outlook.acquire_token_by_code(code)
    except Exception as e:
        logger.warning("Token exchange exception: {}", e)
        return {"error": "Failed to acquire token", "detail": str(e)}
    if not result or "access_token" not in result:
        msg = "Failed to acquire token"
        if result and isinstance(result, dict):
            detail = result.get("error_description") or result.get("error")
            if detail:
                msg = str(detail)
        return {
            "error": "Failed to acquire token",
            "detail": msg,
            "hint": "Authorization codes are single-use. Visit /auth?account=" + state + " and sign in again.",
        }
    _start_scheduler()
    return {"status": "ok", "account": state, "message": "Authenticated. Scheduler will poll this account."}


@app.get("/anydo/auth")
def anydo_auth_url() -> dict:
    """Return OAuth URL to connect Any.do. Visit in browser, then you'll be redirected to /anydo/callback?code=..."""
    _ensure_clients()
    if _anydo_oauth is None:
        return {
            "error": "Any.do OAuth not configured",
            "message": "Set ANYDO_CLIENT_ID, ANYDO_CLIENT_SECRET and redirect_uri in config (see README).",
        }
    url = _anydo_oauth.get_auth_url()
    return {"auth_url": url, "message": "Visit auth_url in browser, then open /anydo/callback?code=... from the redirect."}


def _db_path() -> Path:
    base = Path(__file__).resolve().parent.parent
    agent = _config.get("agent", {})
    _db_path_str = agent.get("db_path", "data/email_agent.db")
    return (base / _db_path_str) if not Path(_db_path_str).is_absolute() else Path(_db_path_str)


def _timezone() -> str:
    return _config.get("agent", {}).get("timezone", "Europe/Paris")


def _today_start_iso() -> str:
    """Start of today in agent timezone, ISO string for DB filter (this summary period)."""
    from datetime import datetime
    from zoneinfo import ZoneInfo
    tz_name = _timezone()
    try:
        tz = ZoneInfo(tz_name)
    except Exception:
        tz = ZoneInfo("Europe/Paris")
    now = datetime.now(tz)
    start = now.replace(hour=0, minute=0, second=0, microsecond=0)
    return start.isoformat()


@app.post("/accept/{response_id}")
def accept_email_response(response_id: int) -> dict:
    """Accept a processed email response: create Outlook draft and Microsoft To Do tasks, set status=accepted."""
    _ensure_clients()
    row = get_email_response(_db_path(), response_id)
    if not row:
        return {"error": "Response not found"}
    outlook, todo_client = _outlook_todo_for_account_email(row.get("account_email") or "")
    if not outlook or not todo_client:
        return {"error": "Outlook not configured", "message": "Set MICROSOFT_* env and complete /auth."}
    result = accept_response(outlook, todo_client, _db_path(), response_id, timezone=_timezone())
    return result


# ---- UI API ----

def _account_label_for_email(account_email: str) -> str:
    """Resolve display name for account_email from _outlook_accounts (get_me)."""
    if not account_email or len(_outlook_accounts) <= 1:
        return account_email or ""
    email_lower = account_email.strip().lower()
    for acc in _outlook_accounts:
        try:
            me = acc["outlook"].get_me()
            mail = (me.get("mail") or me.get("userPrincipalName") or "").strip().lower()
            if mail == email_lower:
                return acc.get("name") or account_email
        except Exception:
            continue
    return account_email


def _account_emails_in_config_order() -> list[str]:
    """Return account emails in the order they appear in config (outlook_accounts)."""
    order: list[str] = []
    for acc in _outlook_accounts:
        try:
            me = acc["outlook"].get_me()
            mail = (me.get("mail") or me.get("userPrincipalName") or "").strip().lower()
            if mail:
                order.append(mail)
        except Exception:
            pass
    return order


@app.get("/api/pending")
def api_pending() -> dict:
    """List all email responses and tasks not yet handled (status=processed), grouped by account. Includes all-time stats."""
    _ensure_clients()
    items = get_pending_responses(_db_path())
    stats = get_db_stats(_db_path())
    # Group by account_email for one section per account (summary page)
    by_account: dict[str, list[dict]] = {}
    for r in items:
        acc = (r.get("account_email") or "").strip() or "_unknown"
        tasks = [
            {"id": t["id"], "task_title": t.get("task_title"), "due_date": t.get("due_date"), "due_time": (t.get("due_time") or "09:00").strip(), "status": t.get("status")}
            for t in r.get("tasks", [])
        ]
        out_item = {
            "id": r["id"],
            "account_email": r.get("account_email"),
            "message_id": r.get("message_id"),
            "subject": r.get("subject"),
            "sender": r.get("sender"),
            "received_at": r.get("received_at"),
            "proposed_subject": r.get("proposed_subject"),
            "proposed_body": r.get("proposed_body"),
            "status": r.get("status"),
            "tasks": tasks,
        }
        by_account.setdefault(acc, []).append(out_item)
    config_order = _account_emails_in_config_order()
    order = [e for e in config_order if e in by_account]
    order += sorted([k for k in by_account if k not in config_order], key=lambda x: (x == "_unknown", x.lower()))
    accounts_list = [
        {
            "account_email": acc_key if acc_key != "_unknown" else None,
            "account_label": _account_label_for_email(acc_key) if acc_key != "_unknown" else "Other",
            "items": sorted(by_account[acc_key], key=lambda x: (x.get("received_at") or ""), reverse=True),
        }
        for acc_key in order
    ]
    return {"accounts": accounts_list, "items": [i for acc in accounts_list for i in acc["items"]], "stats": stats}


@app.get("/api/stats")
def api_stats() -> dict:
    """Return all-time counts: mails_processed, mails_skipped (for UI stats bar)."""
    _ensure_clients()
    return get_db_stats(_db_path())


@app.post("/api/digest/run")
@app.get("/api/digest/run")
def api_run_digest() -> dict:
    """Run the digest summary job manually. Multi-account: one email with one section per account; single: one email."""
    _ensure_clients()
    if _ollama is None:
        return {"error": "Ollama client not initialized"}
    if not _outlook_accounts:
        return {"error": "Outlook not configured", "message": "Set MICROSOFT_* env and complete /auth."}
    summary_time = datetime.utcnow().strftime("%Y-%m-%d %H:%M") + " (manual)"
    try:
        if len(_outlook_accounts) > 1:
            run_combined_digest(_outlook_accounts, _ollama, _config, summary_time)
        else:
            acc = _outlook_accounts[0]
            diag = acc["outlook"].get_auth_diagnostics()
            if not (diag.get("cache_file_exists") and diag.get("cache_has_refresh_token")):
                return {"error": "No token for account", "summary_time": summary_time}
            run_digest_summary(acc["outlook"], _ollama, _config, summary_time)
        return {"status": "ok", "summary_time": summary_time}
    except Exception as e:
        return {"error": str(e), "summary_time": summary_time}


@app.get("/api/messages/body")
def api_message_body(message_id: str, account_email: str | None = None) -> dict:
    """Get original email body from Outlook (by message id). Query: ?message_id=... Optional: ?account_email=... for multi-account."""
    _ensure_clients()
    outlook, _ = _outlook_todo_for_account_email(account_email or "")
    if not outlook:
        return {"error": "No Outlook client", "body": ""}
    try:
        body = outlook.get_message_body(message_id)
        return {"body": body or ""}
    except Exception as e:
        return {"error": str(e), "body": ""}


@app.get("/api/responses/{response_id}/open-link")
def api_response_open_link(response_id: int) -> dict:
    """
    Get links to open the original email (or draft if accepted) in Outlook app or web. Read-only; does not create draft or skip.
    Returns *_web_link (browser) and *_app_link (ms-outlook:// for desktop/mobile app).
    """
    _ensure_clients()
    row = get_email_response(_db_path(), response_id)
    if not row:
        return {"error": "Response not found"}
    outlook, _ = _outlook_todo_for_account_email(row.get("account_email") or "")
    if not outlook:
        return {"error": "No Outlook client for this account"}
    out = {}
    message_id = (row.get("message_id") or "").strip()
    if message_id:
        out["original_app_link"] = f"ms-outlook://emails/message/{message_id}"
        try:
            msg = outlook.get_message(message_id)
            web_link = (msg.get("webLink") or "").strip()
            if web_link:
                out["original_web_link"] = web_link
        except Exception as e:
            out["error"] = str(e)
    if row.get("status") == "accepted" and row.get("draft_id"):
        draft_id = row["draft_id"]
        out["draft_app_link"] = f"ms-outlook://emails/message/{draft_id}"
        try:
            draft_msg = outlook.get_message(draft_id)
            draft_link = (draft_msg.get("webLink") or "").strip()
            if draft_link:
                out["draft_web_link"] = draft_link
        except Exception:
            pass
    return out if out else {"error": "Could not get link"}


@app.post("/api/responses/{response_id}/draft")
def api_create_draft(response_id: int) -> dict:
    """Create Outlook draft only for this response; update DB."""
    _ensure_clients()
    row = get_email_response(_db_path(), response_id)
    if not row:
        return {"error": "Response not found"}
    outlook, _ = _outlook_todo_for_account_email(row.get("account_email") or "")
    if not outlook:
        return {"error": "Outlook not configured", "message": "Set MICROSOFT_* env and complete /auth."}
    return create_draft_only(outlook, _db_path(), response_id)


@app.post("/api/responses/{response_id}/skip")
def api_skip_response(response_id: int) -> dict:
    """Skip this email: record in skipped_emails (won't be re-processed), delete its tasks and response."""
    _ensure_clients()
    if not skip_response(_db_path(), response_id):
        return {"error": "Response not found"}
    return {"status": "ok"}


@app.delete("/api/responses/{response_id}")
def api_delete_response(response_id: int) -> dict:
    """Delete email_response (and orphan its tasks). Prefer POST .../skip to avoid re-processing."""
    _ensure_clients()
    row = get_email_response(_db_path(), response_id)
    if not row:
        return {"error": "Response not found"}
    delete_email_response(_db_path(), response_id)
    return {"status": "ok"}


@app.post("/api/tasks/{task_id}/create")
def api_create_task(task_id: int) -> dict:
    """Create one Microsoft To Do task from response_task; update DB."""
    _ensure_clients()
    row = get_response_task(_db_path(), task_id)
    if not row:
        return {"error": "Task not found"}
    _, todo_client = _outlook_todo_for_account_email(row.get("account_email") or "")
    if not todo_client:
        return {"error": "Outlook not configured", "message": "Set MICROSOFT_* env and complete /auth."}
    return create_task_only(todo_client, _db_path(), task_id, timezone=_timezone())


@app.patch("/api/tasks/{task_id}")
def api_update_task(task_id: int, due_date: str | None = None, due_time: str | None = None) -> dict:
    """Update response_task due_date and/or due_time (for UI edits)."""
    _ensure_clients()
    row = get_response_task(_db_path(), task_id)
    if not row:
        return {"error": "Task not found"}
    update_task_due(_db_path(), task_id, due_date=due_date, due_time=due_time)
    return {"status": "ok"}


@app.delete("/api/tasks/{task_id}")
def api_delete_task(task_id: int) -> dict:
    """Delete response_task row (proposed task only; does not delete from Microsoft To Do)."""
    _ensure_clients()
    row = get_response_task(_db_path(), task_id)
    if not row:
        return {"error": "Task not found"}
    delete_response_task(_db_path(), task_id)
    return {"status": "ok"}


@app.get("/", response_model=None)
def serve_ui():
    """Serve the pending-items UI (three columns: original email, proposed answer, proposed tasks)."""
    base = Path(__file__).resolve().parent.parent
    index = base / "static" / "index.html"
    if not index.exists():
        return HTMLResponse("<h1>UI not found</h1><p>Create static/index.html</p>", status_code=404)
    return FileResponse(index)


@app.get("/anydo/callback")
async def anydo_callback(request: Request) -> dict:
    """Exchange ?code=... for Any.do tokens and store them."""
    code = request.query_params.get("code")
    if not code:
        return {"error": "Missing code. Use ?code=... from the redirect URL after logging in to Any.do."}
    _ensure_clients()
    if _anydo_oauth is None:
        return {"error": "Any.do OAuth not configured"}
    result = _anydo_oauth.exchange_code(code)
    if not result or "access_token" not in result:
        return {"error": "Failed to exchange code for tokens"}
    return {"status": "ok", "message": "Any.do connected. Tasks from emails will be created in your Any.do account."}


def run() -> None:
    """Run uvicorn server (for CMD in Docker)."""
    host = os.environ.get("HOST", "0.0.0.0")
    port = int(os.environ.get("PORT", "8000"))
    config = Config(app, host=host, port=port, log_level="info")
    server = Server(config)
    server.run()


if __name__ == "__main__":
    run()
