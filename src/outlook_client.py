"""
Microsoft Graph API wrapper for Outlook: read mail, send, drafts, move to folder.
Uses MSAL for OAuth2; tokens should be obtained via callback and stored securely.
Access tokens are refreshed proactively before expiry so you should not need to re-auth daily.
"""
import base64
import json
import os
import time
from pathlib import Path
from urllib.parse import urlencode
from typing import Any

# Refresh access token this many seconds before it expires (avoids 401s)
TOKEN_EXPIRY_BUFFER_SECONDS = 120


def _looks_like_jwt(token: str) -> bool:
    """True if token looks like a JWT (three base64 parts separated by dots)."""
    if not token or not isinstance(token, str):
        return False
    parts = token.strip().split(".")
    return len(parts) == 3 and all(len(p) > 0 for p in parts)


def _looks_like_valid_access_token(token: str) -> bool:
    """
    True if token is acceptable as a Bearer access token for Graph.
    - JWTs (three dots) are always valid.
    - Personal Microsoft accounts (outlook.com) get opaque access tokens (no dots, long base64).
    - Reject empty, very short, or values that look like a refresh token (e.g. M.C532_BAY...).
    """
    if not token or not isinstance(token, str):
        return False
    t = token.strip()
    if len(t) < 50:
        return False
    if _looks_like_jwt(t):
        return True
    # Opaque token (personal / MSA): long, no dots, not the refresh-token pattern
    if "." in t:
        return False
    if t.startswith("M.C532") or "M.C532" in t[:20]:
        return False
    return True

import httpx
import msal
from loguru import logger

# Graph API base
GRAPH_BASE = "https://graph.microsoft.com/v1.0"
# Graph expects this audience in the access token
GRAPH_AUDIENCE = "https://graph.microsoft.com"


def _decode_jwt_payload(token: str) -> dict | None:
    """Decode JWT payload (no verification) for diagnostics. Returns claims or None."""
    try:
        parts = token.split(".")
        if len(parts) != 3:
            return None
        payload_b64 = parts[1]
        padding = 4 - len(payload_b64) % 4
        if padding != 4:
            payload_b64 += "=" * padding
        raw = base64.urlsafe_b64decode(payload_b64)
        return json.loads(raw)
    except Exception:
        return None


class OutlookClient:
    """Client for Microsoft Graph Mail API with MSAL OAuth2."""

    def __init__(
        self,
        tenant_id: str,
        client_id: str,
        client_secret: str,
        redirect_uri: str,
        scopes: list[str] | None = None,
        token_cache_path: str | Path | None = None,
    ):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.redirect_uri = redirect_uri
        self.scopes = scopes or [
            "https://graph.microsoft.com/Mail.Read",
            "https://graph.microsoft.com/Mail.ReadWrite",
            "https://graph.microsoft.com/Mail.Send",
            "https://graph.microsoft.com/User.Read",
            "offline_access",
        ]
        self._token_cache_path = Path(token_cache_path) if token_cache_path else None
        # Use standard authority (MSAL appends /v2.0 for discovery). For v2.0 tokens (Graph
        # rejects v1.0 iss=sts.windows.net), set api.requestedAccessTokenVersion: 2 in Azure manifest.
        # Personal Microsoft accounts (outlook.com) may still receive v1.0 access tokens; use work/school account if possible.
        self._app = msal.ConfidentialClientApplication(
            client_id,
            authority=f"https://login.microsoftonline.com/{tenant_id}",
            client_credential=client_secret,
        )
        self._access_token: str | None = None
        self._last_401_message: str | None = None  # for diagnostics

    def get_auth_diagnostics(self) -> dict:
        """Return auth state for root-cause analysis (no secrets)."""
        cache = self._load_cache()
        return {
            "has_access_token_in_memory": self._access_token is not None,
            "cache_file_exists": self._token_cache_path is not None and self._token_cache_path.exists(),
            "cache_has_refresh_token": bool(cache and cache.get("refresh_token")),
            "last_401_message": self._last_401_message,
        }

    def test_token(self) -> tuple[bool, str]:
        """
        Call Graph GET /me to verify the token works. Returns (success, error_message).
        Use this to show 'token_valid' in the UI without waiting for a 401.
        """
        try:
            self.get_me()
            return True, ""
        except Exception as e:
            return False, str(e)

    def _load_cache(self) -> dict | None:
        if not self._token_cache_path or not self._token_cache_path.exists():
            return None
        try:
            with open(self._token_cache_path, encoding="utf-8") as f:
                data = json.load(f)
            if not data or not isinstance(data, dict):
                raise json.JSONDecodeError("empty or invalid", "", 0)
            return data
        except json.JSONDecodeError as e:
            logger.warning("Token cache invalid or empty ({}), removing", e)
            try:
                self._token_cache_path.unlink(missing_ok=True)
            except OSError:
                pass
            return None
        except Exception as e:
            logger.warning("Failed to load token cache: {}", e)
            return None

    def _save_cache(self, cache: dict) -> None:
        if not self._token_cache_path:
            return
        self._token_cache_path.parent.mkdir(parents=True, exist_ok=True)
        tmp = self._token_cache_path.with_suffix(self._token_cache_path.suffix + ".tmp")
        try:
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(cache, f, indent=2)
            os.replace(tmp, self._token_cache_path)
        except Exception as e:
            logger.warning("Failed to save token cache: {}", e)
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass

    def get_auth_url(self, state: str | None = None, prompt: str = "select_account") -> str:
        """Return URL for user to authorize (redirect to redirect_uri with ?code=...).
        prompt='select_account' forces Microsoft to show the account picker so the user can
        choose a different account (e.g. for multi-account setup) instead of reusing the current session."""
        return self._app.get_authorization_request_url(
            self.scopes,
            state=state or "",
            redirect_uri=self.redirect_uri,
            prompt=prompt,
        )

    def acquire_token_by_code(self, code: str) -> dict | None:
        """Exchange authorization code for tokens; cache and return result."""
        result = self._app.acquire_token_by_authorization_code(
            code,
            scopes=self.scopes,
            redirect_uri=self.redirect_uri,
        )
        if result and "access_token" in result:
            access_token = (result["access_token"] or "").strip()
            if _looks_like_valid_access_token(access_token):
                if self._token_cache_path:
                    self._save_cache(result)
                self._access_token = access_token
                logger.info("Token acquired; refresh_token in result: {}", "refresh_token" in result)
            else:
                logger.warning("Auth code exchange returned invalid access_token format; not using it.")
        return result

    def _is_token_expired_or_expiring_soon(self, token: str) -> bool:
        """True if token is expired or expires within TOKEN_EXPIRY_BUFFER_SECONDS."""
        if not _looks_like_jwt(token):
            return True
        claims = _decode_jwt_payload(token)
        if not claims or "exp" not in claims:
            return True
        exp = claims["exp"]
        try:
            exp_sec = int(exp)
        except (TypeError, ValueError):
            return True
        return exp_sec < (time.time() + TOKEN_EXPIRY_BUFFER_SECONDS)

    def _ensure_token(self) -> str:
        """Get valid access token (from memory if still valid, else refresh from cache). Accepts JWT or opaque (personal MSA) tokens."""
        if self._access_token and _looks_like_valid_access_token(self._access_token) and not self._is_token_expired_or_expiring_soon(self._access_token):
            return self._access_token
        self._access_token = None
        cache = self._load_cache()
        if cache and "refresh_token" in cache:
            result = self._app.acquire_token_by_refresh_token(
                cache["refresh_token"], self.scopes
            )
            if result and "access_token" in result:
                access_token = (result["access_token"] or "").strip()
                if not _looks_like_valid_access_token(access_token):
                    logger.warning(
                        "Refresh returned an invalid access_token (empty or wrong format). Re-authenticate at /auth."
                    )
                    raise ValueError(
                        "Refresh returned invalid token format. Re-authenticate at /auth (or /auth?account=<name>)."
                    )
                self._save_cache(result)
                self._access_token = access_token
                return self._access_token
        raise ValueError(
            "No valid token. Complete OAuth2 flow via get_auth_url() and acquire_token_by_code()."
        )

    def _headers(self) -> dict[str, str]:
        token = (self._ensure_token() or "").strip()
        return {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }

    def _request(
        self,
        method: str,
        path: str,
        *,
        _retried_401: bool = False,
        **kwargs: Any,
    ) -> dict | list:
        url = path if path.startswith("http") else f"{GRAPH_BASE}{path}"
        with httpx.Client(timeout=30.0) as client:
            resp = client.request(
                method,
                url,
                headers=self._headers(),
                **kwargs,
            )
            if resp.status_code == 401:
                # Log token claims and request/response for root-cause
                token_used = self._access_token
                logger.warning(
                    "Graph 401 – request: {} {}, Auth header len={}",
                    method,
                    url,
                    len(token_used or "") + 7,
                )
                if token_used:
                    claims = _decode_jwt_payload(token_used)
                    if claims:
                        aud = claims.get("aud") or claims.get("audience")
                        scp = claims.get("scp", "")
                        if isinstance(scp, list):
                            scp = " ".join(scp) if scp else ""
                        exp = claims.get("exp")
                        iss = claims.get("iss", "")
                        logger.warning(
                            "Graph 401 – token: aud={}, scp={}, iss={}, exp={}",
                            aud,
                            scp[:120] if scp else "(none)",
                            iss[:60] if iss else "(none)",
                            exp,
                        )
                        if str(aud) != GRAPH_AUDIENCE:
                            logger.error(
                                "Root cause: token audience is not Graph. In Azure Portal: App registration → API permissions → Add Microsoft Graph delegated (Mail.Read, Mail.ReadWrite, Mail.Send, User.Read, Tasks.ReadWrite) → Grant admin consent if needed, then re-auth at /auth."
                            )
                # Graph sometimes puts error details in response headers
                for h in ("WWW-Authenticate", "x-ms-diagnostics", "x-ms-request-id"):
                    v = resp.headers.get(h)
                    if v:
                        logger.warning("Graph 401 – header {}: {}", h, v[:300])
                self._access_token = None
                try:
                    body = resp.json() if resp.content else {}
                    err = body.get("error")
                    if isinstance(err, dict):
                        msg = err.get("message") or err.get("code") or ""
                    elif isinstance(err, str):
                        msg = err
                    else:
                        msg = body.get("error_description") or body.get("message") or ""
                    if not msg and resp.text:
                        msg = resp.text[:500]
                    if not msg:
                        auth_header = resp.headers.get("WWW-Authenticate", "")
                        msg = f"(no body) WWW-Authenticate: {auth_header[:200]}" if auth_header else "(empty 401 body)"
                    self._last_401_message = msg
                    logger.warning("Graph API 401: {}", self._last_401_message)
                    if "expired" in msg.lower():
                        logger.info(
                            "Token expired. Visit /auth (or /auth?account=<name> for each account) to sign in again."
                        )
                    elif "no dots" in msg.lower() or "not well formed" in msg.lower():
                        logger.info(
                            "Token was not a valid JWT. Visit /auth (or /auth?account=<name>) to sign in again."
                        )
                except Exception as e:
                    self._last_401_message = resp.text[:500] if resp.text else str(e)
                    logger.warning("Graph API 401 (parse failed): {}", self._last_401_message)
                # Retry once after refreshing from cache (handles race after re-auth or expired token)
                if not _retried_401:
                    try:
                        self._ensure_token()
                        logger.debug("Token refreshed after 401; retrying request.")
                        return self._request(
                            method, path, _retried_401=True, **kwargs
                        )
                    except ValueError as e:
                        logger.warning(
                            "Refresh failed after 401: {}. Re-authenticate at /auth (or /auth?account=<name>).",
                            e,
                        )
                raise ValueError("Token expired or invalid; re-authenticate.")
            resp.raise_for_status()
            if not resp.content:
                return {}
            return resp.json()

    def graph_request(self, method: str, path: str, **kwargs: Any) -> dict | list:
        """Make a request to Microsoft Graph (same token as Mail). Used by To Do etc."""
        return self._request(method, path, **kwargs)

    def get_me(self) -> dict:
        """Get current user (e.g. for email address)."""
        return self._request("GET", "/me")

    def list_messages(
        self,
        folder: str = "inbox",
        top: int = 20,
        filter_query: str | None = None,
        order_by: str | None = None,
    ) -> list[dict]:
        """List messages in folder (inbox or other). filter_query is OData filter (URL-encoded).
        If order_by is set (e.g. 'receivedDateTime desc'), $orderby is added. When using
        $orderby with $filter, Microsoft requires the orderby property to appear in the filter first."""
        params: dict[str, str | int] = {"$top": top}
        if filter_query:
            params["$filter"] = filter_query
        if order_by:
            params["$orderby"] = order_by
        path = f"/me/mailFolders/{folder}/messages?{urlencode(params)}"
        data = self._request("GET", path)
        return data.get("value", [])

    def get_message(self, message_id: str) -> dict:
        """Get single message by id."""
        return self._request("GET", f"/me/messages/{message_id}")

    def get_message_body(self, message_id: str) -> str:
        """Get message body as plain text."""
        msg = self.get_message(message_id)
        body = msg.get("body", {})
        if body.get("contentType") == "text":
            return body.get("content", "") or ""
        # HTML: strip tags for plain text (simple)
        import re
        html = body.get("content", "") or ""
        return re.sub(r"<[^>]+>", " ", html).strip()

    def create_draft(
        self,
        to_recipients: list[dict],
        subject: str,
        body: str,
        body_type: str = "Text",
        internet_message_id: str | None = None,
    ) -> dict:
        """Create a draft message. to_recipients: [{"emailAddress": {"address": "x@y.com"}}]."""
        payload = {
            "subject": subject,
            "body": {
                "contentType": body_type,
                "content": body,
            },
            "toRecipients": [
                {"emailAddress": {"address": r["emailAddress"]["address"]}}
                for r in to_recipients
            ],
        }
        if internet_message_id:
            payload["internetMessageId"] = internet_message_id
        return self._request("POST", "/me/messages", json=payload)

    def create_reply_draft(
        self,
        original_message_id: str,
        body: str,
        body_type: str = "Text",
    ) -> dict:
        """
        Create a draft reply linked to the original message (same thread in Outlook).
        Uses Graph createReply, PATCH body, then moves the draft into the original
        message's folder so Outlook shows it in the same conversation thread.
        See: createReply creates in Drafts by default; move to parentFolderId to thread.
        """
        original = self.get_message(original_message_id)
        parent_folder_id = (original.get("parentFolderId") or "").strip()

        draft = self._request(
            "POST",
            f"/me/messages/{original_message_id}/createReply",
            json={},
        )
        draft_id = draft.get("id")
        if not draft_id:
            return draft
        updated = self._request(
            "PATCH",
            f"/me/messages/{draft_id}",
            json={
                "body": {
                    "contentType": body_type,
                    "content": body,
                },
            },
        )
        draft = updated if updated else draft
        draft_id = draft.get("id")

        if parent_folder_id and draft_id:
            try:
                moved = self.move_message(draft_id, parent_folder_id)
                if moved and moved.get("id"):
                    return moved
            except Exception as e:
                logger.warning(
                    "Could not move reply draft to original folder (draft remains in Drafts): {}",
                    e,
                )
        return draft

    def send_message(self, message_id: str) -> None:
        """Send an existing draft message."""
        self._request("POST", f"/me/messages/{message_id}/send")

    def move_message(self, message_id: str, destination_folder_id: str) -> dict:
        """Move message to another folder by folder id."""
        return self._request(
            "POST",
            f"/me/messages/{message_id}/move",
            json={"destinationId": destination_folder_id},
        )

    def list_folders(self) -> list[dict]:
        """List mail folders to find folder id by name."""
        data = self._request("GET", "/me/mailFolders?$top=50")
        return data.get("value", [])

    def get_folder_id_by_name(self, name: str) -> str | None:
        """Return folder id for given display name (case-insensitive)."""
        for folder in self.list_folders():
            if folder.get("displayName", "").strip().lower() == name.strip().lower():
                return folder.get("id")
        return None

    def send_mail(self, to: str, subject: str, body: str, body_type: str = "Text") -> None:
        """Send an email (e.g. notification). to: single email address."""
        payload = {
            "message": {
                "subject": subject,
                "body": {"contentType": body_type, "content": body},
                "toRecipients": [{"emailAddress": {"address": to}}],
            },
            "saveToSentItems": True,
        }
        self._request("POST", "/me/sendMail", json=payload)
