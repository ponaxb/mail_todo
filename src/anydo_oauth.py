"""
Any.do OAuth 2.0: authorize URL, exchange code for tokens, refresh token.
Token cache stored in JSON file (same pattern as Outlook).
"""
import json
import time
from pathlib import Path
from urllib.parse import urlencode

import httpx
from loguru import logger

ANYDO_AUTHORIZE_URL = "https://sm-prod2.any.do/oauth/authorize"
ANYDO_TOKEN_URL = "https://sm-prod2.any.do/oauth/token"


class AnyDoOAuth:
    """OAuth 2.0 flow for Any.do: auth URL, code exchange, token refresh."""

    def __init__(
        self,
        client_id: str,
        client_secret: str,
        redirect_uri: str,
        token_cache_path: str | Path | None = None,
    ):
        self.client_id = client_id
        self.client_secret = client_secret
        self.redirect_uri = redirect_uri
        self._token_cache_path = Path(token_cache_path) if token_cache_path else None
        self._access_token: str | None = None

    def get_auth_url(self, state: str | None = None) -> str:
        """Return URL for user to authorize the app (redirects back with ?code=...)."""
        params = {
            "client_id": self.client_id,
            "response_type": "code",
            "redirect_uri": self.redirect_uri,
        }
        if state:
            params["state"] = state
        return f"{ANYDO_AUTHORIZE_URL}?{urlencode(params)}"

    def _load_cache(self) -> dict | None:
        if not self._token_cache_path or not self._token_cache_path.exists():
            return None
        try:
            with open(self._token_cache_path, encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            logger.warning("Failed to load Any.do token cache: {}", e)
            return None

    def _save_cache(self, data: dict) -> None:
        if not self._token_cache_path:
            return
        self._token_cache_path.parent.mkdir(parents=True, exist_ok=True)
        try:
            with open(self._token_cache_path, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
        except Exception as e:
            logger.warning("Failed to save Any.do token cache: {}", e)

    def exchange_code(self, code: str) -> dict | None:
        """Exchange authorization code for access_token and refresh_token. Returns token response or None."""
        with httpx.Client(timeout=30.0) as client:
            resp = client.post(
                ANYDO_TOKEN_URL,
                data={
                    "grant_type": "authorization_code",
                    "code": code,
                    "client_id": self.client_id,
                    "client_secret": self.client_secret,
                    "redirect_uri": self.redirect_uri,
                },
                headers={"Content-Type": "application/x-www-form-urlencoded"},
            )
            if resp.status_code != 200:
                logger.warning("Any.do token exchange failed: {} {}", resp.status_code, resp.text)
                return None
            data = resp.json()
        if "access_token" in data:
            self._access_token = data["access_token"]
            self._save_cache(data)
        return data

    def get_valid_access_token(self) -> str | None:
        """
        Return a valid access token, refreshing from refresh_token if needed.
        Returns None if no tokens or refresh failed.
        """
        if self._access_token:
            return self._access_token
        cache = self._load_cache()
        if not cache:
            return None
        # Optional: check expires_in and refresh proactively (many providers don't send it)
        if "refresh_token" in cache:
            with httpx.Client(timeout=30.0) as client:
                resp = client.post(
                    ANYDO_TOKEN_URL,
                    data={
                        "grant_type": "refresh_token",
                        "refresh_token": cache["refresh_token"],
                        "client_id": self.client_id,
                        "client_secret": self.client_secret,
                    },
                    headers={"Content-Type": "application/x-www-form-urlencoded"},
                )
                if resp.status_code == 200:
                    data = resp.json()
                    self._save_cache(data)
                    self._access_token = data.get("access_token")
                    return self._access_token
                logger.warning("Any.do token refresh failed: {} {}", resp.status_code, resp.text)
        # Use cached access_token even if we couldn't refresh (might still work)
        self._access_token = cache.get("access_token")
        return self._access_token

    def has_tokens(self) -> bool:
        """True if we have cached tokens or a valid access token."""
        if self._access_token:
            return True
        cache = self._load_cache()
        return bool(cache and (cache.get("access_token") or cache.get("refresh_token")))
