"""
Configuration management: load config.yaml and environment variables.
"""
import os
import re
from pathlib import Path
from typing import Any

import yaml
from dotenv import load_dotenv
from pydantic import BaseModel, Field

# Load .env from project root or config dir
_env_path = Path(__file__).resolve().parent.parent / ".env"
if not _env_path.exists():
    _env_path = Path(__file__).resolve().parent.parent / "config" / ".env"
load_dotenv(_env_path)


def _resolve_env(value: Any) -> Any:
    """Replace ${VAR} and ${VAR:-default} in strings with env values."""
    if not isinstance(value, str):
        return value
    pattern = re.compile(r"\$\{([^}:]+)(?::-([^}]*))?\}")
    def replacer(m: re.Match) -> str:
        key, default = m.group(1), m.group(2)
        return os.environ.get(key, default or "")
    return pattern.sub(replacer, value)


def _deep_resolve(data: Any) -> Any:
    """Recursively resolve ${VAR} in dict/list/str."""
    if isinstance(data, dict):
        return {k: _deep_resolve(v) for k, v in data.items()}
    if isinstance(data, list):
        return [_deep_resolve(x) for x in data]
    if isinstance(data, str):
        return _resolve_env(data)
    return data


def load_config(config_path: str | Path | None = None) -> dict:
    """Load YAML config and resolve environment variable placeholders."""
    if config_path is None:
        config_path = os.environ.get(
            "CONFIG_PATH",
            Path(__file__).resolve().parent.parent / "config" / "config.yaml",
        )
    path = Path(config_path)
    if not path.exists():
        raise FileNotFoundError(f"Config not found: {path}")
    with open(path, encoding="utf-8") as f:
        raw = yaml.safe_load(f) or {}
    return _deep_resolve(raw)


# Pydantic models for typed access (optional; we also expose raw dict)
class OutlookConfig(BaseModel):
    tenant_id: str
    client_id: str
    client_secret: str
    redirect_uri: str
    scopes: list[str] = Field(default_factory=list)


class OllamaConfig(BaseModel):
    provider: str = "ollama"
    api_url: str
    api_key: str = ""
    model: str = "llama2"
    temperature: float = 0.7


class AnydoConfig(BaseModel):
    api_url: str
    api_key: str


class AgentConfig(BaseModel):
    poll_interval_seconds: int = 300
    timezone: str = "UTC"
    summary_times: list[str] = Field(default_factory=lambda: ["12:00", "17:00"])
    prioritized_folder: str = "Prioritized"
    processed_emails_file: str = "processed_emails.json"
    summary_recipient: str = ""


class MaskingRule(BaseModel):
    pattern: str
    replacement: str


class MaskingConfig(BaseModel):
    mask_names: bool = True
    mask_emails: bool = True
    mask_phone: bool = True
    custom_patterns: list[MaskingRule] = Field(default_factory=list)


class LoggingConfig(BaseModel):
    level: str = "INFO"
    file: str = "logs/email_agent.log"
    rotation: str = "1 day"
    retention: str = "7 days"


def get_config(config_path: str | Path | None = None) -> dict:
    """Return full config dict (with env resolved)."""
    return load_config(config_path)
