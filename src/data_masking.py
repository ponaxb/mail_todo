"""
Sensitive data masking before sending content to LLM.
Masks emails, phones, names (simple patterns), IDs, credit cards.
Logs what was masked for audit (without revealing values).
"""
import re
from dataclasses import dataclass, field
from typing import Any

from loguru import logger


@dataclass
class MaskingResult:
    """Result of masking with audit info."""
    text: str
    masked_count: dict[str, int] = field(default_factory=dict)

    def log_audit(self) -> None:
        """Log counts of masked items (no PII)."""
        if self.masked_count:
            logger.debug("Masking audit: {}", self.masked_count)


# Default patterns (regex, replacement, key for audit)
DEFAULT_PATTERNS = [
    # Email
    (r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", "[EMAIL_MASKED]", "email"),
    # Phone (international and US-style)
    (r"\+\d{1,3}[-.\s]?\d{1,4}[-.\s]?\d{1,4}[-.\s]?\d{1,9}", "[PHONE_MASKED]", "phone"),
    (r"\b\d{3}[-.\s]?\d{3}[-.\s]?\d{4}\b", "[PHONE_MASKED]", "phone"),
    # Credit card (4 groups of 4 digits, optional dashes/spaces)
    (r"\b\d{4}[-.\s]?\d{4}[-.\s]?\d{4}[-.\s]?\d{4}\b", "[CARD_MASKED]", "card"),
    # Generic ID patterns like MDR-12345
    (r"\b[A-Z]{2,5}-\d{4,}\b", "[ID_MASKED]", "id"),
]

# Simple name pattern: Title Case words (2–3 consecutive) – can have false positives
NAME_PATTERN = re.compile(
    r"\b([A-Z][a-z]+(?:\s+[A-Z][a-z]+){1,2})\b"
)


def _mask_with_pattern(
    text: str,
    pattern: str | re.Pattern,
    replacement: str,
    audit_key: str,
    masked_count: dict[str, int],
) -> str:
    if isinstance(pattern, str):
        pattern = re.compile(pattern)
    matches = pattern.findall(text)
    count = len(matches) if isinstance(matches, list) else (1 if matches else 0)
    if count:
        masked_count[audit_key] = masked_count.get(audit_key, 0) + count
    return pattern.sub(replacement, text)


def mask_text(
    text: str,
    *,
    mask_emails: bool = True,
    mask_phone: bool = True,
    mask_names: bool = True,
    custom_patterns: list[dict[str, Any]] | None = None,
) -> MaskingResult:
    """
    Mask sensitive data in text. Custom patterns: list of {pattern, replacement}.
    Returns MaskingResult with masked text and audit counts.
    """
    masked_count: dict[str, int] = {}
    out = text

    for pattern, replacement, key in DEFAULT_PATTERNS:
        if key == "email" and not mask_emails:
            continue
        if key == "phone" and not mask_phone:
            continue
        out = _mask_with_pattern(out, pattern, replacement, key, masked_count)

    if mask_names:
        def name_repl(m: re.Match) -> str:
            masked_count["name"] = masked_count.get("name", 0) + 1
            return "[NAME_MASKED]"
        out = NAME_PATTERN.sub(name_repl, out)

    for item in custom_patterns or []:
        pat = item.get("pattern", "")
        repl = item.get("replacement", "[MASKED]")
        if pat:
            out = _mask_with_pattern(out, pat, repl, "custom", masked_count)

    result = MaskingResult(text=out, masked_count=masked_count)
    result.log_audit()
    return result


def apply_masking_from_config(text: str, config: dict) -> MaskingResult:
    """Use masking section from config (mask_names, mask_emails, mask_phone, custom_patterns)."""
    masking = config.get("masking", {})
    custom = masking.get("custom_patterns") or []
    return mask_text(
        text,
        mask_emails=masking.get("mask_emails", True),
        mask_phone=masking.get("mask_phone", True),
        mask_names=masking.get("mask_names", True),
        custom_patterns=custom,
    )
