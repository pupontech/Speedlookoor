"""Text normalization, prompt-injection sanitization, quoted-reply stripping, and EntryID decoding."""

from __future__ import annotations

import re

_URL_BRACKET_RE = re.compile(r"<(?:https?|mailto):[^>]*>", re.IGNORECASE)
_WS_RE = re.compile(r"\s+")
_INLINE_IMAGE_RE = re.compile(r"^image\d+\.[a-z0-9]+$", re.IGNORECASE)

# Strip invisible Unicode characters commonly used to conceal prompt-injection payloads:
# zero-width spaces/joiners, BOM, word joiner, soft hyphen, and BiDi override/isolate controls.
_INVISIBLE_CONTROL_RE = re.compile(
    r"[\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff]"
)

# Cuts English & Hebrew quoted reply/forward headers so Claude reads only the new message.
_QUOTE_SPLIT_RE = re.compile(
    r"(?m)^\s*(?:"
    r"From:\s|"
    r"מאת:\s|"
    r"-{3,}\s*(?:Original Message|Forwarded message|הודעה מקורית|הודעה שהועברה)|"
    r"On .{5,120}wrote:\s*$|"
    r"בתאריך .{5,120}כתב(?:ה|/ה)?:\s*$|"
    r"_{10,}\s*$"
    r")",
    re.IGNORECASE,
)

UNTRUSTED_BEGIN = "<<<UNTRUSTED_EMAIL_DATA>>>"
UNTRUSTED_END = "<<<END_UNTRUSTED_EMAIL_DATA>>>"


def sanitize_untrusted_text(text: str | None) -> str:
    """Remove zero-width / BiDi override characters and neutralize delimiter spoofing."""
    if not text:
        return ""
    cleaned = _INVISIBLE_CONTROL_RE.sub("", text)
    # Prevent a hostile email from prematurely closing the untrusted data frame
    cleaned = cleaned.replace(UNTRUSTED_END, "[END_MARKER_ESCAPED]")
    cleaned = cleaned.replace(UNTRUSTED_BEGIN, "[BEGIN_MARKER_ESCAPED]")
    return cleaned


def flatten_text(text: str | None, max_len: int) -> str:
    """Sanitize untrusted text, strip inline <http/mailto> links, collapse whitespace, truncate."""
    if not text or max_len <= 0:
        return ""
    safe = sanitize_untrusted_text(text)
    cleaned = _WS_RE.sub(" ", _URL_BRACKET_RE.sub("", safe)).strip()
    if len(cleaned) > max_len:
        return cleaned[:max_len]
    return cleaned


def strip_quoted_history(body: str | None) -> str:
    """Return only the top message before the first quoted reply/forward header."""
    if not body:
        return ""
    safe = sanitize_untrusted_text(body)
    parts = _QUOTE_SPLIT_RE.split(safe, maxsplit=1)
    top = parts[0].strip()
    # If the top segment is empty (e.g. a pure forward), keep the full text so we don't return blank.
    return top if top else safe.strip()


def filter_real_attachments(names: list[str]) -> list[str]:
    """Drop inline signature images like image001.png while keeping real attachments."""
    return [
        sanitize_untrusted_text(n).strip()
        for n in names
        if n and not _INLINE_IMAGE_RE.match(n.strip())
    ]


def resolve_sender(
    sender_name: str | None,
    sender_addr: str | None,
    addr_type: str | None,
    smtp_addr: str | None = None,
) -> str:
    """Pick the cleanest, lowest-token sender identifier.

    Prefers real SMTP address (including PR_SENDER_SMTP_ADDRESS for internal Exchange senders),
    falling back to display name when Exchange X.500 DN is all that is available.
    """
    if smtp_addr and "@" in smtp_addr:
        return sanitize_untrusted_text(smtp_addr).strip()
    if addr_type and addr_type.upper() == "EX":
        return sanitize_untrusted_text(sender_name or sender_addr or "").strip()
    if sender_addr and "@" in sender_addr:
        return sanitize_untrusted_text(sender_addr).strip()
    return sanitize_untrusted_text(sender_name or sender_addr or "").strip()


def decode_mapi16_entry_id(item_url: str) -> str | None:
    """Decode the Hangul-encoded (base 0xAC00) MAPI EntryID from a Windows Search mapi16:// URL.

    Windows Search encodes each byte of the binary MAPI EntryID as Unicode U+AC00 + byte_val
    in the final path segment of `mapi16://{SID}/mailbox($hash)/0/Folder/<encoded>`.
    Returns an uppercase hex EntryID string (e.g. `EF000000...`) or None if invalid.
    """
    if not item_url or not item_url.lower().startswith("mapi16://"):
        return None
    tail = item_url.rstrip("/").rsplit("/", 1)[-1]
    if not tail:
        return None
    out: list[str] = []
    for ch in tail:
        code = ord(ch)
        if 0xAC00 <= code <= 0xACFF:
            out.append(f"{code - 0xAC00:02X}")
        else:
            return None
    return "".join(out) if len(out) >= 16 else None
