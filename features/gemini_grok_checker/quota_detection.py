"""Strict, user-visible quota notice matching for Gemini and Grok.

Only pass notices extracted from UI alerts/dialogs/banners outside AI answers.
Generic network errors, transient overloads and ordinary AI text are not quota.
"""
from __future__ import annotations

import re
import unicodedata

_QUOTA_MARKERS = (
    r"you[’']?(?:ve| have)?\s+(?:reached|hit|exceeded)\s+(?:your |the |a )?(?:(?:daily|message|usage|request|rate|chat|free|model|current)\s+)*(?:limit|quota)",
    r"(?:daily |message |usage |request |rate )?limit\s+(?:reached|exceeded)",
    r"too many requests",
    r"rate limit exceeded",
    r"quota exceeded",
    r"maximum number of (?:messages|queries|requests)",
    r"đã (?:đạt|hết|vượt) giới hạn",
    r"hết lượt (?:sử dụng|nhắn tin|truy cập)",
    r"vượt quá giới hạn",
    r"quá nhiều yêu cầu",
    r"(?:bạn )?đã sử dụng hết (?:số )?lượt",
    r"you[’']?ve used all your (?:free )?messages",
)
_QUOTA_PATTERN = re.compile('|'.join(f'(?:{p})' for p in _QUOTA_MARKERS), re.IGNORECASE)


def quota_message(notice: str) -> str:
    """Return confirmed quota message; otherwise empty string."""
    text = unicodedata.normalize('NFC', str(notice or '')).strip()
    return text[:500] if len(text) <= 500 and _QUOTA_PATTERN.search(text) else ''
