from __future__ import annotations

import re
from dataclasses import dataclass



UI_EVENT_PREFIX = "@@UI_EVENT@@"


def parse_ui_event(line: str) -> dict | None:
    """Parse a structured real-time event emitted by the engine."""
    if not line.startswith(UI_EVENT_PREFIX):
        return None
    import json
    try:
        payload = json.loads(line[len(UI_EVENT_PREFIX):])
    except (TypeError, ValueError):
        return None
    return payload if isinstance(payload, dict) else None

@dataclass
class ProgressEvent:
    search_index: int
    total_searches: int
    prompt_index: int
    check_index: int


@dataclass
class ResultEvent:
    search_index: int
    status: str
    link: str


_PROGRESS_RE = re.compile(
    r"Đang xử lý Search\s+(?P<search>\d+)/(?P<total>\d+)\s+"
    r"\|\s*Prompt\s+(?P<prompt>\d+)\s+\|\s*Check\s+(?P<check>\d+)",
    re.IGNORECASE,
)

_RESULT_RE = re.compile(
    r"Search\s+(?P<search>\d+):\s*(?P<status>[^|]+)\|\s*Link:\s*(?P<link>.*)$",
    re.IGNORECASE,
)

_KEYWORD_RE = re.compile(r"Từ khóa tìm thấy:\s*(?P<keywords>.+)$", re.IGNORECASE)
_EXCEL_RE = re.compile(r"^Excel:\s*(?P<path>.+)$", re.IGNORECASE)
_IMAGE_DIR_RE = re.compile(r"^Ảnh theo từng prompt:\s*(?P<path>.+)$", re.IGNORECASE)


def parse_progress(line: str) -> ProgressEvent | None:
    match = _PROGRESS_RE.search(line)
    if not match:
        return None
    return ProgressEvent(
        int(match.group("search")),
        int(match.group("total")),
        int(match.group("prompt")),
        int(match.group("check")),
    )


def parse_result(line: str) -> ResultEvent | None:
    match = _RESULT_RE.search(line)
    if not match:
        return None
    return ResultEvent(
        int(match.group("search")),
        match.group("status").strip(),
        match.group("link").strip(),
    )


def parse_keywords(line: str) -> str | None:
    match = _KEYWORD_RE.search(line)
    return match.group("keywords").strip() if match else None


def parse_excel_path(line: str) -> str | None:
    match = _EXCEL_RE.search(line.strip())
    return match.group("path").strip() if match else None


def parse_image_dir(line: str) -> str | None:
    match = _IMAGE_DIR_RE.search(line.strip())
    return match.group("path").strip() if match else None
