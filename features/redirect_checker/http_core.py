"""Minimal HTTP-only Excel adapter for Tool SEO Redirect Checker on Windows.

The Chrome extension records redirects; this module never launches ChromeDriver,
reads a browser profile, or accesses login credentials.
"""
from __future__ import annotations

import re
from pathlib import Path
from urllib.parse import urlparse
from openpyxl import Workbook
from openpyxl.styles import Font
from .profile_manager import personal_profile

OUTPUT_FILE = ""
PROFILE_ROOT = personal_profile()
DEBUG_DIR = Path.home() / 'Library' / 'Logs' / 'ToolSEO'


def get_url_from_cell(cell):
    if cell.hyperlink and cell.hyperlink.target:
        return str(cell.hyperlink.target).strip()
    raw = str(cell.value or '').strip()
    if not raw:
        return None
    match = re.search(r'^=HYPERLINK\(\s*"([^"]+)"', raw, re.I)
    if match:
        return match.group(1).strip()
    match = re.match(r'^\[[^\]]+\]\((https?://[^)]+)\)$', raw, re.I)
    if match:
        return match.group(1).strip()
    return raw


def normalize_input_url(url):
    if not url:
        return None
    text = str(url).strip().strip('<>').replace('\\', '/')
    text = re.sub(r'^https?://(https?):/*(.+)$', lambda m: f'{m.group(1).lower()}://{m.group(2)}', text, flags=re.I)
    text = re.sub(r'^(https?):/([^/].*)$', lambda m: f'{m.group(1).lower()}://{m.group(2)}', text, flags=re.I)
    if not re.match(r'^https?://', text, re.I):
        text = 'https://' + text.lstrip('/')
    return text


def valid_url(url):
    try:
        value = urlparse(str(url))
        return value.scheme in ('http', 'https') and bool(value.hostname)
    except (ValueError, TypeError):
        return False


def create_output():
    from .engine import RESULT_HEADERS
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'LRT Redirect Check'  # keep resume compatibility with previous versions
    for index, title in enumerate(RESULT_HEADERS, 1):
        sheet.cell(1, index, title).font = Font(bold=True)
    for col, width in {'A':10,'B':70,'C':70,'D':16,'E':40,'F':18,'G':38}.items():
        sheet.column_dimensions[col].width = width
    sheet.freeze_panes = 'A2'
    workbook.save(OUTPUT_FILE)
    return workbook, sheet
