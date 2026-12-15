"""Gemini + Grok Selenium module for Windows (v18.4 original 4 engines untouched).

One persistent AI profile per user, one ChromeDriver process at a time; inside each
batch open N tabs -> send all prompts -> collect/capture one tab at a time. No
incognito, copying passwords/cookies, extensions or arbitrary Chrome profiles.
"""
from __future__ import annotations

import argparse
from collections import Counter
import base64
import json
import os
import re
import sys
import tempfile
import time
import unicodedata
import traceback
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .dom_scripts import CITATION_JS, FIND_PROMPT_JS, HAS_STOP_JS, HIGHLIGHT_JS, PROVIDERS, SNAPSHOT_JS
from .quota_detection import quota_message
from .profiles import AIProfile, default_profile_root, get_profile, provider_batches, make_driver, parse_profiles, profile_lock
from . import smart_capture

@dataclass(frozen=True)
class RuntimeOptions:
    link_type: str = 'direct'
    upload_overview: bool = False
    clock_box: bool = True
    keyword_box: bool = True


# Each worker performs a single run. These options are reset by run_checks,
# while legacy helper signatures remain usable by existing integration tests.
ACTIVE_RUN_OPTIONS = RuntimeOptions()


def configure_runtime(*, link_type='direct', upload_overview=False, clock_box=True, keyword_box=True):
    global ACTIVE_RUN_OPTIONS
    if link_type not in ('viewer', 'direct'):
        raise ValueError('Loại URL ImgBB phải là viewer hoặc direct')
    ACTIVE_RUN_OPTIONS = RuntimeOptions(link_type, bool(upload_overview), bool(clock_box), bool(keyword_box))


RESULT_HEADERS = [
    'STT', 'Dòng Excel gốc', 'Prompt', 'Keyword', 'Nền tảng', 'Chrome user',
    'Trạng thái', 'Số lần xuất hiện', 'Keyword xuất hiện', 'Câu trả lời',
    'Link nguồn', 'Xác minh nguồn', 'Ảnh local', 'Ảnh ImgBB', 'Loại ảnh', 'Lỗi',
    'Thời điểm hoàn thành', 'Trạng thái ảnh', 'Số lần từng keyword', 'URL hội thoại',
    'Lần check', 'Runtime state', 'Job ID', 'Tab handle', 'Sent at', 'Runtime evidence', 'Baseline'
]
DONE = {'Xuất hiện', 'Không xuất hiện'}
QUOTA_STATUS = 'Giới hạn lượt'


class QuotaReached(RuntimeError):
    """Explicit quota rejection by Gemini/Grok; do not confuse with network/timeout."""

WAIT_TIMEOUT = 180
STABLE_SECONDS = 5
# If text has stopped changing but Gemini/Grok still claim they are busy,
# end this observation as unverified. NEVER infer a negative keyword match.
STALLED_GENERATION_SECONDS = 60
# An answer whose own toolbar contains Copy is a stronger completion signal
# than stale, page-wide spinner/aria-busy indicators.
EXPLICIT_COMPLETE_STABLE_SECONDS = 8


class CheckpointError(RuntimeError):
    """A failed durable write stops scheduling; it must not overwrite a result."""


@dataclass(frozen=True)
class Job:
    excel_row: int
    prompt: str
    keywords: tuple[str, ...]
    provider: str
    check_index: int = 1

    @property
    def key(self):
        return self.excel_row, self.provider, self.check_index

    @property
    def keyword_label(self):
        return ', '.join(self.keywords)


def log(*parts):
    print(*parts, flush=True)


def emit_ui_event(event_type: str, **fields) -> None:
    """Machine-readable progress for the GPT-style monitor; never include API credentials."""
    log('UI_EVENT ' + json.dumps({'type': event_type, **fields}, ensure_ascii=False, default=str))


def progress_counts(output: "ExcelCheckpoint") -> tuple[int, dict[str, int]]:
    """Only confirmed answers advance progress; uncertain rows remain retryable."""
    states = output._status_counts
    found = states['Xuất hiện']
    absent = states['Không xuất hiện']
    errors = sum(number for status, number in states.items()
                 if status and status not in DONE)
    errors += sum(output.sheet.cell(row,18).value == 'Lỗi' and output.sheet.cell(row,7).value in DONE
                  for row in output.positions.values())
    return found + absent, {'Xuất hiện': found, 'Không xuất hiện': absent, 'Lỗi': errors}


def emit_result_event(output: "ExcelCheckpoint", job: Job) -> None:
    """Publish only what is already checkpointed, so the monitor matches Excel."""
    values = [output.sheet.cell(output.positions[job.key], i).value for i in range(1, 18)]
    completed, counts = progress_counts(output)
    def lines(v):
        return [x.strip() for x in str(v or '').split('\n') if x.strip()]
    emit_ui_event(
        'result', row=job.excel_row, provider=job.provider, check_index=job.check_index,
        profile=str(values[5] or ''),
        status=str(values[6] or ''), count=int(values[7] or 0),
        keywords=job.keyword_label,
        matched=[x.strip() for x in str(values[8] or '').split(',') if x.strip()],
        links=lines(values[10]), images=lines(values[12]), remote_images=lines(values[13]),
        error=str(values[15] or ''), completed=completed, counts=counts,
        capture_status=str(output.sheet.cell(output.positions[job.key],18).value or ''),
        provider_progress=output.provider_progress(),
    )


def stop_requested(stop_file: Path | None) -> bool:
    return bool(stop_file and stop_file.exists())


def normalize(value: str) -> str:
    return unicodedata.normalize('NFC', str(value or '')).casefold()


def parse_keywords(value: str) -> tuple[str, ...]:
    pieces = re.split(r'[,;\n]+', str(value or ''))
    result = []
    for item in pieces:
        item = item.strip()
        if item and keyword_form(item) not in [keyword_form(t) for t in result]:
            result.append(item)
    return tuple(result)


# IMPORTANT: use the same keyword rules as the DOM highlighter (HIGHLIGHT_JS).
# NFC equalizes visually identical accents but NEVER folds letter case.
# A keyword only matches complete Unicode words/phrases; "MB" must not match
# "combank", "Techcombank", "MBBank", "MB123" or lowercase "mb".
_ZERO_WIDTH = re.compile(r'[\u200B-\u200F\u2060-\u206F\uFEFF]')


def keyword_form(value: str) -> str:
    value = unicodedata.normalize('NFC', str(value or ''))
    value = _ZERO_WIDTH.sub('', value)
    return re.sub(r'\s+', ' ', value).strip()


def _word_char(value: str) -> bool:
    return bool(value) and (value == '_' or unicodedata.category(value)[0] in 'LNM')


def keyword_occurrences(answer: str, keyword: str) -> int:
    """Exact-case, whole-token occurrences; whitespace & Unicode NFC normalized."""
    haystack, needle = keyword_form(answer), keyword_form(keyword)
    if not needle:
        return 0
    found = 0
    start = 0
    while (index := haystack.find(needle, start)) != -1:
        end = index + len(needle)
        before = haystack[index - 1] if index else ''
        after = haystack[end] if end < len(haystack) else ''
        if not _word_char(before) and not _word_char(after):
            found += 1
        start = end  # non-overlapping matches, like the JavaScript DOM scanner
    return found


def keyword_matches(answer: str, keywords: tuple[str, ...]):
    found = {keyword: keyword_occurrences(answer, keyword) for keyword in keywords if keyword}
    return sum(found.values()), [keyword for keyword, count in found.items() if count > 0]


def normalize_keyword_values(values) -> tuple[str, ...]:
    """UI keyword entries are exact phrases; deduplicate while preserving order."""
    found = []
    seen = set()
    for raw in values or ():
        value = str(raw or '').strip()
        key = keyword_form(value)
        if key and key not in seen:
            seen.add(key)
            found.append(value)
    return tuple(found)


def load_jobs(path: Path, sheet: str, start_row: int, prompt_col: int,
              keyword_col: int, providers: list[str], keyword_values=None,
              checks_per_prompt: int = 1) -> list[Job]:
    """Read only prompts from Excel when UI keywords are provided.

    Keep a legacy Excel-keyword fallback for older CLI jobs; the desktop UI
    always supplies --keyword-value directly, so no keyword column is needed.
    """
    if not 1 <= checks_per_prompt <= 100:
        raise ValueError('Check / prompt phải từ 1 đến 100')
    common_keywords = normalize_keyword_values(keyword_values)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.active
        jobs = []
        for number, cells in enumerate(ws.iter_rows(min_row=start_row, values_only=True), start=start_row):
            prompt = str(cells[prompt_col-1] or '').strip() if len(cells) >= prompt_col else ''
            if not prompt:
                continue
            keywords = common_keywords
            if not keywords:
                raw = cells[keyword_col-1] if len(cells) >= keyword_col else ''
                keywords = parse_keywords(str(raw or ''))
            for check_index in range(1, checks_per_prompt + 1):
                for provider in providers:
                    jobs.append(Job(number, prompt, keywords, provider, check_index))
        return jobs
    finally:
        wb.close()


SUMMARY_SHEET = 'Tong_hop'
SUMMARY_HEADERS = [
    'STT', 'Prompt',
    'Gemini - URL ảnh', 'Gemini - Trạng thái lần check', 'Gemini - Link nguồn (theo 2 website)',
    'Grok - URL ảnh', 'Grok - Trạng thái lần check', 'Grok - Link nguồn (theo 2 website)',
    'Gemini - Từ khóa bắt được', 'Grok - Từ khóa bắt được',
]
SUMMARY_PROVIDER_COLUMNS = {'gemini': (3, 4, 5, 9), 'grok': (6, 7, 8, 10)}


def _display_check_item(value, check_index, fallback):
    """Preserve a numeric line even for empty source or image fields."""
    clean = str(value or '').strip() or fallback
    return f'{check_index}. {clean}'


def _excel_text(value):
    """Excel stores at most 32767 characters in a single cell."""
    return str(value)[:32767]


class ExcelCheckpoint:
    """Atomic per-check Results plus one-row-per-prompt report.

    Results is the canonical resume checkpoint. Tong_hop is a derived report,
    grouped by prompt: three columns per provider, checks numbered in cells.
    Legacy summary layouts are regenerated from Results when resuming.
    """
    def __init__(self, path: Path, jobs: list[Job], resume: bool = False):
        self.path = path
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.jobs = jobs
        if resume:
            if not path.is_file():
                raise FileNotFoundError(f'Không tìm thấy checkpoint: {path}')
            self.book = load_workbook(path)
            if 'Results' not in self.book.sheetnames:
                raise ValueError('Checkpoint thiếu sheet Results')
            self.sheet = self.book['Results']
            existing = list(self.sheet.iter_rows(min_row=2, values_only=True))
            if len(existing) != len(jobs):
                raise ValueError('Checkpoint có số hàng khác file input; từ chối resume.')
            for cells, job in zip(existing, jobs):
                saved_check = int(cells[20] or 1) if len(cells) > 20 else 1
                if (int(cells[1]), str(cells[2]), str(cells[3]), str(cells[4]), saved_check) != (
                    job.excel_row, job.prompt, job.keyword_label, job.provider, job.check_index):
                    raise ValueError(f'Checkpoint khác input/check ở dòng {job.excel_row}; không resume để tránh sai dữ liệu.')
        else:
            self.book = Workbook()
            self.sheet = self.book.active
            self.sheet.title = 'Results'
            self.sheet.append(RESULT_HEADERS)
            self.sheet.freeze_panes = 'E2'
            for idx, width in enumerate([7,14,65,34,15,16,26,15,32,95,65,20,66,60,19,70,23,24,55,65], 1):
                self.sheet.column_dimensions[self.sheet.cell(1,idx).column_letter].width = width
            for cell in self.sheet[1]:
                cell.font = Font(color='FFFFFF', bold=True)
                cell.fill = PatternFill('solid', fgColor='18245A')
            for number, job in enumerate(jobs, start=1):
                self.sheet.append([number, job.excel_row, job.prompt, job.keyword_label, job.provider])
                self.sheet.cell(number + 1, 21, job.check_index)
                for col in (3,4):
                    self.sheet.cell(number+1,col).data_type = 's'
        for col, header in enumerate(RESULT_HEADERS, 1):
            self.sheet.cell(1,col,header)
        self.sheet.column_dimensions['U'].width = 13
        self.sheet.auto_filter.ref = f'A1:AA{len(jobs)+1}'
        self.positions = {job.key: i+2 for i, job in enumerate(jobs)}
        self._status_counts = Counter(str(self.sheet.cell(self.positions[job.key],7).value or '')
                                      for job in jobs)
        # One summary row per input prompt, regardless of number of checks.
        # Results remains the authoritative checkpoint to support older files.
        prompt_jobs = {}
        for job in jobs:
            prompt_jobs.setdefault(job.excel_row, job)
        self.summary_positions = {source: index + 2 for index, source in enumerate(prompt_jobs)}
        if SUMMARY_SHEET in self.book.sheetnames:
            del self.book[SUMMARY_SHEET]
        self.summary = self.book.create_sheet(SUMMARY_SHEET, 0)
        active_providers = list(dict.fromkeys(job.provider for job in jobs))
        self.summary_columns = SUMMARY_PROVIDER_COLUMNS
        headers = SUMMARY_HEADERS
        if len(active_providers) == 1:
            name = active_providers[0]
            self.summary_columns = {name: (3, 4, 5, 6)}
            headers = ['STT', 'Prompt', f'{name.title()} - URL ảnh',
                       f'{name.title()} - Trạng thái lần check', f'{name.title()} - Link nguồn',
                       f'{name.title()} - Từ khóa bắt được']
        self.summary.append(headers)
        self.summary.freeze_panes = 'C2'
        for col, width in enumerate(([8,72,58,33,76,45] if len(headers)==6 else [8,72,58,33,76,58,33,76,45,45]), 1):
            self.summary.column_dimensions[self.summary.cell(1, col).column_letter].width = width
        for cell in self.summary[1]:
            cell.font = Font(color='FFFFFF', bold=True)
            cell.fill = PatternFill('solid', fgColor='1F4E78')
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        self.summary.row_dimensions[1].height = 36
        for excel_row, job in prompt_jobs.items():
            index = self.summary_positions[excel_row]
            self.summary.cell(index, 1, index - 1)
            prompt_cell = self.summary.cell(index, 2, job.prompt)
            prompt_cell.data_type = 's'
            prompt_cell.alignment = Alignment(vertical='top', wrap_text=True)
        self.summary.auto_filter.ref = f'A1:{self.summary.cell(1,len(headers)).column_letter}{len(prompt_jobs)+1}'
        for excel_row in prompt_jobs:
            self._sync_summary(excel_row)
        self.book.active = self.book.sheetnames.index(SUMMARY_SHEET)
        self.save()

    def _sync_summary(self, job_or_excel_row):
        """Rebuild all six cells of one prompt from canonical check results."""
        excel_row = (job_or_excel_row.excel_row if isinstance(job_or_excel_row, Job)
                     else int(job_or_excel_row))
        summary_row = self.summary_positions[excel_row]
        related = sorted((job for job in self.jobs if job.excel_row == excel_row),
                         key=lambda job: job.check_index)
        for provider, columns in self.summary_columns.items():
            items = [job for job in related if job.provider == provider]
            images, statuses, sources, keywords = [], [], [], []
            for job in items:
                detail_row = self.positions[job.key]
                status = str(self.sheet.cell(detail_row, 7).value or '').strip()
                # An untouched check is not represented as a completed check.
                if not status:
                    continue
                remote = str(self.sheet.cell(detail_row, 14).value or '').strip()
                local = str(self.sheet.cell(detail_row, 13).value or '').strip()
                # Prefer uploaded ImgBB URLs; do not present local paths as public URLs.
                picture = remote or (local if local else 'Không có ảnh')
                source = str(self.sheet.cell(detail_row, 11).value or '').strip() or 'Không có link'
                images.append(_display_check_item(picture, job.check_index, 'Không có ảnh'))
                statuses.append(_display_check_item(status, job.check_index, 'Chưa có kết quả'))
                sources.append(_display_check_item(source, job.check_index, 'Không có link'))
                found = str(self.sheet.cell(detail_row, 9).value or '').strip()
                keywords.append(_display_check_item(found, job.check_index, 'Không có' if status == 'Không xuất hiện' else 'Chưa xác định'))
            for col, data in zip(columns, (images, statuses, sources, keywords)):
                if col >= 9: self.summary.column_dimensions[self.summary.cell(1, col).column_letter].width = 45
                cell = self.summary.cell(summary_row, col)
                cell.value = _excel_text('\n\n'.join(data)) if data else None
                if cell.value is not None:
                    cell.data_type = 's'
                cell.alignment = Alignment(vertical='top', wrap_text=True)
        max_checks = max((len(str(self.summary.cell(summary_row, col).value or '').split('\n\n'))
                          for col in range(3, self.summary.max_column + 1)), default=1)
        self.summary.row_dimensions[summary_row].height = min(409, max(42, max_checks * 34))

    def runtime(self, job):
        row = self.positions[job.key]
        return {key: self.sheet.cell(row, col).value for key, col in
                [('state',22),('job_id',23),('tab_handle',24),('sent_at',25),('evidence',26),('baseline',27)]}

    def needs_observation(self, job):
        if self.keyword_done(job): return False
        state = self.runtime(job)['state']
        status = str(self.sheet.cell(self.positions[job.key],7).value or '')
        if state in ('NOT_SENT', 'QUOTA'): return False
        # Legacy uncertain checks are conservative: no proof of NOT_SENT => no resubmit.
        return bool(state or (status and status != QUOTA_STATUS))

    def save_runtime(self, job, *, profile, state, tab='', sent_at='', baseline=None,
                     answer=None, url='', evidence=None, status=None):
        row = self.positions[job.key]
        values = {6:profile,22:state,23:f'{job.provider}_row{job.excel_row}_check{job.check_index}'}
        if tab: values[24]=tab
        if sent_at: values[25]=sent_at
        if answer is not None: values[10]=answer[:32000]
        if url: values[20]=url
        if evidence is not None: values[26]=json.dumps(evidence,ensure_ascii=False,default=str)[:32000]
        if baseline is not None:
            values[27]=json.dumps({'count':baseline.get('count',0),
                'items':[{'id':i.get('id')} for i in baseline.get('items',[])],
                '_seen_generating':bool(baseline.get('_seen_generating'))},ensure_ascii=False)
        if status is not None:
            old=str(self.sheet.cell(row,7).value or '')
            self._status_counts[old]-=1;self._status_counts[status]+=1
            values[7]=status
        for col,value in values.items():
            cell=self.sheet.cell(row,col,value)
            if isinstance(value,str):cell.data_type='s'
            cell.alignment=Alignment(wrap_text=True,vertical='top')
        self._sync_summary(job)
        self.save()

    def pending(self) -> list[Job]:
        return [job for job in self.jobs if not self.valid_done(job)]

    def keyword_done(self, job):
        return str(self.sheet.cell(self.positions[job.key],7).value or '') in DONE

    def valid_done(self, job):
        if not self.keyword_done(job):
            return False
        row = self.positions[job.key]
        paths = str(self.sheet.cell(row,13).value or '').splitlines()
        capture_state = str(self.sheet.cell(row,18).value or '')
        if not paths or capture_state == 'Lỗi':
            return False
        # Keep Perplexity's pre-existing valid_done behavior unchanged;
        # stricter fresh-Resume rules apply to Gemini/Grok ONLY.
        if job.provider in ('gemini','grok') and (
                capture_state != 'Đã xác minh'
                or str(self.sheet.cell(row,16).value or '').strip()):
            return False
        try:
            for path in paths:
                smart_capture.validate_image(Path(path))
            return True
        except Exception:
            return False

    def provider_progress(self):
        result = {p:{'total':0,'processed':0,'confirmed':0} for p in PROVIDERS}
        for job in self.jobs:
            state = self.sheet.cell(self.positions[job.key],7).value
            result[job.provider]['total'] += 1
            result[job.provider]['processed'] += bool(state)
            result[job.provider]['confirmed'] += state in DONE
        return result

    def begin_fresh_attempt(self, job: Job, *, profile: str) -> None:
        """Resume = NEW conversation, not recovery of a prior failed answer.

        Reset all old answer/image/URL/runtime fields BEFORE typing. This prevents
        a failed prior answer or old screenshot from leaking into a new check.
        Keep the row identity, prompt, keywords, provider and check number.
        Valid, photographed checks are never passed into this method.
        """
        if self.valid_done(job):
            raise ValueError('Không được chạy lại lượt đã hoàn tất có ảnh hợp lệ')
        row = self.positions[job.key]
        previous_status = str(self.sheet.cell(row, 7).value or '')
        was_retry = bool(previous_status or self.sheet.cell(row, 22).value)
        # Save minimal audit details alongside the workbook, without retaining
        # potentially huge AI answers or creating report-only Excel tabs.
        if was_retry:
            old = {
                'at': datetime.now().isoformat(timespec='seconds'),
                'row': job.excel_row, 'check': job.check_index,
                'provider': job.provider, 'previous_status': previous_status,
                'previous_state': str(self.sheet.cell(row, 22).value or ''),
                'previous_url': str(self.sheet.cell(row, 20).value or ''),
                'previous_error': str(self.sheet.cell(row, 16).value or '')[:2000],
            }
            history = self.path.with_name(self.path.stem + '_resume_history.jsonl')
            try:
                with history.open('a', encoding='utf-8') as handle:
                    handle.write(json.dumps(old, ensure_ascii=False) + '\n')
                    handle.flush()
                    os.fsync(handle.fileno())
            except Exception as error:
                raise CheckpointError(f'Không lưu được lịch sử Resume: {error}') from error
        self._status_counts[previous_status] -= 1
        self._status_counts['Chưa gửi'] += 1
        for col in list(range(6, 21)) + list(range(22, 28)):
            self.sheet.cell(row, col).value = None
        self.sheet.cell(row, 6, profile)
        self.sheet.cell(row, 7, 'Chưa gửi')
        self.sheet.cell(row, 22, 'NOT_SENT')
        self.sheet.cell(row, 23, f'{job.provider}_row{job.excel_row}_check{job.check_index}')
        self._sync_summary(job)
        self.save()
        if was_retry:
            log(f'RESUME MỚI | {job.provider}_row{job.excel_row}_check{job.check_index} | '
                'bỏ hội thoại cũ; gửi prompt mới và thay kết quả cũ')

    def save(self):
        fd, name = tempfile.mkstemp(prefix='.toolseo_gg_', suffix='.xlsx', dir=self.path.parent)
        os.close(fd)
        try:
            self.book.save(name)
            os.replace(name, self.path)
        except Exception as error:
            raise CheckpointError(f'Không lưu được Excel {self.path}: {error}') from error
        finally:
            if os.path.exists(name):
                os.unlink(name)

    def update(self, job: Job, *, profile: str, status: str, answer: str = '', count: int = 0,
               matched: list[str] | None = None, links: list[str] | None = None,
               source_note: str = '', images: list[str] | None = None,
               remote_images: list[str] | None = None, evidence: str = '', error: str = '',
               capture_status: str = '', keyword_counts: dict | None = None, conversation_url: str = ''):
        row = self.positions[job.key]
        previous = str(self.sheet.cell(row, 7).value or '')
        values = {6:profile,7:status,8:count,9:', '.join(matched or []),10:answer[:32000],
                  11:'\n'.join(links or []),12:source_note,13:'\n'.join(images or []),
                  14:'\n'.join(remote_images or []),15:evidence,16:error[:4000],
                  17:datetime.now().strftime('%Y-%m-%d %H:%M:%S'),18:capture_status,
                  19:json.dumps(keyword_counts or {},ensure_ascii=False),20:conversation_url}
        for col, value in values.items():
            cell = self.sheet.cell(row,col)
            cell.value = value
            if isinstance(value, str):
                cell.data_type = 's'
            cell.alignment = Alignment(wrap_text=True, vertical='top')
        self._status_counts[previous] -= 1
        self._status_counts[str(status or '')] += 1
        self._sync_summary(job)
        self.save()


def find_composer(driver, provider: str, timeout: float = 35):
    from selenium.webdriver.common.by import By
    from selenium.common.exceptions import StaleElementReferenceException, NoSuchElementException
    end = time.monotonic() + timeout
    while True:
        for selector in PROVIDERS[provider]['composer']:
            try:
                for element in driver.find_elements(By.CSS_SELECTOR, selector):
                    try:
                        if element.is_displayed() and element.is_enabled(): return element
                    except (StaleElementReferenceException, NoSuchElementException): continue
            except (StaleElementReferenceException, NoSuchElementException): continue
        if time.monotonic() >= end: return None
        time.sleep(.3)


def safe_url(driver):
    try: return str(driver.current_url or '')
    except Exception: return ''


def safe_tab_url(driver,tab):
    try:
        return safe_url(driver) if driver.current_window_handle==tab else ''
    except Exception:return ''


def stop_evidence(stop_file):
    evidence={'source':'stop_file','path':str(stop_file)}
    try:
        raw=stop_file.read_text(encoding='utf-8')
        evidence['request']=json.loads(raw) if raw.strip() else 'legacy empty stop marker'
    except Exception as error: evidence['read_error']=type(error).__name__
    return evidence


def is_login_page(driver) -> bool:
    url = (driver.current_url or '').lower()
    return any(x in url for x in ('accounts.google.com', '/login', '/signin', '/sign-in', 'auth.x.com'))


def snapshot(driver, provider: str):
    return driver.execute_script(SNAPSHOT_JS, provider, PROVIDERS[provider]['answer'], PROVIDERS[provider]) or {'count':0,'items':[]}


def quota_from_snapshot(snap: dict) -> str:
    """Return a confirmed provider quota notice, never an arbitrary answer excerpt."""
    return quota_message(str(snap.get('quota') or ''))


def _composer_value(driver, element) -> str:
    try:
        return str(driver.execute_script('return (arguments[0].innerText || arguments[0].value || "").trim()', element) or '')
    except Exception:
        return None


def submit(driver, provider: str, prompt: str, *, on_transition=None):
    """Retry only before dispatch. A send attempt is persisted BEFORE input is dispatched."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    from selenium.common.exceptions import StaleElementReferenceException, NoSuchElementException
    previous=snapshot(driver,provider)
    quota=quota_from_snapshot(previous)
    if quota: raise QuotaReached(quota)
    def transition(state, **info):
        previous['_submission_state']=state
        if on_transition: on_transition(state,previous,info)
    transition('NOT_SENT')
    # DOM replacement while typing is safe to recover: no send has occurred yet.
    for attempt in range(3):
        try:
            composer=find_composer(driver,provider)
            if composer is None: raise RuntimeError('Không tìm thấy ô nhập prompt')
            composer.click();composer.send_keys(Keys.CONTROL,'a');composer.send_keys(Keys.BACKSPACE)
            if composer.tag_name.lower()=='textarea': composer.send_keys(prompt)
            else:
                for index,line in enumerate(prompt.split('\n')):
                    if index:composer.send_keys(Keys.SHIFT,Keys.ENTER)
                    if line:composer.send_keys(line)
            fresh=find_composer(driver,provider,timeout=3)
            typed=_composer_value(driver,fresh) if fresh is not None else None
            if typed is None: raise StaleElementReferenceException('Composer replaced after typing')
            if normalize(typed).split()!=normalize(prompt).split():
                if attempt<2: continue
                raise RuntimeError('Nội dung prompt nhập không khớp; chưa gửi')
            composer=fresh
            break
        except (StaleElementReferenceException,NoSuchElementException):
            if attempt==2:raise
            log(f'COMPOSER_STALE | {provider} | tìm lại trước gửi ({attempt+1}/3)')
    button=None
    for selector in PROVIDERS[provider]['send']:
        try:
            for candidate in driver.find_elements(By.CSS_SELECTOR,selector):
                try:
                    if candidate.is_displayed() and candidate.is_enabled():button=candidate;break
                except (StaleElementReferenceException,NoSuchElementException):continue
        except StaleElementReferenceException:continue
        if button is not None:break
    transition('SUBMITTING',sent_at=datetime.now().isoformat())
    try:
        # Any exception here is ambiguous: Chrome may already have dispatched.
        if button is not None:button.click()
        else:composer.send_keys(Keys.ENTER)
    except Exception as error:
        transition('SUBMISSION_UNCERTAIN',reason=f'SEND_EXCEPTION:{type(error).__name__}',message=str(error))
        return previous
    deadline=time.monotonic()+15
    while time.monotonic()<deadline:
        try:
            snap=snapshot(driver,provider)
            previous['_seen_generating']=bool(previous.get('_seen_generating') or snap.get('generating'))
            new_answer=bool(snap.get('count',0)>previous.get('count',0))
            quota=quota_from_snapshot(snap)
            if quota and not new_answer:
                transition('QUOTA',message=quota)
                raise QuotaReached(quota)
            latest=(snap.get('items') or [{}])[-1]
            user_prompt=driver.execute_script(FIND_PROMPT_JS,latest.get('root'),PROVIDERS[provider]['prompt'],prompt) if latest.get('root') is not None else None
            if new_answer or user_prompt is not None:
                transition('SUBMITTED',reason='NEW_ANSWER_OR_PROMPT')
                return previous
        except (QuotaReached,CheckpointError):raise
        except Exception as error:
            transition('SUBMISSION_UNCERTAIN',reason=f'CONFIRM_EXCEPTION:{type(error).__name__}')
            return previous
        time.sleep(.5)
    transition('SUBMISSION_UNCERTAIN',reason='NO_CONVERSATION_CONFIRMATION')
    return previous


def wait_answer(driver, provider: str, previous: dict, stop_file: Path | None, timeout: int = WAIT_TIMEOUT):
    """Completion requires a fresh answer; timeouts never imply keyword absence."""
    began=time.monotonic();stable_since=None;next_report=began
    last=str(previous.get('_last_answer',''));last_root=None
    prior_ids={i.get('id') for i in previous.get('items',[]) if i.get('id')}
    seen_generating=bool(previous.get('_seen_generating'))
    diagnostic={}
    def report(state, reason, extra=None):
        evidence={**diagnostic,'reason':reason,**(extra or {})}
        previous['_diagnostic']=evidence;previous['_last_answer']=last
        log(('ANSWER_PENDING ' if state=='PENDING' else state+' ') + json.dumps(
            {'job_id':previous.get('_job_id',provider),**evidence},ensure_ascii=False,default=str))
        callback=previous.get('_progress')
        if callback:callback(state,last,evidence)
    while time.monotonic()-began<timeout:
        if stop_requested(stop_file):
            report('STOPPED','STOP_REQUEST',stop_evidence(stop_file))
            return 'Đã dừng',last,last_root
        try:
            if is_login_page(driver):
                report('SUBMISSION_UNCERTAIN','LOGIN_REQUIRED')
                return 'Yêu cầu đăng nhập',last,last_root
            snap=snapshot(driver,provider)
        except Exception as error:
            stable_since=None
            if time.monotonic()>=next_report:
                report('PENDING','SNAPSHOT_ERROR',{'error':type(error).__name__})
                next_report=time.monotonic()+10
            time.sleep(.5);continue
        items=snap.get('items') or [];item=items[-1] if items else {}
        candidate=str(item.get('text') or '').strip()
        is_new=(item.get('id') not in prior_ids if item.get('id') else len(items)>int(previous.get('count',0)))
        generating=bool(snap.get('generating',True));seen_generating|=generating
        previous['_seen_generating']=seen_generating
        if is_new and candidate:
            last_root=item.get('root')
            # Count text stability independently from provider busy/stop states.
            # Previously generating=True reset this on EVERY poll, so stable_seconds
            # remained 0 even when the displayed answer had frozen for minutes.
            if candidate != last or stable_since is None:
                stable_since = time.monotonic()
            last=candidate
        else:
            stable_since=None
        stable_seconds=0 if stable_since is None else time.monotonic()-stable_since
        quota=quota_from_snapshot(snap)
        diagnostic={'answer_chars':len(last),'stable_seconds':round(stable_seconds,1),
            'generating':generating,'composer_ready':snap.get('composerReady'),
            'composer_empty':snap.get('composerEmpty'),'assistant_complete':bool(item.get('complete')),
            'busy':snap.get('busy'),'tool_active':snap.get('toolActive'),'new_answer':is_new,
            'elapsed':round(time.monotonic()-began,1),'quota':quota,'platform_error':snap.get('error','')}
        if quota and not (is_new and candidate):
            report('QUOTA','PLATFORM_QUOTA',{'message':quota})
            return QUOTA_STATUS,last,last_root
        if snap.get('error') and not quota:
            report('SUBMISSION_UNCERTAIN','PLATFORM_ERROR')
            return 'Lỗi nền tảng',last,last_root
        composer_idle=(snap.get('composerReady') is True and snap.get('composerEmpty') is True)
        explicit_complete=(is_new and bool(candidate) and bool(item.get('complete'))
                           and composer_idle and not snap.get('toolActive', False)
                           and stable_seconds >= EXPLICIT_COMPLETE_STABLE_SECONDS)
        normal_signal=bool(item.get('complete') or (seen_generating and composer_idle))
        normal=(is_new and bool(candidate) and not generating and not snap.get('busy',False)
                and not snap.get('toolActive',False) and stable_seconds>=STABLE_SECONDS and normal_signal)
        fallback=(is_new and bool(candidate) and not generating and stable_seconds>=30
                  and composer_idle and snap.get('busy') is False
                  and snap.get('toolActive') is False and not snap.get('error') and not quota)
        if explicit_complete or normal or fallback:
            signal=('ANSWER_ACTION_CONFIRMED' if explicit_complete else
                    'NORMAL_COMPLETION' if normal else 'STABLE_IDLE_30S')
            report('ANSWER_COMPLETE',signal)
            return 'Hoàn tất',last,last_root
        # A frozen stream is NOT a completed answer. End promptly with an
        # unverified state and allow Resume to do a completely NEW check.
        if (is_new and candidate and not item.get('complete')
                and (generating or snap.get('busy') or snap.get('toolActive'))
                and stable_seconds >= STALLED_GENERATION_SECONDS):
            report('TIMEOUT','GENERATION_STALLED')
            return 'Timeout',last,last_root
        reason=('NO_NEW_ANSWER' if not (is_new and candidate) else 'GENERATING' if generating else
                'BUSY' if snap.get('busy') else 'TOOL_RUNNING' if snap.get('toolActive') else
                'COMPOSER_NOT_READY' if not snap.get('composerReady') else
                'COMPOSER_NOT_EMPTY' if snap.get('composerEmpty') is not True else
                'TEXT_NOT_STABLE' if stable_seconds<STABLE_SECONDS else 'WAITING_COMPLETION_EVIDENCE')
        if time.monotonic()>=next_report:
            diagnostic['reason']=reason
            report('PENDING',reason);next_report=time.monotonic()+10
        time.sleep(.5)
    report('TIMEOUT',diagnostic.get('reason','COMPLETION_NOT_VERIFIED'))
    return 'Timeout',last,last_root


GEMINI_REFERENCE_DOMAINS = []


def citations(driver, root):
    if root is None:
        return [], 'Không có phần trả lời để trích nguồn'
    data = driver.execute_script(CITATION_JS, root) or {}
    links = []
    for raw in data.get('urls', []):
        parsed = urlparse(str(raw))
        if parsed.scheme in ('http','https') and parsed.netloc and str(raw) not in links:
            links.append(str(raw))
    if data.get('mayHaveSources') and not links:
        return [], 'Cần xác minh nguồn (nguồn trong popup/ẩn)'
    return links, ('Đã trích xuất liên kết hiển thị' if links else 'Không phát hiện link nguồn hiển thị')


def _safe_fragment(value: str):
    return re.sub(r'[^\w.-]+', '_',value, flags=re.UNICODE)[:65].strip('._') or 'job'


def _set_windows_dpi_awareness():
    if os.name != 'nt':
        return
    import ctypes
    try:
        ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        try: ctypes.windll.user32.SetProcessDPIAware()
        except Exception: pass


def _full_window_capture(driver):
    """Windows capture only if foreground HWND uniquely matches this tab title."""
    if os.name != 'nt':
        raise RuntimeError('Full Chrome screenshot chỉ hỗ trợ trên Windows')
    import ctypes
    from ctypes import wintypes
    from PIL import ImageGrab
    _set_windows_dpi_awareness()
    user32=ctypes.windll.user32
    user32.GetForegroundWindow.restype = wintypes.HWND
    user32.SetForegroundWindow.argtypes = [wintypes.HWND]
    user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
    user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.c_void_p]
    user32.EnumWindows.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    hwnd=smart_capture.chrome_hwnd(driver)
    user32.IsIconic.argtypes = [wintypes.HWND]
    if user32.IsIconic(hwnd):
        user32.ShowWindow(hwnd,9)
    user32.SetForegroundWindow(hwnd)
    time.sleep(.4)
    if user32.GetForegroundWindow()!=hwnd:
        raise RuntimeError('Chrome không phải cửa sổ foreground, từ chối chụp nhầm')
    rect=(ctypes.c_long*4)()
    if not user32.GetWindowRect(hwnd, rect):
        raise RuntimeError('Không đọc được kích thước cửa sổ Chrome')
    left,top,right,bottom=[int(x) for x in rect]
    if right-left<350 or bottom-top<250:
        raise RuntimeError('Chrome window invalid size')
    image=ImageGrab.grab(bbox=(left,top,right,bottom),all_screens=True)
    if user32.GetForegroundWindow()!=hwnd:
        image.close()
        raise RuntimeError('Foreground đã thay đổi trong lúc chụp')
    return image


def _capture_view(driver, root, keywords: tuple[str,...], path: Path, *, absent: bool = False, prompt_root=None, prompt_first=False, highlight_script=None):
    """Save fresh verified evidence, then restore all scroll/zoom/overlay state."""
    if root is None:
        raise RuntimeError('Không có câu trả lời đã xác minh để chụp')
    path.parent.mkdir(parents=True, exist_ok=True)
    expected_tab = driver.current_window_handle
    try:
        driver.execute_script('window.__ggHighlight?.dispose();')
        if not absent:
            marks=driver.execute_script(highlight_script or HIGHLIGHT_JS,root,list(keywords),True) or {}
            if not ACTIVE_RUN_OPTIONS.keyword_box:
                driver.execute_script("if(window.__ggHighlight)window.__ggHighlight.layer.style.opacity='0';")
            if not marks.get('valid') or not marks.get('count'):
                raise RuntimeError('Không định vị được keyword đã đếm')
        # Activate before measuring. Restoring a maximized window AFTER layout
        # measurement can replace Gemini's responsive answer nodes.
        try:
            import ctypes
            from ctypes import wintypes
            hwnd=smart_capture.chrome_hwnd(driver)
            user32=ctypes.windll.user32
            user32.IsIconic.argtypes=[wintypes.HWND]
            user32.ShowWindow.argtypes=[wintypes.HWND,ctypes.c_int]
            user32.SetForegroundWindow.argtypes=[wintypes.HWND]
            if user32.IsIconic(hwnd):user32.ShowWindow(hwnd,9)
            user32.SetForegroundWindow(hwnd)
        except Exception as error:
            log(f'Foreground trước căn ảnh: {type(error).__name__}')
        prepared=smart_capture.prepare(driver,root,prompt_root,prompt_first=prompt_first)
        from selenium.webdriver.common.action_chains import ActionChains
        try:
            ActionChains(driver).move_by_offset(0,0).perform()
        except Exception:
            pass
        if driver.current_window_handle != expected_tab:
            raise RuntimeError('Tab đã thay đổi trước khi chụp')
        try:
            # Share the actual GPT Win32 capture/crop/taskbar implementation.
            from .gpt_style_capture import capture_gpt_style
            img, mode = capture_gpt_style(driver, draw_clock_box=ACTIVE_RUN_OPTIONS.clock_box)
        except Exception as error:
            from PIL import Image
            from io import BytesIO
            log(f'Ảnh viewport dự phòng (không có Chrome/taskbar): {error}')
            img=Image.open(BytesIO(driver.get_screenshot_as_png())).convert('RGB')
            mode='VIEWPORT_ONLY'
        # Never accept geometry that changed while acquiring screen pixels.
        verified=driver.execute_script(smart_capture.ALIGN_JS,root,prompt_root,False,prompt_first) or {}
        if (not verified.get('valid') or driver.current_window_handle != expected_tab
                or verified.get('geometry') != prepared.get('geometry')):
            img.close()
            log('CAPTURE_LAYOUT ' + json.dumps({'before':prepared,'after':verified},ensure_ascii=False))
            raise RuntimeError('Bố cục/tab không còn hợp lệ sau chụp')
        temporary=path.with_name(path.stem+'.'+uuid.uuid4().hex+'.tmp.png')
        try:
            img.save(temporary,format='PNG')
            img.close()
            smart_capture.validate_image(temporary)
            os.replace(temporary,path)
        finally:
            img.close()
            temporary.unlink(missing_ok=True)
        return [str(path.resolve())],mode
    finally:
        try:
            driver.execute_script(smart_capture.RESTORE_JS)
        except Exception as error:
            log(f'Khôi phục zoom/scroll: {error}')



def capture(driver, root, keywords: tuple[str,...], path: Path, *, absent: bool = False, prompt_root=None, highlight_script=None):
    """One image: fit question and match down to 75%, then prioritize the match."""
    log('CĂN ẢNH | ' + ('Ưu tiên câu hỏi (không có từ khóa)' if absent else
        'Cố gắng lấy câu hỏi và từ khóa; nếu không vừa ở 75% thì ưu tiên từ khóa'))
    return _capture_view(driver, root, keywords, path, absent=absent,
                         prompt_root=prompt_root, prompt_first=absent, **({"highlight_script":highlight_script} if highlight_script is not None else {}))


def upload_imgbb(path: str, api_key: str) -> str:
    if not api_key:
        return ''
    import requests
    data=base64.b64encode(Path(path).read_bytes()).decode('ascii')
    response=requests.post('https://api.imgbb.com/1/upload',data={'key':api_key,'image':data},timeout=45)
    response.raise_for_status()
    payload=response.json()
    if not payload.get('success'):
        raise RuntimeError('ImgBB không xác nhận upload thành công')
    key = 'url_viewer' if ACTIVE_RUN_OPTIONS.link_type == 'viewer' else 'url'
    url = str((payload.get('data') or {}).get(key) or '')
    if not url:
        raise RuntimeError(f'ImgBB không trả về trường {key}')
    return url


def run_job(driver, job: Job, previous: dict, tab: str, profile: AIProfile,
            pictures_dir: Path, stop_file: Path | None, api_key: str) -> dict:
    log(f'CHUYỂN TAB | {job.provider} | Row {job.excel_row} | Check {job.check_index}')
    driver.switch_to.window(tab)
    log(f'ĐỌC CÂU TRẢ LỜI | {job.provider} | Row {job.excel_row} | Check {job.check_index}')
    state, answer, root = wait_answer(driver,job.provider,previous,stop_file)
    # Frozen-generation timeouts are terminal for this attempt. Re-polling the
    # same frozen tab wastes time; Resume will send a fresh conversation.
    stalled = previous.get('_diagnostic', {}).get('reason') == 'GENERATION_STALLED'
    if state in ('Timeout', 'Lỗi nền tảng') and not stalled and not stop_requested(stop_file):
        log(f'Retry quan sát cùng tab (2/2): {job.provider} dòng {job.excel_row}; không gửi lại')
        state, answer, root = wait_answer(driver,job.provider,previous,stop_file,timeout=60)
    result = dict(profile=profile.name,status=state,answer=answer,
                  conversation_url=safe_url(driver),capture_status='Chưa chụp')
    if state!='Hoàn tất':
        result['error'] = ('Nền tảng xác nhận đã hết lượt trên user này; chờ chuyển user.'
                           if state == QUOTA_STATUS else
                           'Chưa xác minh câu trả lời hoàn tất; ' + json.dumps(previous.get('_diagnostic',{}),ensure_ascii=False))
        return result
    if not job.keywords:
        result.update(status='Thiếu keyword',error='Chưa có keyword (UI hoặc Excel cũ)')
        return result
    data=driver.execute_script(HIGHLIGHT_JS,root,list(job.keywords),False) or {}
    if not data.get('valid'):
        result.update(status='Lỗi DOM',error='Không xác minh được vùng nội dung câu trả lời')
        return result
    counts=data['counts']
    count=sum(counts.values())
    matched=[key for key in job.keywords if counts.get(key,0)]
    result.update(status='Xuất hiện' if count else 'Không xuất hiện',count=count,
                  matched=matched,keyword_counts=counts,answer=data.get('text',answer))
    try:
        return finish_evidence(driver,job,root,result,pictures_dir,api_key,stop_file)
    except Exception as error:
        result.update(capture_status='Lỗi',error=f'Ảnh/nguồn: {type(error).__name__}: {error}')
        return result


def finish_evidence(driver, job, root, result, pictures_dir, api_key, stop_file):
    try:
        if job.provider == 'gemini':
            from features.gemini_checker.source_links import extract_links
            links, note = extract_links(driver, job.prompt, GEMINI_REFERENCE_DOMAINS)
        else:
            links,note=citations(driver,root)
        result.update(links=links,source_note=note)
    except Exception as error:
        result.update(source_note='Cần xác minh nguồn',error=f'Citation: {error}')
    images=[];remote=[];modes=''
    for attempt in range(2):
        if stop_requested(stop_file):
            result.update(capture_status='Lỗi',error='Dừng trước chụp; kết quả keyword được giữ')
            break
        try:
            current=snapshot(driver,job.provider)
            latest=(current.get('items') or [{}])[-1]
            if latest.get('root') is not None:
                if normalize(latest.get('text','')).split()!=normalize(result.get('answer','')).split():
                    raise RuntimeError('Nội dung câu trả lời thay đổi trước khi chụp')
                root=latest['root']
            prompt_root=driver.execute_script(
                FIND_PROMPT_JS,root,PROVIDERS[job.provider]['prompt'],job.prompt)
            picture=pictures_dir/f'{job.provider}_row{job.excel_row}_check{job.check_index}_{uuid.uuid4().hex[:12]}.png'
            images,modes=capture(driver,root,tuple(result.get('matched') or job.keywords),picture,
                                 absent=not bool(result.get('count')),prompt_root=prompt_root)
            result['capture_status']='Đã xác minh'
            break
        except Exception as error:
            log(f'CAPTURE_RETRY {attempt+1}/2: {type(error).__name__}: {error}')
            if attempt==1:
                result['capture_status']='Lỗi'
                result['error']=(result.get('error','')+'; Ảnh: '+str(error)).strip('; ')
    for image in images if api_key else []:
        try:
            remote.append(upload_imgbb(image,api_key))
        except Exception as error:
            # Do not log requests' payloads (API key); local evidence is retained.
            result['error']=(result.get('error','')+'; ImgBB: '+type(error).__name__).strip('; ')
    result.update(images=images,remote_images=remote,evidence=modes)
    return result


def resume_evidence(driver, job, profile, output, pictures_dir, stop_file, api_key):
    row=output.positions[job.key]
    values=[output.sheet.cell(row,i).value for i in range(1,21)]
    result=dict(profile=str(values[5] or profile.name),status=values[6],count=int(values[7] or 0),
        matched=[key for key in job.keywords if key in str(values[8] or '')],answer=str(values[9] or ''),
        links=str(values[10] or '').splitlines(),source_note=str(values[11] or ''),
        keyword_counts=json.loads(values[18] or '{}'),conversation_url=str(values[19] or ''),capture_status='Lỗi')
    url=result['conversation_url']
    host=urlparse(url).hostname
    if host not in ('gemini.google.com','grok.com') or urlparse(url).path in ('','/','/app'):
        result['error']='Resume ảnh: không có URL hội thoại; giữ kết quả keyword, không gửi lại prompt'
        return result
    driver.get(url)
    state,answer,root=wait_answer(driver,job.provider,{'count':0,'items':[]},stop_file,timeout=45)
    if state!='Hoàn tất' or normalize(answer).split()!=normalize(result['answer']).split():
        result['error']='Resume ảnh: hội thoại chưa tải xong hoặc khác câu trả lời đã lưu'
        return result
    try:
        return finish_evidence(driver,job,root,result,pictures_dir,api_key,stop_file)
    except Exception as error:
        result.update(capture_status='Lỗi',error=f'Resume ảnh: {type(error).__name__}: {error}')
        return result


def _new_job_tab(driver, job: Job, *, reuse_initial: bool = False):
    if not reuse_initial or getattr(driver,'_toolseo_preserve_tabs',False) is True:
        driver.switch_to.new_window('tab')
    tab=driver.current_window_handle
    driver.get(PROVIDERS[job.provider]['url'])
    if is_login_page(driver):
        raise RuntimeError('Yêu cầu đăng nhập')
    return tab


def _release_job_tab(driver, tab: str | None) -> None:
    """Close a processed tab but keep one window for the NEXT batch on the same user."""
    if not tab:
        return
    try:
        handles = list(driver.window_handles)
        if tab not in handles:
            return
        driver.switch_to.window(tab)
        if len(handles) > 1:
            driver.close()
            driver.switch_to.window(next(handle for handle in handles if handle != tab))
        else:
            driver.get('about:blank')
    except Exception as error:
        log(f'Không dọn được tab {tab}: {type(error).__name__}: {error}')


def _runtime_progress(driver, job, profile, output, tab, previous):
    def progress(state, answer, evidence):
        actual=output.runtime(job)['state'] or 'SUBMISSION_UNCERTAIN'
        if state!='PENDING':actual=state
        output.save_runtime(job,profile=profile.name,state=actual,tab=tab,
            answer=answer if answer else None,url=safe_tab_url(driver,tab),evidence=evidence)
    previous['_job_id']=f'{job.provider}_row{job.excel_row}_check{job.check_index}'
    previous['_progress']=progress
    return progress


def _preserve_or_release(driver, job, output, tab):
    # An unverified check will be resubmitted on a NEW conversation at Resume.
    # Keeping an uncertain old tab open indefinitely is unnecessary.
    _release_job_tab(driver,tab)


def conversation_url_valid(url,provider):
    parsed=urlparse(url)
    return parsed.scheme=='https' and parsed.hostname==('grok.com' if provider=='grok' else 'gemini.google.com') and bool(re.fullmatch(r'/c/[^/]+/?' if provider=='grok' else r'/app/[^/]+/?',parsed.path))


def run_batch(driver, jobs: list[Job], profile: AIProfile, output: ExcelCheckpoint,
              pictures_dir: Path, stop_file: Path | None, api_key: str) -> bool:
    launched=[];exhausted=False
    output._batch_attempted_keys = set()
    for job in jobs:
        if stop_requested(stop_file) or exhausted:break
        if output.valid_done(job):continue
        tab=None
        output._batch_attempted_keys.add(job.key)
        output.begin_fresh_attempt(job, profile=profile.name)
        def transition(state, before, info, job=job):
            output.save_runtime(job,profile=profile.name,state=state,tab=tab,
                sent_at=info.get('sent_at',''),baseline=before,url=safe_tab_url(driver,tab),evidence=info,
                status='Chưa gửi' if state=='NOT_SENT' else 'Đang theo dõi')
            log(f'SUBMISSION | {job.provider}_row{job.excel_row}_check{job.check_index} | {state} | '+json.dumps(info,ensure_ascii=False))
        try:
            tab=_new_job_tab(driver,job,reuse_initial=not launched)
            before=submit(driver,job.provider,job.prompt,on_transition=transition)
            launched.append((job,tab,before))
            emit_ui_event('sent',row=job.excel_row,provider=job.provider,check_index=job.check_index,
                profile=profile.name,tab=len(launched),batch_size=len(jobs))
        except CheckpointError:
            driver._toolseo_preserve_tabs=True
            raise
        except QuotaReached as error:
            exhausted=True
            output.update(job,profile=profile.name,status=QUOTA_STATUS,error=str(error),conversation_url=safe_tab_url(driver,tab))
            output.save_runtime(job,profile=profile.name,state='QUOTA',tab=tab,evidence={'message':str(error)})
            emit_result_event(output,job);_release_job_tab(driver,tab)
        except Exception as error:
            state=output.runtime(job)['state'] or 'NOT_SENT'
            if state in ('SUBMITTING','SUBMITTED','SUBMISSION_UNCERTAIN'):
                # Never close an ambiguously dispatched tab at this point.
                before={'count':0,'items':[],'_submission_state':'SUBMISSION_UNCERTAIN'}
                try:before.update(json.loads(output.runtime(job)['baseline'] or '{}'))
                except (TypeError,ValueError):pass
                launched.append((job,tab,before))
                output.save_runtime(job,profile=profile.name,state='SUBMISSION_UNCERTAIN',tab=tab,
                    url=safe_tab_url(driver,tab),evidence={'reason':str(error)},status='Chưa xác minh')
            else:
                output.save_runtime(job,profile=profile.name,state='NOT_SENT',tab=tab,
                    evidence={'reason':str(error)},status='Chưa gửi')
                emit_result_event(output,job);_release_job_tab(driver,tab)
            log(f'LỖI GỬI | {job.provider}_row{job.excel_row}_check{job.check_index} | {error}')
    for number,(job,tab,before) in enumerate(launched,1):
        saved=False
        progress=_runtime_progress(driver,job,profile,output,tab,before)
        try:
            if stop_requested(stop_file):
                driver.switch_to.window(tab)
                try:
                    current=snapshot(driver,job.provider)
                    partial=str((current.get('items') or [{}])[-1].get('text') or '')
                except Exception:partial=before.get('_last_answer','')
                progress('STOPPED',partial,stop_evidence(stop_file))
                output.save_runtime(job,profile=profile.name,state='STOPPED',status='Đã dừng')
            else:
                result=run_job(driver,job,before,tab,profile,pictures_dir,stop_file,api_key)
                # Only use data from THIS attempt (begin_fresh_attempt removed
                # everything from prior failed checks before submission).
                row=output.positions[job.key]
                result['answer']=result.get('answer') or str(output.sheet.cell(row,10).value or '')
                result['conversation_url']=result.get('conversation_url') or str(output.sheet.cell(row,20).value or '')
                output.update(job,**result)
                state=('ANSWER_COMPLETE' if result['status'] in DONE else 'QUOTA' if result['status']==QUOTA_STATUS else
                    'STOPPED' if result['status']=='Đã dừng' else 'TIMEOUT' if result['status']=='Timeout' else 'SUBMISSION_UNCERTAIN')
                output.save_runtime(job,profile=profile.name,state=state)
                exhausted |= state=='QUOTA'
            saved=True
            emit_result_event(output,job)
            emit_ui_event('processed',provider=job.provider,row=job.excel_row,processed=number,batch_size=len(launched))
            log(f'ĐÃ LƯU | {job.provider}_row{job.excel_row}_check{job.check_index}')
        except CheckpointError:
            driver._toolseo_preserve_tabs=True
            raise
        except Exception as error:
            output.save_runtime(job,profile=profile.name,state='SUBMISSION_UNCERTAIN',tab=tab,
                url=safe_tab_url(driver,tab),answer=before.get('_last_answer') or None,
                evidence={'reason':str(error)},status='Chưa xác minh')
            saved=True;emit_result_event(output,job)
            log(f'LỖI ĐỌC | {job.provider}_row{job.excel_row}_check{job.check_index} | {error}')
        finally:
            if saved:_preserve_or_release(driver,job,output,tab)
    return exhausted


def resume_observation(driver,job,profile,output,pictures_dir,stop_file,api_key):
    row=output.positions[job.key]
    url=str(output.sheet.cell(row,20).value or '')
    if not conversation_url_valid(url,job.provider):
        output.save_runtime(job,profile=profile.name,state='SUBMISSION_UNCERTAIN',
            evidence={'reason':'NO_CONVERSATION_URL_MANUAL_REVIEW'},status='Chưa xác minh')
        log(f'RESUME | {job.provider}_row{job.excel_row}_check{job.check_index} | thiếu URL; không gửi lại')
        return
    driver.switch_to.new_window('tab');tab=driver.current_window_handle
    saved=False
    try:
        driver.get(url)
        before={'count':0,'items':[]}
        progress=_runtime_progress(driver,job,profile,output,tab,before)
        # Confirm the expected prompt is in this conversation before accepting an answer.
        deadline=time.monotonic()+20;prompt=None
        while time.monotonic()<deadline and not stop_requested(stop_file):
            try:
                snap=snapshot(driver,job.provider);item=(snap.get('items') or [{}])[-1]
                if item.get('root') is not None:
                    prompt=driver.execute_script(FIND_PROMPT_JS,item['root'],PROVIDERS[job.provider]['prompt'],job.prompt)
                    if prompt is not None:break
            except Exception:pass
            time.sleep(.5)
        if prompt is None:raise RuntimeError('RESUME_PROMPT_NOT_VERIFIED; không gửi lại')
        result=run_job(driver,job,before,tab,profile,pictures_dir,stop_file,api_key)
        result['answer']=result.get('answer') or str(output.sheet.cell(row,10).value or '')
        output.update(job,**result)
        state='ANSWER_COMPLETE' if result['status'] in DONE else 'STOPPED' if result['status']=='Đã dừng' else 'TIMEOUT'
        output.save_runtime(job,profile=profile.name,state=state)
        saved=True
    except CheckpointError:
        driver._toolseo_preserve_tabs=True
        raise
    except Exception as error:
        output.save_runtime(job,profile=profile.name,state='SUBMISSION_UNCERTAIN',url=url,
            evidence={'reason':str(error)},status='Chưa xác minh')
        saved=True
    finally:
        if saved:_preserve_or_release(driver,job,output,tab)


def _resume_captures(provider: str, output: ExcelCheckpoint, pending: list[Job],
                     root: Path, pictures_dir: Path, stop_file: Path | None,
                     api_key: str) -> None:
    """Capture evidence using the ORIGINAL conversation owner, never resubmit."""
    owners: dict[int, list[Job]] = {}
    for job in pending:
        if job.provider != provider or not (output.keyword_done(job) or output.needs_observation(job)):
            continue
        name = str(output.sheet.cell(output.positions[job.key], 6).value or '')
        match = re.fullmatch(r'AI User (\d{2})', name)
        if not match:
            log(f'RESUME ẢNH | dòng {job.excel_row}: không rõ user gốc, bỏ qua để tránh sai dữ liệu')
            continue
        owners.setdefault(int(match[1]), []).append(job)
    for number, jobs in owners.items():
        if stop_requested(stop_file):
            break
        profile = get_profile(root, number)
        try:
            with profile_lock(profile):
                driver = make_driver(profile)
                try:
                    for job in jobs:
                        if stop_requested(stop_file):
                            break
                        if output.keyword_done(job):
                            result = resume_evidence(driver, job, profile, output, pictures_dir, stop_file, api_key)
                            output.update(job, **result)
                        else:
                            resume_observation(driver, job, profile, output, pictures_dir, stop_file, api_key)
                        emit_result_event(output, job)
                except CheckpointError:
                    driver._toolseo_preserve_tabs=True
                    raise
                finally:
                    if getattr(driver,'_toolseo_preserve_tabs',False) is not True: driver.quit()
        except CheckpointError:
            raise
        except Exception as error:
            log(f'LỖI resume ảnh {profile.name}: {type(error).__name__}: {error}')


def _unprocessed_after_quota(jobs: list[Job], output: ExcelCheckpoint) -> list[Job]:
    """Only explicit quota rejections and never-dispatched jobs move to next user."""
    attempted = getattr(output, '_batch_attempted_keys', None)
    pending = []
    for job in jobs:
        if output.valid_done(job):
            continue
        status = str(output.sheet.cell(output.positions[job.key], 7).value or '')
        state = output.runtime(job)['state']
        # Resume rows may still carry an OLD failed/uncertain status when quota
        # interrupts dispatch before reaching them in this batch.
        untouched = attempted is not None and job.key not in attempted
        if (untouched or status == QUOTA_STATUS or state == 'NOT_SENT'
                or (not status and not state)):
            pending.append(job)
    return pending


def scheduled_batches(output, pending, profiles, tabs):
    """Capture-only resumes must reuse the account that owns the conversation."""
    for number,batch in provider_batches(pending,profiles,tabs):
        ordinary=[]
        for job in batch:
            if output.keyword_done(job):
                if ordinary:
                    yield number,ordinary
                    ordinary=[]
                name=str(output.sheet.cell(output.positions[job.key],6).value or '')
                match=re.fullmatch(r'AI User (\d{2})',name)
                owner=int(match[1]) if match and 1<=int(match[1])<=10 else number
                yield owner,[job]
            else:ordinary.append(job)
        if ordinary:yield number,ordinary



def create_and_save_overviews(output: ExcelCheckpoint, api_key: str, *, upload: bool, providers=None) -> list[dict]:
    """Build true screenshot contact sheets, with bounded images per page.

    Each provider has independent overview pages, <=20 captures/page to avoid
    a huge PIL image for 100 checks/prompt. Screenshots retain their original
    pixels in their individual files; thumbnails are explicitly overview only.
    Resume replaces the overview index, not source evidence/checkpoint rows.
    """
    from PIL import Image, ImageDraw, ImageOps

    output_dir = output.path.parent / (output.path.stem + '_Overview' if providers else 'Gemini_Grok_Overview')
    tiles = []
    for job in output.jobs:
        row = output.positions[job.key]
        image_path = str(output.sheet.cell(row, 13).value or '').splitlines()
        if not image_path:
            continue
        path = Path(image_path[0])
        if not path.is_file():
            continue
        # Ignore any unverified local image; don't upload misleading evidence.
        try:
            smart_capture.validate_image(path)
        except Exception:
            continue
        tiles.append((job, path, str(output.sheet.cell(row, 7).value or ''),
                      int(output.sheet.cell(row, 8).value or 0)))

    if not tiles:
        return []
    output_dir.mkdir(parents=True, exist_ok=True)
    records = []
    for provider in (providers or ('gemini', 'grok')):
        chosen = [item for item in tiles if item[0].provider == provider]
        for start in range(0, len(chosen), 20):
            group = chosen[start:start + 20]
            page_number = start // 20 + 1
            columns = 2 if len(group) > 1 else 1
            rows = (len(group) + columns - 1) // columns
            width, height, label_height, margin = 560, 350, 34, 12
            canvas = Image.new('RGB',
                (columns * width + (columns + 1) * margin,
                 rows * (height + label_height) + (rows + 1) * margin), 'white')
            try:
                draw = ImageDraw.Draw(canvas)
                for i, (job, path, status, count) in enumerate(group):
                    x = margin + (i % columns) * (width + margin)
                    y = margin + (i // columns) * (height + label_height + margin)
                    with Image.open(path) as image:
                        preview = ImageOps.pad(image.convert('RGB'), (width, height),
                            method=Image.Resampling.LANCZOS, color='white')
                    try:
                        canvas.paste(preview, (x, y + label_height))
                    finally:
                        preview.close()
                    # ASCII label: works even if the bundled PIL font lacks Vietnamese.
                    label = (f'{provider.upper()}  Row {job.excel_row}  '
                             f'Check {job.check_index}  Hits {count}  '
                             f'{"FOUND" if status == "Xuất hiện" else "NOT FOUND"}')
                    draw.rectangle((x, y, x + width - 1, y + label_height - 1),
                                   outline='black', width=1)
                    draw.text((x + 8, y + 9), label, fill='black')
                    draw.rectangle((x, y + label_height, x + width - 1,
                                    y + label_height + height - 1), outline='black', width=2)
                path = output_dir / f'{provider}_overview_{page_number:03d}.png'
                canvas.save(path, format='PNG')
            finally:
                canvas.close()
            remote, error = '', ''
            if upload:
                if not api_key:
                    error = 'Chưa cấu hình API key ImgBB; chỉ lưu overview local'
                else:
                    try:
                        remote = upload_imgbb(str(path), api_key)
                    except Exception as exc:
                        error = f'{type(exc).__name__}: {exc}'[:1000]
            records.append({'provider': provider, 'page': page_number, 'n': len(group),
                            'path': str(path.resolve()), 'remote': remote, 'error': error})
            log(f'OVERVIEW | {provider.upper()} | {path} | '
                f'ImgBB: {remote or error or "Không yêu cầu upload"}')
    ws = output.book['Overview'] if 'Overview' in output.book.sheetnames else output.book.create_sheet('Overview')
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)
    ws.append(['Nền tảng', 'Trang', 'Số ảnh', 'Ảnh overview local', 'URL ImgBB', 'Ghi chú'])
    for cell in ws[1]:
        cell.font = Font(color='FFFFFF', bold=True)
        cell.fill = PatternFill('solid', fgColor='18245A')
    for record in records:
        ws.append([record['provider'].title(), record['page'], record['n'],
                   record['path'], record['remote'], record['error']])
        for col in (4, 5, 6):
            ws.cell(ws.max_row, col).data_type = 's'
    for column, width in {'A': 18, 'B': 12, 'C': 12, 'D': 90, 'E': 65, 'F': 65}.items():
        ws.column_dimensions[column].width = width
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:F{ws.max_row}'
    output.save()
    emit_ui_event('overview', images=[record['path'] for record in records],
                  links=[record['remote'] for record in records if record['remote']])
    return records


def run_checks(args) -> int:
    """Exhaust the FIRST selected account, fail over only on confirmed quota.

    The order of selection is meaningful. Each provider begins with user #1
    because Gemini and Grok quotas are independent. Gemini must finish before
    Grok starts. Completed checks and previous screenshots are never resent.
    """
    global GEMINI_REFERENCE_DOMAINS
    from features.chatgpt_checker.engine import normalize_reference_domain
    GEMINI_REFERENCE_DOMAINS = list(dict.fromkeys(normalize_reference_domain(value)
        for value in getattr(args, 'reference_domain_value', []) if str(value).strip()))
    providers = list(dict.fromkeys(p.strip() for p in args.providers.split(',') if p.strip()))
    if not providers or any(p not in PROVIDERS for p in providers):
        raise ValueError('Chỉ hỗ trợ gemini,grok')
    _set_windows_dpi_awareness()
    profiles = parse_profiles(args.profiles)
    if not 1 <= args.tabs <= 10:
        raise ValueError('Số tab phải từ 1 tới 10')
    checks = int(getattr(args, 'checks_per_prompt', 1))
    if not 1 <= checks <= 100:
        raise ValueError('Check / prompt phải từ 1 đến 100')
    configure_runtime(
        link_type=getattr(args, 'link_type', 'direct'),
        upload_overview=getattr(args, 'upload_overview', False),
        clock_box=not getattr(args, 'no_clock_box', False),
        keyword_box=not getattr(args, 'no_keyword_box', False),
    )
    jobs = load_jobs(Path(args.input), args.sheet, args.start_row, args.prompt_col,
                     args.keyword_col, providers, getattr(args, 'keyword_value', None), checks)
    if not jobs:
        raise ValueError('Không tìm thấy prompt hợp lệ trong Excel')
    output = ExcelCheckpoint(Path(args.output), jobs, args.resume)
    pending = output.pending()
    completed, counts = progress_counts(output)
    emit_ui_event('started', total=len(jobs), completed=completed, counts=counts,
                  pending=len(pending), provider_progress=output.provider_progress())
    log(f'Tổng {len(jobs)} lượt check / {len({j.excel_row for j in jobs})} prompt | {checks} check/prompt | Chưa hoàn thành {len(pending)} | '
        f'{len(profiles)} AI User dự phòng theo thứ tự | {args.tabs} tab/batch')
    stop_file = Path(args.stop_file) if args.stop_file else None
    pic_dir = Path(args.output).parent / ('_'.join(p.title() for p in providers) + '_Screenshots')
    api_key = os.environ.get('TOOLSEO_GG_IMGBB_KEY', '').strip()
    root = Path(args.profile_root)
    batch_index = 0
    quota_exhausted = False

    for provider in ('gemini', 'grok'):
        if provider not in providers:
            continue
        if stop_requested(stop_file):
            break
        # On Resume, run EVERY failed/unfinished check from a NEW chat,
        # including keyword-confirmed rows whose screenshot is missing/broken.
        # Do not call _resume_captures: it reopens the old failed conversation.
        queue = [job for job in pending if job.provider == provider and
                 not output.valid_done(job)]
        if args.resume and queue:
            log(f'RESUME {provider.upper()} | {len(queue)} lượt chưa hoàn tất: '
                'mỗi lượt sẽ được gửi lại ở hội thoại MỚI; giữ nguyên lượt đã đạt')
        if not queue:
            continue
        log(f'BẮT ĐẦU {provider.upper()} | {len(queue)} lượt check / {len({j.excel_row for j in queue})} prompt | '
            f'ưu tiên {get_profile(root, profiles[0]).name}')
        for selected_index, number in enumerate(profiles):
            if stop_requested(stop_file) or not queue:
                break
            profile = get_profile(root, number)
            try:
                with profile_lock(profile):
                    driver = None
                    try:
                        for attempt in range(2):
                            try:
                                driver = make_driver(profile)
                                break
                            except Exception:
                                if attempt or stop_requested(stop_file):
                                    raise
                                log(f'Retry khởi tạo {profile.name} (2/2)')
                        while queue and not stop_requested(stop_file):
                            batch = queue[:args.tabs]
                            batch_index += 1
                            emit_ui_event('batch', profile=profile.name, tabs=len(batch),
                                          provider=provider, batch=batch_index)
                            log(f'{provider.upper()} | {profile.name} | '
                                f'batch {batch_index}: {len(batch)} tab')
                            output._batch_attempted_keys = None
                            reported_quota = bool(run_batch(driver, batch, profile, output,
                                                            pic_dir, stop_file, api_key))
                            hit_quota = any(
                                str(output.sheet.cell(output.positions[job.key], 7).value or '')
                                == QUOTA_STATUS for job in batch)
                            if reported_quota and not hit_quota:
                                raise RuntimeError('Worker báo hết lượt nhưng checkpoint không có thông báo giới hạn; từ chối chuyển user')
                            if hit_quota:
                                # Retry only explicitly rejected and unsent jobs.
                                # All completed and uncertain submitted rows remain
                                # in the checkpoint and are never sent a second time.
                                queue = _unprocessed_after_quota(batch, output) + queue[len(batch):]
                                break
                            queue = queue[len(batch):]
                        else:
                            hit_quota = False
                    except CheckpointError:
                        if driver is not None: driver._toolseo_preserve_tabs=True
                        raise
                    finally:
                        if driver is not None and getattr(driver,'_toolseo_preserve_tabs',False) is not True:
                            try: driver.quit()
                            except Exception: pass
            except CheckpointError:
                raise
            except Exception as error:
                traceback.print_exc()
                log(f'LỖI {profile.name} | {provider}: {type(error).__name__}: {error}')
                # A browser/profile error is not proof that quota was reached.
                # Stop instead of silently switching and resubmitting prompts.
                emit_ui_event('profile_error', provider=provider, profile=profile.name,
                              message=str(error))
                queue = list(queue)
                quota_exhausted = True
                break

            if stop_requested(stop_file) or not queue:
                break
            if hit_quota:
                if selected_index + 1 < len(profiles):
                    upcoming = get_profile(root, profiles[selected_index + 1]).name
                    log(f'CHUYỂN USER | {provider.upper()} | {profile.name} hết lượt '
                        f'→ {upcoming} | còn {len(queue)} lượt check')
                    emit_ui_event('profile_switch', provider=provider, previous=profile.name,
                                  next=upcoming, remaining=len(queue), reason='Giới hạn lượt')
                else:
                    quota_exhausted = True
                    log(f'ĐÃ HẾT USER | {provider.upper()} | '
                        f'{len(profiles)} AI User đã hết lượt, còn {len(queue)} lượt check. '
                        'Dừng an toàn; dùng Resume khi tài khoản có lại lượt.')
                    emit_ui_event('quota_exhausted', provider=provider,
                                  profile=profile.name, remaining=len(queue))
                continue
            # A non-quota error should never switch user automatically.
            if queue:
                quota_exhausted = True
                log(f'LỖI LỊCH CHẠY | {provider.upper()} | còn {len(queue)} lượt check '
                    'nhưng chưa xác nhận giới hạn; không tự chuyển user.')
            break
        if quota_exhausted or stop_requested(stop_file):
            break

    try:
        create_and_save_overviews(output, api_key, upload=ACTIVE_RUN_OPTIONS.upload_overview)
    except CheckpointError:
        raise
    except Exception as error:
        log(f'OVERVIEW | Không tạo được ảnh tổng: {type(error).__name__}: {error}')
    remaining = len(output.pending())
    completed, counts = progress_counts(output)
    emit_ui_event('summary', total=len(jobs), completed=completed, counts=counts,
                  remaining=remaining)
    log(f'Kết thúc: {len(jobs)-remaining}/{len(jobs)} lượt xác minh. Excel: {output.path}')
    return 0 if remaining == 0 else 2


def find_chrome_binary() -> Path:
    """Find real Chrome binary; avoid relying on Selenium to sign into Google."""
    import shutil
    candidates=[]
    override=os.environ.get('TOOLSEO_CHROME_BINARY','').strip()
    if override:candidates.append(Path(override))
    for envname in ('PROGRAMFILES','PROGRAMFILES(X86)','LOCALAPPDATA'):
        base=os.environ.get(envname,'').strip()
        if base:candidates.append(Path(base)/'Google'/'Chrome'/'Application'/'chrome.exe')
    binary=shutil.which('chrome.exe') or shutil.which('chrome')
    if binary:candidates.append(Path(binary))
    for candidate in candidates:
        if candidate.is_file():return candidate.resolve()
    raise FileNotFoundError('Không tìm thấy chrome.exe; hãy cài Google Chrome hoặc đặt TOOLSEO_CHROME_BINARY')


def login_profile(args) -> int:
    """Sign in through NORMAL Chrome, then reuse exactly that directory in Selenium.

    Google can disallow sign-in in automated browsers. We do not attempt to bypass
    that restriction; onboarding is a manual, non-automated Chrome login.
    """
    import subprocess
    _set_windows_dpi_awareness()
    login_providers=getattr(args,'providers','gemini,grok')
    profile=get_profile(Path(args.profile_root),args.login_user)
    finish=Path(args.finish_file)
    if finish.exists():finish.unlink()
    with profile_lock(profile):
        chrome=find_chrome_binary()
        proc=subprocess.Popen([str(chrome), f'--user-data-dir={profile.path}',
                               '--profile-directory=Default','--no-first-run','--new-window',
                               *[PROVIDERS[p]['url'] for p in login_providers.split(',') if p in PROVIDERS]])
        log(f'ĐĂNG NHẬP CHROME THƯỜNG | {profile.name} | {profile.path}')
        log(f'Đăng nhập thủ công {login_providers}, ĐÓNG toàn bộ cửa sổ Chrome AI User này, rồi bấm "Đã đóng Chrome — Lưu phiên".')
        while not finish.exists():
            time.sleep(1)
        # Chrome's own storage writes happen during normal closure, not while
        # copying cookies or while Selenium attaches to an active profile.
        if proc.poll() is None:
            log('Chrome AI User còn đang mở. Hãy đóng Chrome trước khi tiếp tục.')
            for _ in range(60):
                if proc.poll() is not None:break
                time.sleep(1)
        if proc.poll() is None:
            raise RuntimeError('Bạn cần đóng cửa sổ Chrome AI User trước khi Selenium dùng profile này; không tự kill Chrome.')
        log(f'Profile {profile.name} sẵn sàng cho Selenium. Không tạo user mới.')
    return 0


def make_parser():
    parser=argparse.ArgumentParser(description='Tool SEO / Gemini Selenium AI profiles')
    parser.add_argument('--login-user',type=int,default=0)
    parser.add_argument('--finish-file',default='')
    parser.add_argument('--profile-root',default=str(default_profile_root()))
    parser.add_argument('--input',default='')
    parser.add_argument('--output',default='')
    parser.add_argument('--sheet',default='')
    parser.add_argument('--start-row',type=int,default=2)
    parser.add_argument('--prompt-col',type=int,default=1)
    parser.add_argument('--keyword-col',type=int,default=2,help='Chỉ dùng tương thích CLI cũ; UI nhập keyword trực tiếp')
    parser.add_argument('--keyword-value',action='append',default=[],help='Keyword trực tiếp từ UI, lặp lại được')
    parser.add_argument('--profiles',default='1')
    parser.add_argument('--tabs',type=int,default=3)
    parser.add_argument('--checks-per-prompt',type=int,default=1,
                        help='Số lượt gửi độc lập mỗi prompt, 1–100 (UI mặc định 10)')
    parser.add_argument('--link-type',choices=('viewer','direct'),default='direct',
                        help='Loại link ImgBB xuất vào Excel')
    parser.add_argument('--upload-overview',action='store_true',
                        help='Upload ảnh overview lên ImgBB khi có API key')
    parser.add_argument('--no-keyword-box',action='store_true',
                        help='Không khoanh đỏ từ khóa trên ảnh Gemini/Grok; vẫn đếm từ khóa')
    parser.add_argument('--no-clock-box',action='store_true',
                        help='Không khoanh đỏ ngày giờ Windows')
    parser.add_argument('--reference-domain-value', action='append', default=[], help='Website lấy link nguồn Gemini; để trống lấy tất cả website ngoài')
    parser.add_argument('--providers',default='gemini')
    parser.add_argument('--stop-file',default='')
    parser.add_argument('--resume',action='store_true')
    return parser


def main(argv=None) -> int:
    for stream in (sys.stdout,sys.stderr):
        try:stream.reconfigure(encoding='utf-8',errors='backslashreplace')
        except (AttributeError,OSError,ValueError):pass
    args=make_parser().parse_args(argv)
    try:
        if 'grok' in [value.strip().casefold() for value in args.providers.split(',')]:
            raise ValueError('Module Grok đã được gỡ khỏi ToolSEO.')
        if args.login_user:
            if not args.finish_file:raise ValueError('Missing --finish-file')
            return login_profile(args)
        if not args.input or not args.output:raise ValueError('Thiếu --input / --output')
        if args.tabs<1 or args.tabs>10:raise ValueError('Tab phải từ 1 đến 10')
        if not 1 <= args.checks_per_prompt <= 100:
            raise ValueError('Check / prompt phải từ 1 đến 100')
        return run_checks(args)
    except Exception as error:
        log(f'LỖI: {type(error).__name__}: {error}')
        import traceback
        traceback.print_exc()
        return 2


if __name__=='__main__':
    raise SystemExit(main())

