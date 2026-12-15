"""Download ChatGPT Excel evidence into prompt-named folders."""
from __future__ import annotations
import argparse
import csv
from datetime import datetime
from html.parser import HTMLParser
import io
import json
import os
from pathlib import Path
import re
import time
from urllib.parse import urljoin, urlparse

from openpyxl import load_workbook
from PIL import Image
import requests

EVENT_PREFIX = 'LIGHTSHOT_EVENT:'
MAX_BYTES = 25 * 1024 * 1024


def emit(event, **data):
    print(EVENT_PREFIX + json.dumps(dict(event=event, **data), ensure_ascii=False), flush=True)


def safe_name(text, limit=60):
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', str(text))
    text = re.sub(r'\s+', ' ', text).strip(' .')[:limit].rstrip(' .') or 'Prompt'
    if re.fullmatch(r'(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?', text, re.I):
        text = '_' + text
    return text


def inspect_workbook(path):
    """Read column labels without assuming Excel exported dimension metadata."""
    from openpyxl.utils import get_column_letter
    book = load_workbook(path, data_only=False, read_only=False)
    try:
        return [dict(name=sheet.title, rows=sheet.max_row,
                     columns=[dict(index=i, label=f'{get_column_letter(i)} — ' +
                                   str(sheet.cell(1, i).value or '(không có tiêu đề)').replace('\n', ' ')[:80],
                                   header=str(sheet.cell(1, i).value or '').strip())
                              for i in range(1, sheet.max_column+1)])
                for sheet in book if sheet.sheet_state == 'visible']
    finally:
        book.close()


def column_index(value):
    from openpyxl.utils import column_index_from_string
    try:
        index = int(value) if str(value).isdigit() else column_index_from_string(str(value).strip().upper())
    except (TypeError, ValueError):
        raise ValueError('Cột phải là chữ A, B, C… hoặc số thứ tự cột.') from None
    if not 1 <= index <= 16384:
        raise ValueError('Số cột nằm ngoài giới hạn Excel.')
    return index


def read_tasks(path, sheet_name=None, prompt_column=None, image_column=None, start_row=2):
    book = load_workbook(path, data_only=False, read_only=False)
    try:
        if not isinstance(start_row, int) or not 1 <= start_row <= 1048576:
            raise ValueError('Dòng bắt đầu phải từ 1 đến 1048576.')
        explicit = prompt_column is not None or image_column is not None
        if explicit and (prompt_column is None or image_column is None):
            raise ValueError('Hãy chọn cả cột prompt và cột link ảnh.')
        if sheet_name is not None and sheet_name not in book.sheetnames:
            raise ValueError(f'Sheet không tồn tại: {sheet_name}')
        sheets = [book[sheet_name]] if sheet_name is not None else [s for s in book if s.sheet_state == 'visible']
        selected = None
        for sheet in sheets:
            if explicit:
                pc, ic = column_index(prompt_column), column_index(image_column)
                if pc == ic:
                    raise ValueError('Cột prompt và cột link ảnh phải khác nhau.')
                if max(pc, ic) > sheet.max_column:
                    raise ValueError('Cột đã chọn không tồn tại trong sheet.')
                selected = sheet, pc, ic
                break
            headers = {str(c.value or '').strip().casefold(): c.column for c in sheet[1]}
            if 'prompt' in headers and 'url ảnh' in headers:
                selected = sheet, headers['prompt'], headers['url ảnh']
                break
        if selected is None:
            raise ValueError('Không tìm thấy hai cột Prompt và URL ảnh. Hãy chọn sheet, cột prompt và cột link ảnh.')
        sheet, pc, ic = selected
        tasks = []
        for row in range(start_row, sheet.max_row + 1):
            prompt = str(sheet.cell(row, pc).value or '').strip()
            if not prompt:
                continue
            cell = sheet.cell(row, ic)
            value = str(cell.value or '')
            if cell.hyperlink and cell.hyperlink.target:
                value += '\n' + cell.hyperlink.target
            seen = set()
            links = []
            for line in value.splitlines():
                number = re.match(r'^\s*(\d+)\s*[.)]', line)
                if number and not re.search(r'https?://', line) and re.search(r'không có (?:url|link)|no (?:url|link)', line, re.I):
                    key = (int(number.group(1)), '')
                    if key not in seen:
                        seen.add(key)
                        links.append(key)
                for raw in re.findall(r'https?://[^\s<>"\')]+', line):
                    url = raw.rstrip('.,;')
                    # A cell hyperlink can duplicate its visible URL. Preserve
                    # separately numbered checks even when they share an image.
                    check = int(number.group(1)) if number else len(links)+1
                    key = (check, url)
                    if key not in seen and not (not number and any(u == url for _, u in links)):
                        seen.add(key)
                        links.append(key)
            for ordinal, (check, url) in enumerate(links or [(0, '')], 1):
                tasks.append(dict(row=row, prompt=prompt, check=check, ordinal=ordinal, url=url))
        if not tasks:
            raise ValueError('Excel không có prompt để tải ảnh.')
        return tasks
    finally:
        book.close()


class ImagePage(HTMLParser):
    def __init__(self):
        super().__init__()
        self.screenshot = ''
        self.og = ''

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == 'img' and (a.get('id') == 'screenshot-image' or 'screenshot-image' in a.get('class', '').split()):
            self.screenshot = a.get('src', '') or a.get('data-src', '')
        if tag == 'meta' and (a.get('property') or a.get('name', '')).lower() == 'og:image':
            self.og = a.get('content', '')


class DownloadPaused(RuntimeError):
    pass


def fetch(session, url, referer=''):
    if urlparse(url).scheme not in ('http', 'https'):
        raise ValueError('Link ảnh phải dùng HTTP hoặc HTTPS.')
    for retry in range(3):
        try:
            with session.get(url, headers={'Referer': referer} if referer else {},
                             timeout=(10, 30), stream=True) as response:
                if response.status_code in (403, 429):
                    raise DownloadPaused(f'HTTP {response.status_code}: dịch vụ chặn hoặc giới hạn; dừng tải. {url}')
                response.raise_for_status()
                chunks, length = [], 0
                for chunk in response.iter_content(65536):
                    length += len(chunk)
                    if length > MAX_BYTES:
                        raise ValueError('Ảnh/trang vượt giới hạn 25 MB.')
                    chunks.append(chunk)
                return b''.join(chunks), response.headers.get('Content-Type', ''), response.url
        except (requests.Timeout, requests.ConnectionError):
            if retry == 2:
                raise
        except requests.HTTPError as error:
            if error.response is None or error.response.status_code < 500 or retry == 2:
                raise
        time.sleep(retry + 1)


def download(session, url):
    raw, content_type, final_url = fetch(session, url)
    if 'html' in content_type.lower() or raw.lstrip().lower().startswith((b'<!doctype', b'<html')):
        page = ImagePage()
        page.feed(raw.decode('utf-8', errors='replace'))
        image_url = page.screenshot or page.og
        if not image_url:
            raise ValueError('Không tìm thấy ảnh trong trang; link có thể đã hết hạn hoặc cần xác minh.')
        image_url = urljoin(final_url, image_url)
        # Prefer screenshot-image, never silently save the Lightshot logo.
        if not page.screenshot:
            host = (urlparse(image_url).hostname or '').lower()
            if host not in {'img.lightshot.app', 'image.prntscr.com', 'i.imgur.com', 'i.ibb.co'}:
                raise ValueError('Trang không cung cấp URL ảnh bằng chứng hợp lệ.')
        raw, _, _ = fetch(session, image_url, final_url)
    with Image.open(io.BytesIO(raw)) as image:
        fmt = image.format
        image.verify()
    ext = {'PNG': '.png', 'JPEG': '.jpg', 'WEBP': '.webp', 'GIF': '.gif',
           'BMP': '.bmp', 'TIFF': '.tiff'}.get(fmt)
    if not ext:
        raise ValueError('Định dạng ảnh không được hỗ trợ.')
    return raw, ext


def save_report(folder, records):
    temp = folder/'ket_qua_tai_anh.csv.tmp'
    with temp.open('w', encoding='utf-8-sig', newline='') as stream:
        fields = ['row', 'prompt', 'check', 'url', 'status', 'file', 'error']
        writer = csv.DictWriter(stream, fieldnames=fields, extrasaction='ignore')
        writer.writeheader()
        for record in records:
            # Keep Excel from interpreting arbitrary prompt text as formulas.
            writer.writerow({k: ("'"+v if isinstance(v, str) and v.startswith(('=', '+', '-', '@')) else v)
                             for k, v in record.items() if k in fields})
    os.replace(temp, folder/'ket_qua_tai_anh.csv')


def run(excel, output, stop_file=None, *, sheet_name=None, prompt_column=None, image_column=None,
        start_row=2, resume=None, retry_failed=False):
    import sys
    from .resume import run as resumable_run
    return resumable_run(sys.modules[__name__], excel, output, stop_file,
        sheet_name=sheet_name, prompt_column=prompt_column, image_column=image_column,
        start_row=start_row, resume=resume, retry_failed=retry_failed)


def main(argv=None):
    parser = argparse.ArgumentParser(description='Tải ảnh Lightshot / ImgBB từ Excel đầu ra ChatGPT theo prompt.')
    parser.add_argument('--excel', required=False, type=Path)
    parser.add_argument('--output', required=False, type=Path)
    parser.add_argument('--stop-file', type=Path)
    parser.add_argument('--sheet', help='Tên sheet cần đọc')
    parser.add_argument('--prompt-column', help='Cột prompt: A/B/C hoặc số cột')
    parser.add_argument('--image-column', help='Cột link ảnh: A/B/C hoặc số cột')
    parser.add_argument('--start-row', type=int, default=2, help='Dòng dữ liệu đầu tiên, mặc định 2')
    parser.add_argument('--resume', type=Path, help='Thư mục lượt tải cũ')
    parser.add_argument('--retry-failed', action='store_true', help='Chỉ tải lại ảnh lỗi trong thư mục Resume')
    args = parser.parse_args(argv)
    try:
        return run(args.excel, args.output, args.stop_file, sheet_name=args.sheet,
                   prompt_column=args.prompt_column, image_column=args.image_column, start_row=args.start_row,
                   resume=args.resume, retry_failed=args.retry_failed)
    except Exception as error:
        emit('error', error=str(error))
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
