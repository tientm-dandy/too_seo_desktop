"""Slug URL mapping engine integrated from the user's map_slug_final.py.

The Level 1/Level 2 mapping, context-checking, QA output, rich-text and ordering
are kept from the supplied source. Only CLI/UI integration, output protection
and progress events were added. No Chrome / ChatGPT screenshot logic is changed.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
import shutil
from datetime import datetime
from pathlib import Path

import re
import html
import unicodedata
from urllib.parse import unquote, urlparse

from openpyxl import load_workbook, Workbook
from openpyxl.styles import (
    Alignment,
    PatternFill,
    Font,
    Border,
    Side,
)
from openpyxl.utils import get_column_letter

# Rich text: dùng để tô đỏ riêng phần slug trong URL cũ
try:
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    RICH_TEXT_SUPPORTED = True
except Exception:
    RICH_TEXT_SUPPORTED = False


# ============================================================
# CẤU HÌNH
# ============================================================

INPUT_FILE = "migrate_dot_4_final.xlsx"

# File mapping chính
OUTPUT_FILE = "output_mapping_4_final.xlsx"

# File QA thứ 2:
# Bây giờ chứa TOÀN BỘ kết quả:
# - MAP ĐÚNG
# - SLUG ĐÚNG / PATH SAI hoặc cần kiểm tra
# - KHÔNG TÌM THẤY
QA_OUTPUT_FILE = "slug_dung_path_sai_4_final.xlsx"

DOMAIN = "https://www.mbbank.com.vn"
START_ROW = 2


# ============================================================
# CẤU TRÚC CỘT FILE INPUT
# ============================================================

OLD_URL_COL = 1              # A = URL cũ
OLD_SLUG_COL = 2             # B = Slug cũ

NEW_URL_COL = 3              # C = URL mới
NEW_SLUG_COL = 4             # D = Slug mới

MAP_LEVEL1_COL = 5           # E = Map slug cũ - Cấp 1
MAP_LEVEL2_COL = 6           # F = Map slug cũ - Cấp 2
LEVEL2_DUPLICATE_COL = 7     # G = Danh sách URL trùng - Cấp 2


# ============================================================
# HÀM XỬ LÝ URL
# ============================================================

def get_url_path(url_value):
    """
    Chuyển full URL hoặc path về path thuần.

    Ví dụ:
        https://www.mbbank.com.vn/a/b/slug/2065?x=1
        -> a/b/slug/2065
    """

    if url_value is None:
        return ""

    value = str(url_value).strip()

    if not value:
        return ""

    # URL decode nhiều lần
    previous = None
    while previous != value:
        previous = value
        value = unquote(value)

    value = html.unescape(value)
    value = unicodedata.normalize("NFKC", value)

    if value.lower().startswith("http://") or value.lower().startswith("https://"):
        parsed = urlparse(value)
        value = parsed.path

    value = value.split("?")[0]
    value = value.split("#")[0]

    return value.strip("/")


def get_raw_url_path(url_value):
    """
    Lấy path GỐC, giữ nguyên URL-encoding.
    Dùng cho rich text để tô đỏ đúng segment slug trong URL cũ.
    """

    if url_value is None:
        return ""

    value = str(url_value).strip()

    if not value:
        return ""

    if value.lower().startswith("http://") or value.lower().startswith("https://"):
        parsed = urlparse(value)
        value = parsed.path

    value = value.split("?")[0]
    value = value.split("#")[0]

    return value.strip("/")


def extract_last_segment(url_value):
    """
    Fallback lấy segment cuối URL.
    """

    path = get_url_path(url_value)

    if not path:
        return ""

    return path.split("/")[-1]


def get_real_slug(slug_cell_value, url_cell_value):
    """
    Nếu ô Slug là text bình thường -> dùng trực tiếp.

    Nếu ô Slug là formula Excel:
        =IFERROR(...)
        __xludf.DUMMYFUNCTION(...)

    thì fallback lấy segment cuối URL.
    """

    if slug_cell_value is not None:
        value = str(slug_cell_value).strip()

        if value and not value.startswith("="):
            return value

    return extract_last_segment(url_cell_value)


# ============================================================
# NORMALIZE CHUNG
# ============================================================

def normalize_text(value):
    """
    Chuẩn hóa khác biệt kỹ thuật.
    KHÔNG xóa timestamp.
    """

    if value is None:
        return ""

    value = str(value).strip()

    if not value:
        return ""

    # URL decode nhiều lần
    previous = None
    while previous != value:
        previous = value
        value = unquote(value)

    value = html.unescape(value)
    value = unicodedata.normalize("NFKC", value)
    value = value.lower().strip()

    replacements = {
        "“": "",
        "”": "",
        "„": "",
        '"': "",
        "'": "",
        "‘": "",
        "’": "",

        "–": "-",
        "—": "-",
        "−": "-",

        "_": "-",

        "(": "",
        ")": "",
        "[": "",
        "]": "",
        "{": "",
        "}": "",
    }

    for old_char, new_char in replacements.items():
        value = value.replace(old_char, new_char)

    value = re.sub(r"\s+", "-", value)
    value = re.sub(r"-+", "-", value)

    return value


# ============================================================
# TIMESTAMP
# ============================================================

def remove_timestamp(value):
    """
    Xóa timestamp ở cuối chuỗi.

    Hỗ trợ:
        YYYY-M-D-H-M-S
        YYYY-M-D-H-M
    """

    if not value:
        return ""

    # YYYY-M-D-H-M-S
    value = re.sub(
        r"-20\d{2}"
        r"-\d{1,2}"
        r"-\d{1,2}"
        r"-\d{1,2}"
        r"-\d{1,2}"
        r"-\d{1,2}$",
        "",
        value
    )

    # YYYY-M-D-H-M
    value = re.sub(
        r"-20\d{2}"
        r"-\d{1,2}"
        r"-\d{1,2}"
        r"-\d{1,2}"
        r"-\d{1,2}$",
        "",
        value
    )

    return value.strip("-")


# ============================================================
# NORMALIZE SLUG
# ============================================================

def normalize_slug_level1(value):
    """
    Level 1:
    - chuẩn hóa kỹ thuật
    - GIỮ timestamp
    - exact match 100%
    """

    value = normalize_text(value)

    if not value:
        return ""

    value = re.sub(
        r"[^\w\-/À-ỹ]",
        "",
        value,
        flags=re.UNICODE
    )

    value = re.sub(r"-+", "-", value)

    return value.strip("-")


def normalize_slug_level2(value):
    """
    Level 2:
    - Level 1
    - xóa timestamp cuối
    """

    return remove_timestamp(
        normalize_slug_level1(value)
    )


# ============================================================
# NORMALIZE SEGMENT URL
# ============================================================

def normalize_segment_level1(value):
    """
    Normalize 1 segment URL, giữ timestamp.
    """

    value = normalize_text(value)

    if not value:
        return ""

    value = re.sub(
        r"[^\w\-À-ỹ]",
        "",
        value,
        flags=re.UNICODE
    )

    value = re.sub(r"-+", "-", value)

    return value.strip("-")


def normalize_segment_level2(value):
    """
    Normalize 1 segment URL + bỏ timestamp.
    """

    return remove_timestamp(
        normalize_segment_level1(value)
    )


# ============================================================
# TÌM VỊ TRÍ SLUG TRONG URL
# ============================================================

def find_slug_position(url_value, slug_value, level=1):
    """
    Tìm đúng segment slug trong URL.

    Ví dụ:
        /a/b/slug/2065

    Slug:
        slug

    -> tìm đúng "slug", không nhầm 2065.
    """

    path = get_url_path(url_value)

    if not path:
        return None, []

    parts = path.split("/")

    if level == 1:
        target_slug = normalize_slug_level1(slug_value)
        segment_normalizer = normalize_segment_level1
    else:
        target_slug = normalize_slug_level2(slug_value)
        segment_normalizer = normalize_segment_level2

    if not target_slug:
        return None, parts

    for i in range(len(parts) - 1, -1, -1):

        current = segment_normalizer(parts[i])

        if current == target_slug:
            return i, parts

    return None, parts


# ============================================================
# LẤY /a/b/ HOẶC /a/ NGAY TRƯỚC SLUG
# ============================================================

def get_context_before_slug(url_value, slug_value, level=1):
    """
    Lấy tối đa 2 segment NGAY TRƯỚC slug.

    /x/y/a/b/slug
    -> context_two = ("a", "b")
    -> context_one = ("b",)

    /a/slug
    -> ("a",), ("a",)

    /slug
    -> (), ()
    """

    slug_index, parts = find_slug_position(
        url_value,
        slug_value,
        level=level
    )

    if slug_index is None:
        return tuple(), tuple()

    if level == 1:
        normalizer = normalize_segment_level1
    else:
        normalizer = normalize_segment_level2

    before = []

    for part in parts[:slug_index]:

        normalized = normalizer(part)

        if normalized:
            before.append(normalized)

    if not before:
        return tuple(), tuple()

    context_one = tuple(before[-1:])

    if len(before) >= 2:
        context_two = tuple(before[-2:])
    else:
        context_two = tuple(before)

    return context_two, context_one


def context_to_text(context_two, context_one):
    """
    Hiển thị context dễ đọc:
    ưu tiên /a/b/, nếu không thì /a/.
    """

    if context_two:
        return "/" + "/".join(context_two) + "/"

    if context_one:
        return "/" + "/".join(context_one) + "/"

    return "/"


# ============================================================
# CHECK URL CONTEXT
# ============================================================

def filter_candidates_by_url_context(
    new_url,
    new_slug,
    candidates,
    level=1
):
    """
    Sau khi Slug đã match:

    1. Ưu tiên exact match 2 segment /a/b/ trước slug.
    2. Nếu không có kết quả thì fallback exact match /a/.
    3. Không fuzzy.
    4. Không contains.
    """

    new_two, new_one = get_context_before_slug(
        new_url,
        new_slug,
        level=level
    )

    # --------------------------------------------------------
    # ƯU TIÊN /a/b/
    # --------------------------------------------------------

    matches_two = []

    if len(new_two) >= 2:

        for candidate in candidates:

            old_two, old_one = get_context_before_slug(
                candidate["url_original"],
                candidate["slug_original"],
                level=level
            )

            if len(old_two) >= 2 and old_two == new_two:
                matches_two.append(candidate)

        if matches_two:
            return matches_two

    # --------------------------------------------------------
    # FALLBACK /a/
    # --------------------------------------------------------

    matches_one = []

    if len(new_one) == 1:

        for candidate in candidates:

            old_two, old_one = get_context_before_slug(
                candidate["url_original"],
                candidate["slug_original"],
                level=level
            )

            if old_one == new_one:
                matches_one.append(candidate)

        if matches_one:
            return matches_one

    # --------------------------------------------------------
    # CẢ HAI KHÔNG CÓ CONTEXT
    # --------------------------------------------------------

    if not new_two and not new_one:

        no_context_matches = []

        for candidate in candidates:

            old_two, old_one = get_context_before_slug(
                candidate["url_original"],
                candidate["slug_original"],
                level=level
            )

            if not old_two and not old_one:
                no_context_matches.append(candidate)

        return no_context_matches

    return []


# ============================================================
# BUILD FULL URL CŨ
# ============================================================

def build_old_url(value):

    if value is None:
        return ""

    value = str(value).strip()

    if not value:
        return ""

    if value.startswith("http://") or value.startswith("https://"):
        return value

    if not value.startswith("/"):
        value = "/" + value

    return DOMAIN.rstrip("/") + value


def build_numbered_url_list(candidates):
    """
    Dùng cho file mapping chính cột G.
    File QA riêng sẽ bung từng URL ra thành từng dòng.
    """

    urls = []
    seen = set()

    for candidate in candidates:

        full_url = build_old_url(
            candidate["url_original"]
        )

        if full_url not in seen:
            seen.add(full_url)
            urls.append(full_url)

    return "\n".join(
        f"{index}. {url}"
        for index, url in enumerate(urls, start=1)
    )


# ============================================================
# RICH TEXT: TÔ ĐỎ PHẦN SLUG TRONG URL CŨ
# ============================================================

def find_raw_slug_segment(url_value, slug_value, level=1):
    """
    Tìm segment GỐC trong URL (giữ URL-encoding)
    tương ứng với slug đã normalize.
    """

    raw_path = get_raw_url_path(url_value)

    if not raw_path:
        return ""

    raw_parts = raw_path.split("/")

    if level == 1:
        target = normalize_slug_level1(slug_value)
        normalizer = normalize_segment_level1
    else:
        target = normalize_slug_level2(slug_value)
        normalizer = normalize_segment_level2

    for part in reversed(raw_parts):

        if normalizer(part) == target:
            return part

    return ""


def set_url_cell_with_slug_highlight(
    cell,
    url_value,
    slug_value,
    level=1
):
    """
    Tô đỏ + bold riêng segment slug tìm thấy trong URL cũ.
    Nếu rich text không được hỗ trợ thì ghi URL bình thường.
    """

    full_url = build_old_url(url_value)

    if not full_url:
        cell.value = ""
        return

    raw_slug_segment = find_raw_slug_segment(
        url_value,
        slug_value,
        level=level
    )

    if (
        not RICH_TEXT_SUPPORTED
        or not raw_slug_segment
        or raw_slug_segment not in full_url
    ):
        cell.value = full_url
        return

    start = full_url.find(raw_slug_segment)
    end = start + len(raw_slug_segment)

    prefix = full_url[:start]
    slug_text = full_url[start:end]
    suffix = full_url[end:]

    red_font = InlineFont(
        color="FF0000",
        b=True
    )

    rich_value = CellRichText()

    if prefix:
        rich_value.append(prefix)

    rich_value.append(
        TextBlock(
            red_font,
            slug_text
        )
    )

    if suffix:
        rich_value.append(suffix)

    cell.value = rich_value


# ============================================================
# QA RECORD HELPERS
# ============================================================

def candidate_identity(candidate):
    """
    ID đơn giản để so candidate đã match hay chưa.
    """

    return (
        candidate.get("row"),
        str(candidate.get("url_original")),
        str(candidate.get("slug_original")),
    )


def add_qa_candidate_record(
    qa_records,
    status,
    priority,
    level,
    new_row,
    new_url,
    new_slug,
    normalized_new_slug,
    total_slug_candidates,
    candidate,
    path_result,
):
    """
    Thêm 1 candidate URL cũ thành 1 dòng QA riêng.
    """

    if level == "Level 1":
        level_number = 1
    else:
        level_number = 2

    new_two, new_one = get_context_before_slug(
        new_url,
        new_slug,
        level=level_number
    )

    old_two, old_one = get_context_before_slug(
        candidate["url_original"],
        candidate["slug_original"],
        level=level_number
    )

    if level_number == 1:
        old_slug_norm = normalize_slug_level1(
            candidate["slug_original"]
        )
    else:
        old_slug_norm = normalize_slug_level2(
            candidate["slug_original"]
        )

    qa_records.append({
        "priority": priority,
        "status": status,
        "level": level,
        "new_row": new_row,

        "new_slug": new_slug,
        "new_slug_norm": normalized_new_slug,
        "new_url": new_url,
        "new_context": context_to_text(
            new_two,
            new_one
        ),

        "candidate_count": total_slug_candidates,

        "old_db_row": candidate["row"],
        "old_slug": candidate["slug_original"],
        "old_slug_norm": old_slug_norm,
        "old_url": candidate["url_original"],
        "old_context": context_to_text(
            old_two,
            old_one
        ),

        "path_result": path_result,
    })


def add_qa_not_found_record(
    qa_records,
    new_row,
    new_url,
    new_slug
):
    """
    Dòng KHÔNG TÌM THẤY: không có candidate Slug cũ.
    """

    qa_records.append({
        "priority": 3,
        "status": "KHÔNG TÌM THẤY",
        "level": "-",
        "new_row": new_row,

        "new_slug": new_slug,
        "new_slug_norm": normalize_slug_level2(new_slug),
        "new_url": new_url,
        "new_context": "",

        "candidate_count": 0,

        "old_db_row": "",
        "old_slug": "",
        "old_slug_norm": "",
        "old_url": "",
        "old_context": "",

        "path_result": "",
    })


# ============================================================
# LOAD FILE INPUT
# ============================================================

EVENT_PREFIX = "@@SLUG_EVENT@@"


def emit_event(event: str, **payload) -> None:
    print(EVENT_PREFIX + json.dumps({'event': event, **payload}, ensure_ascii=False), flush=True)


def make_unique_run_paths(
    input_path: str | Path,
    output_path: str | Path,
    qa_output_path: str | Path,
    *,
    run_tag: str | None = None,
) -> tuple[Path, Path]:
    """Generate two paired, unique XLSX names for one execution.

    The supplied paths are *base names* (and output directories). A shared
    microsecond timestamp is appended to both names, and an extra numeric
    suffix is used if those paths already exist. Existing files are untouched.
    """
    source = Path(input_path).expanduser().resolve()
    mapping_base = Path(output_path).expanduser().resolve()
    qa_base = Path(qa_output_path).expanduser().resolve()
    if mapping_base.suffix.lower() != '.xlsx' or qa_base.suffix.lower() != '.xlsx':
        raise ValueError('Cả hai đường dẫn output phải là .xlsx.')
    # Reject accidental selection of the source as an output base, even though
    # generating a timestamp would create a different final filename.
    if len({os.path.normcase(str(p)) for p in (source, mapping_base, qa_base)}) != 3:
        raise ValueError('Excel nguồn, mapping và QA phải dùng các đường dẫn khác nhau.')

    tag = run_tag or datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    for i in range(10000):
        suffix = tag if i == 0 else f'{tag}_{i:03d}'
        mapping = mapping_base.with_name(f'{mapping_base.stem}_{suffix}.xlsx')
        qa = qa_base.with_name(f'{qa_base.stem}_{suffix}.xlsx')
        if (not mapping.exists() and not qa.exists()
                and os.path.normcase(str(mapping)) != os.path.normcase(str(qa))):
            return mapping, qa
    raise FileExistsError('Không thể tạo tên kết quả mới không trùng trong 10.000 lần thử.')


def _atomic_save(workbook, destination: Path) -> None:
    """Write a complete XLSX then publish it without overwriting any file.

    Hard linking a saved temp XLSX onto the final name is atomic and fails if
    the final path is already occupied. For drives without hardlink support,
    exclusively create the output instead. Neither method changes an older run.
    """
    destination = destination.resolve()
    destination.parent.mkdir(parents=True, exist_ok=True)
    if destination.exists():
        raise FileExistsError(f'File kết quả đã tồn tại, không ghi đè: {destination}')
    fd, temporary_name = tempfile.mkstemp(prefix='.slug_tmp_', suffix='.xlsx', dir=destination.parent)
    os.close(fd)
    temporary = Path(temporary_name)
    try:
        workbook.save(temporary)
        try:
            os.link(temporary, destination)
        except FileExistsError:
            raise
        except OSError:
            # FAT / cloud-synced / shared locations may disallow hardlinks.
            created = False
            try:
                with destination.open('xb') as target:
                    created = True
                    with temporary.open('rb') as source:
                        shutil.copyfileobj(source, target)
            except Exception:
                if created:
                    destination.unlink(missing_ok=True)
                raise
    finally:
        temporary.unlink(missing_ok=True)


def run_mapping(input_path: str | Path,
                output_path: str | Path,
                qa_output_path: str | Path,
                domain: str = "https://www.mbbank.com.vn") -> dict:
    """Execute the original mapping algorithm once using explicit file paths."""
    global DOMAIN
    source = Path(input_path).expanduser().resolve()
    mapping = Path(output_path).expanduser().resolve()
    qa = Path(qa_output_path).expanduser().resolve()
    if not source.is_file() or source.suffix.lower() != '.xlsx':
        raise ValueError(f"File đầu vào không tồn tại hoặc không phải .xlsx: {source}")
    if mapping.suffix.lower() != '.xlsx' or qa.suffix.lower() != '.xlsx':
        raise ValueError("Hai file kết quả phải có định dạng .xlsx.")
    if len({os.path.normcase(str(p)) for p in (source, mapping, qa)}) != 3:
        raise ValueError("Đường dẫn input, mapping và QA phải khác nhau để không ghi đè dữ liệu gốc.")
    occupied = [p for p in (mapping, qa) if p.exists()]
    if occupied:
        raise FileExistsError('Không ghi đè các file kết quả đã tồn tại: ' + ', '.join(map(str, occupied)))
    domain = str(domain or '').strip().rstrip('/')
    if not domain.startswith(('https://', 'http://')):
        raise ValueError("Domain URL cũ phải bắt đầu bằng https:// hoặc http://.")
    parsed_domain = urlparse(domain)
    if not parsed_domain.netloc or parsed_domain.path not in ('', '/'):
        raise ValueError("Domain URL cũ chỉ được chứa scheme và hostname, không kèm path.")
    DOMAIN = domain
    INPUT_FILE = str(source)
    OUTPUT_FILE = str(mapping)
    QA_OUTPUT_FILE = str(qa)
    wb = load_workbook(INPUT_FILE)
    ws = wb.active
    total_new_rows = max(0, ws.max_row - START_ROW + 1)
    update_step = max(1, total_new_rows // 100)
    emit_event('started', total=total_new_rows, input_file=INPUT_FILE,
               mapping_file=OUTPUT_FILE, qa_file=QA_OUTPUT_FILE)


    print()
    print("=" * 80)
    print("ĐỌC FILE")
    print("=" * 80)

    print(f"Sheet: {ws.title}")
    print(f"Tổng dòng Excel: {ws.max_row:,}")


    # ============================================================
    # HEADER FILE MAPPING CHÍNH
    # ============================================================

    ws.cell(
        row=1,
        column=MAP_LEVEL1_COL
    ).value = "Map slug cũ - Cấp 1"

    ws.cell(
        row=1,
        column=MAP_LEVEL2_COL
    ).value = "Map slug cũ - Cấp 2"

    ws.cell(
        row=1,
        column=LEVEL2_DUPLICATE_COL
    ).value = "Danh sách URL trùng - Cấp 2"


    # ============================================================
    # ĐỌC TOÀN BỘ DỮ LIỆU CŨ
    # KHÔNG DEDUPE
    # ============================================================

    old_records = []
    old_raw_count = 0


    for row in range(START_ROW, ws.max_row + 1):

        old_url = ws.cell(
            row=row,
            column=OLD_URL_COL
        ).value

        old_slug_cell = ws.cell(
            row=row,
            column=OLD_SLUG_COL
        ).value

        if old_url is None or str(old_url).strip() == "":
            continue

        old_slug = get_real_slug(
            old_slug_cell,
            old_url
        )

        if not old_slug:
            continue

        old_raw_count += 1

        old_records.append({
            "url_original": old_url,
            "slug_original": old_slug,

            "slug_level1": normalize_slug_level1(old_slug),
            "slug_level2": normalize_slug_level2(old_slug),

            "row": row
        })


    print()
    print("=" * 80)
    print("DỮ LIỆU CŨ")
    print("=" * 80)

    print(f"Record cũ đọc được      : {old_raw_count:,}")


    # ============================================================
    # INDEX CHỈ THEO SLUG
    # ============================================================

    level1_slug_index = {}
    level2_slug_index = {}


    for item in old_records:

        if item["slug_level1"]:

            level1_slug_index.setdefault(
                item["slug_level1"],
                []
            ).append(item)

        if item["slug_level2"]:

            level2_slug_index.setdefault(
                item["slug_level2"],
                []
            ).append(item)


    # ============================================================
    # THỐNG KÊ
    # ============================================================

    total = 0

    level1_matched = 0
    level1_duplicate = 0
    level1_slug_found_path_failed = 0

    level2_matched = 0
    level2_duplicate = 0
    level2_slug_found_path_failed = 0

    not_found = 0
    empty = 0


    # ============================================================
    # QA: CHỨA TOÀN BỘ KẾT QUẢ
    # ============================================================

    qa_records = []


    # ============================================================
    # MAP DỮ LIỆU MỚI
    # ============================================================

    for row in range(START_ROW, ws.max_row + 1):

        if (row - START_ROW) % update_step == 0 or row == ws.max_row:
            emit_event('progress', processed=row - START_ROW + 1, total=total_new_rows)

        new_url = ws.cell(
            row=row,
            column=NEW_URL_COL
        ).value

        new_slug_cell = ws.cell(
            row=row,
            column=NEW_SLUG_COL
        ).value

        output1 = ws.cell(
            row=row,
            column=MAP_LEVEL1_COL
        )

        output2 = ws.cell(
            row=row,
            column=MAP_LEVEL2_COL
        )

        output2_duplicates = ws.cell(
            row=row,
            column=LEVEL2_DUPLICATE_COL
        )

        # Clear output cũ
        output1.value = ""
        output2.value = ""
        output2_duplicates.value = ""

        if new_url is None or str(new_url).strip() == "":
            empty += 1
            continue

        new_slug = get_real_slug(
            new_slug_cell,
            new_url
        )

        if not new_slug:
            empty += 1
            continue

        total += 1

        found_any_slug_candidate = False


        # ========================================================
        # LEVEL 1
        # ========================================================

        new_slug_level1 = normalize_slug_level1(
            new_slug
        )

        slug_candidates1 = level1_slug_index.get(
            new_slug_level1,
            []
        )

        if slug_candidates1:

            found_any_slug_candidate = True

            url_candidates1 = filter_candidates_by_url_context(
                new_url,
                new_slug,
                slug_candidates1,
                level=1
            )

            matched_ids = {
                candidate_identity(candidate)
                for candidate in url_candidates1
            }

            # ----------------------------------------------------
            # LEVEL 1 MAP ĐÚNG DUY NHẤT
            # ----------------------------------------------------

            if len(url_candidates1) == 1:

                selected = url_candidates1[0]

                output1.value = build_old_url(
                    selected["url_original"]
                )

                level1_matched += 1

                # Candidate đúng
                add_qa_candidate_record(
                    qa_records=qa_records,
                    status="MAP ĐÚNG",
                    priority=1,
                    level="Level 1",
                    new_row=row,
                    new_url=new_url,
                    new_slug=new_slug,
                    normalized_new_slug=new_slug_level1,
                    total_slug_candidates=len(slug_candidates1),
                    candidate=selected,
                    path_result="PATH KHỚP",
                )

                # Các candidate cùng slug nhưng URL/path sai
                for candidate in slug_candidates1:

                    if candidate_identity(candidate) == candidate_identity(selected):
                        continue

                    add_qa_candidate_record(
                        qa_records=qa_records,
                        status="SLUG ĐÚNG - PATH SAI",
                        priority=2,
                        level="Level 1",
                        new_row=row,
                        new_url=new_url,
                        new_slug=new_slug,
                        normalized_new_slug=new_slug_level1,
                        total_slug_candidates=len(slug_candidates1),
                        candidate=candidate,
                        path_result="PATH KHÔNG KHỚP",
                    )

                # Đã map Level 1 thì không chạy Level 2
                continue


            # ----------------------------------------------------
            # LEVEL 1: NHIỀU URL CÙNG KHỚP PATH
            # ----------------------------------------------------

            elif len(url_candidates1) > 1:

                output1.value = "Trùng dữ liệu Level 1"
                level1_duplicate += 1

                # Candidate có path khớp nhưng bị trùng
                for candidate in slug_candidates1:

                    if candidate_identity(candidate) in matched_ids:

                        status = "SLUG ĐÚNG - NHIỀU KẾT QUẢ"
                        path_result = "PATH KHỚP NHƯNG TRÙNG"

                    else:

                        status = "SLUG ĐÚNG - PATH SAI"
                        path_result = "PATH KHÔNG KHỚP"

                    add_qa_candidate_record(
                        qa_records=qa_records,
                        status=status,
                        priority=2,
                        level="Level 1",
                        new_row=row,
                        new_url=new_url,
                        new_slug=new_slug,
                        normalized_new_slug=new_slug_level1,
                        total_slug_candidates=len(slug_candidates1),
                        candidate=candidate,
                        path_result=path_result,
                    )

                # Level 1 đã có nhiều exact path -> không chạy Level 2
                continue


            # ----------------------------------------------------
            # LEVEL 1: SLUG ĐÚNG NHƯNG KHÔNG URL NÀO MATCH
            # ----------------------------------------------------

            else:

                level1_slug_found_path_failed += 1

                for candidate in slug_candidates1:

                    add_qa_candidate_record(
                        qa_records=qa_records,
                        status="SLUG ĐÚNG - PATH SAI",
                        priority=2,
                        level="Level 1",
                        new_row=row,
                        new_url=new_url,
                        new_slug=new_slug,
                        normalized_new_slug=new_slug_level1,
                        total_slug_candidates=len(slug_candidates1),
                        candidate=candidate,
                        path_result="PATH KHÔNG KHỚP",
                    )

                # Cho phép thử Level 2 tiếp


        # ========================================================
        # LEVEL 2
        # ========================================================

        new_slug_level2 = normalize_slug_level2(
            new_slug
        )

        slug_candidates2 = level2_slug_index.get(
            new_slug_level2,
            []
        )

        if slug_candidates2:

            found_any_slug_candidate = True

            url_candidates2 = filter_candidates_by_url_context(
                new_url,
                new_slug,
                slug_candidates2,
                level=2
            )

            matched_ids = {
                candidate_identity(candidate)
                for candidate in url_candidates2
            }

            # ----------------------------------------------------
            # LEVEL 2 MAP ĐÚNG DUY NHẤT
            # ----------------------------------------------------

            if len(url_candidates2) == 1:

                selected = url_candidates2[0]

                output2.value = build_old_url(
                    selected["url_original"]
                )

                level2_matched += 1

                # Candidate đúng
                add_qa_candidate_record(
                    qa_records=qa_records,
                    status="MAP ĐÚNG",
                    priority=1,
                    level="Level 2",
                    new_row=row,
                    new_url=new_url,
                    new_slug=new_slug,
                    normalized_new_slug=new_slug_level2,
                    total_slug_candidates=len(slug_candidates2),
                    candidate=selected,
                    path_result="PATH KHỚP",
                )

                # Các candidate khác
                for candidate in slug_candidates2:

                    if candidate_identity(candidate) == candidate_identity(selected):
                        continue

                    add_qa_candidate_record(
                        qa_records=qa_records,
                        status="SLUG ĐÚNG - PATH SAI",
                        priority=2,
                        level="Level 2",
                        new_row=row,
                        new_url=new_url,
                        new_slug=new_slug,
                        normalized_new_slug=new_slug_level2,
                        total_slug_candidates=len(slug_candidates2),
                        candidate=candidate,
                        path_result="PATH KHÔNG KHỚP",
                    )

                continue


            # ----------------------------------------------------
            # LEVEL 2: NHIỀU URL KHỚP
            # ----------------------------------------------------

            elif len(url_candidates2) > 1:

                output2.value = "Trùng dữ liệu Level 2"

                output2_duplicates.value = build_numbered_url_list(
                    url_candidates2
                )

                output2_duplicates.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

                level2_duplicate += 1

                # QA bung mỗi candidate thành một dòng
                for candidate in slug_candidates2:

                    if candidate_identity(candidate) in matched_ids:

                        status = "SLUG ĐÚNG - NHIỀU KẾT QUẢ"
                        path_result = "PATH KHỚP NHƯNG TRÙNG"

                    else:

                        status = "SLUG ĐÚNG - PATH SAI"
                        path_result = "PATH KHÔNG KHỚP"

                    add_qa_candidate_record(
                        qa_records=qa_records,
                        status=status,
                        priority=2,
                        level="Level 2",
                        new_row=row,
                        new_url=new_url,
                        new_slug=new_slug,
                        normalized_new_slug=new_slug_level2,
                        total_slug_candidates=len(slug_candidates2),
                        candidate=candidate,
                        path_result=path_result,
                    )

                continue


            # ----------------------------------------------------
            # LEVEL 2: SLUG ĐÚNG NHƯNG PATH SAI
            # ----------------------------------------------------

            else:

                level2_slug_found_path_failed += 1

                for candidate in slug_candidates2:

                    add_qa_candidate_record(
                        qa_records=qa_records,
                        status="SLUG ĐÚNG - PATH SAI",
                        priority=2,
                        level="Level 2",
                        new_row=row,
                        new_url=new_url,
                        new_slug=new_slug,
                        normalized_new_slug=new_slug_level2,
                        total_slug_candidates=len(slug_candidates2),
                        candidate=candidate,
                        path_result="PATH KHÔNG KHỚP",
                    )


        # ========================================================
        # KHÔNG TÌM THẤY
        # ========================================================

        output2.value = "Không tìm thấy"
        not_found += 1

        # Chỉ thêm nhóm KHÔNG TÌM THẤY nếu không có Slug candidate nào
        if not found_any_slug_candidate:

            add_qa_not_found_record(
                qa_records=qa_records,
                new_row=row,
                new_url=new_url,
                new_slug=new_slug
            )


    # ============================================================
    # SAVE FILE MAPPING CHÍNH
    # ============================================================

    _atomic_save(wb, Path(OUTPUT_FILE))


    # ============================================================
    # SẮP XẾP QA
    # ============================================================

    # ------------------------------------------------------------
    # XÁC ĐỊNH NHỮNG DÒNG DỮ LIỆU MỚI CÓ CẢ LEVEL 1 VÀ LEVEL 2
    #
    # Đây là nhóm ƯU TIÊN CAO NHẤT.
    # Tất cả record của cùng một URL mới sẽ được đặt cạnh nhau:
    #
    #   Level 1
    #   Level 1 candidate tiếp theo (nếu có)
    #   Level 2
    #   Level 2 candidate tiếp theo (nếu có)
    #
    # Sau đó mới đến:
    #   MAP ĐÚNG
    #   SLUG ĐÚNG / PATH SAI
    #   KHÔNG TÌM THẤY
    # ------------------------------------------------------------

    levels_by_new_row = {}

    for item in qa_records:

        new_row = item["new_row"]
        level = item["level"]

        if new_row not in levels_by_new_row:
            levels_by_new_row[new_row] = set()

        if level in ("Level 1", "Level 2"):
            levels_by_new_row[new_row].add(level)


    dual_level_rows = {
        new_row
        for new_row, levels in levels_by_new_row.items()
        if "Level 1" in levels and "Level 2" in levels
    }


    def status_order(status):
        """
        Thứ tự trạng thái cho nhóm thông thường.
        """

        order = {
            "MAP ĐÚNG": 1,
            "SLUG ĐÚNG - NHIỀU KẾT QUẢ": 2,
            "SLUG ĐÚNG - PATH SAI": 3,
            "KHÔNG TÌM THẤY": 4,
        }

        return order.get(status, 9)


    def level_order(level):
        """
        Level 1 luôn đứng ngay trước Level 2.
        """

        order = {
            "Level 1": 1,
            "Level 2": 2,
            "-": 3,
        }

        return order.get(level, 9)


    def qa_sort_key(item):
        """
        THỨ TỰ ƯU TIÊN MỚI

        NHÓM 0 - CAO NHẤT:
            Dữ liệu mới có CẢ Level 1 và Level 2.

            Các record cùng new_row được gom cạnh nhau.
            Trong cùng new_row:
                Level 1 trước
                Level 2 sau

        NHÓM 1:
            MAP ĐÚNG

        NHÓM 2:
            SLUG ĐÚNG - NHIỀU KẾT QUẢ

        NHÓM 3:
            SLUG ĐÚNG - PATH SAI

        NHÓM 4:
            KHÔNG TÌM THẤY
        """

        new_row = item["new_row"]

        old_row_sort = (
            item["old_db_row"]
            if isinstance(item["old_db_row"], int)
            else 999999999
        )

        # ========================================================
        # ƯU TIÊN CAO NHẤT:
        # Cùng một dữ liệu mới có cả Level 1 + Level 2
        # ========================================================

        if new_row in dual_level_rows:

            return (
                0,                          # nhóm cao nhất
                new_row,                    # gom cùng URL mới cạnh nhau
                level_order(item["level"]), # Level 1 -> Level 2
                status_order(item["status"]),
                old_row_sort
            )

        # ========================================================
        # CÁC RECORD CÒN LẠI:
        # MAP -> cần kiểm tra -> path sai -> không tìm thấy
        # ========================================================

        return (
            status_order(item["status"]),
            new_row,
            level_order(item["level"]),
            old_row_sort,
            0
        )


    qa_records.sort(key=qa_sort_key)


    # ============================================================
    # TẠO FILE QA THỨ 2
    # ============================================================

    qa_wb = Workbook()
    qa_ws = qa_wb.active
    qa_ws.title = "QA toàn bộ"


    # ============================================================
    # CỘT QA - SẮP XẾP DỄ ĐỌC
    # ============================================================

    qa_headers = [
        "Nhóm ưu tiên",                # A
        "Trạng thái",                  # B
        "Level",                       # C
        "Row dữ liệu mới",             # D

        "Slug mới",                    # E
        "Slug mới sau chuẩn hóa",      # F

        "URL mới",                     # G
        "Context URL mới",             # H

        "Số candidate cùng Slug",      # I

        "Row DB cũ",                   # J
        "Slug cũ candidate",           # K
        "Slug cũ sau chuẩn hóa",       # L

        "URL cũ candidate",            # M
        "Context URL cũ",              # N

        "Kết quả kiểm tra path",       # O
    ]


    for col, header in enumerate(qa_headers, start=1):

        cell = qa_ws.cell(
            row=1,
            column=col
        )

        cell.value = header


    # ============================================================
    # MÀU SẮC
    # ============================================================

    # Status
    STATUS_STYLES = {

        "MAP ĐÚNG": {
            "fill": "C6EFCE",
            "font": "006100",
        },

        "SLUG ĐÚNG - NHIỀU KẾT QUẢ": {
            "fill": "FFF2CC",
            "font": "9C6500",
        },

        "SLUG ĐÚNG - PATH SAI": {
            "fill": "F4CCCC",
            "font": "9C0006",
        },

        "KHÔNG TÌM THẤY": {
            "fill": "E7E6E6",
            "font": "666666",
        },
    }


    # Level
    LEVEL_STYLES = {

        "Level 1": {
            "fill": "D9EAF7",
            "font": "1F4E78",
        },

        "Level 2": {
            "fill": "E4DFEC",
            "font": "7030A0",
        },

        "-": {
            "fill": "E7E6E6",
            "font": "666666",
        },
    }


    # ============================================================
    # GHI DATA QA
    # ============================================================

    for excel_row, item in enumerate(
        qa_records,
        start=2
    ):

        is_dual_level = item["new_row"] in dual_level_rows

        # A - Nhóm ưu tiên
        priority_cell = qa_ws.cell(
            row=excel_row,
            column=1
        )

        if is_dual_level:
            priority_cell.value = "CÓ CẢ LEVEL 1 + LEVEL 2"
            priority_cell.fill = PatternFill(
                "solid",
                fgColor="FFE699"
            )
            priority_cell.font = Font(
                color="7F6000",
                bold=True
            )
        else:
            priority_cell.value = ""

        # B - Status
        status_cell = qa_ws.cell(
            row=excel_row,
            column=2
        )
        status_cell.value = item["status"]

        status_style = STATUS_STYLES.get(
            item["status"]
        )

        if status_style:

            status_cell.fill = PatternFill(
                "solid",
                fgColor=status_style["fill"]
            )

            status_cell.font = Font(
                color=status_style["font"],
                bold=True
            )

        # C - Level
        level_cell = qa_ws.cell(
            row=excel_row,
            column=3
        )
        level_cell.value = item["level"]

        level_style = LEVEL_STYLES.get(
            item["level"],
            LEVEL_STYLES["-"]
        )

        level_cell.fill = PatternFill(
            "solid",
            fgColor=level_style["fill"]
        )

        level_cell.font = Font(
            color=level_style["font"],
            bold=True
        )

        # D - Row dữ liệu mới
        qa_ws.cell(
            row=excel_row,
            column=4
        ).value = item["new_row"]

        # E - Slug mới
        qa_ws.cell(
            row=excel_row,
            column=5
        ).value = item["new_slug"]

        # F - Slug mới normalize
        qa_ws.cell(
            row=excel_row,
            column=6
        ).value = item["new_slug_norm"]

        # G - URL mới
        qa_ws.cell(
            row=excel_row,
            column=7
        ).value = item["new_url"]

        # H - Context URL mới
        qa_ws.cell(
            row=excel_row,
            column=8
        ).value = item["new_context"]

        # I - Candidate count
        qa_ws.cell(
            row=excel_row,
            column=9
        ).value = item["candidate_count"]

        # J - Row DB cũ
        qa_ws.cell(
            row=excel_row,
            column=10
        ).value = item["old_db_row"]

        # K - Slug cũ
        qa_ws.cell(
            row=excel_row,
            column=11
        ).value = item["old_slug"]

        # L - Slug cũ normalized
        qa_ws.cell(
            row=excel_row,
            column=12
        ).value = item["old_slug_norm"]

        # M - URL cũ + tô đỏ phần slug
        old_url_cell = qa_ws.cell(
            row=excel_row,
            column=13
        )

        if item["old_url"]:

            level_number = (
                1
                if item["level"] == "Level 1"
                else 2
            )

            set_url_cell_with_slug_highlight(
                cell=old_url_cell,
                url_value=item["old_url"],
                slug_value=item["old_slug"],
                level=level_number
            )

        else:

            old_url_cell.value = ""

        # N - Context URL cũ
        qa_ws.cell(
            row=excel_row,
            column=14
        ).value = item["old_context"]

        # O - Path result
        qa_ws.cell(
            row=excel_row,
            column=15
        ).value = item["path_result"]


    # ============================================================
    # FORMAT FILE QA
    # ============================================================

    # Header
    header_fill = PatternFill(
        "solid",
        fgColor="1F4E78"
    )

    header_font = Font(
        color="FFFFFF",
        bold=True
    )

    for cell in qa_ws[1]:

        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )


    # Border nhẹ
    thin_gray = Side(
        style="thin",
        color="D9E1F2"
    )

    for row_cells in qa_ws.iter_rows(
        min_row=1,
        max_row=qa_ws.max_row,
        min_col=1,
        max_col=15
    ):

        for cell in row_cells:

            cell.border = Border(
                left=thin_gray,
                right=thin_gray,
                top=thin_gray,
                bottom=thin_gray
            )

            if cell.row > 1:

                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True
                )


    # Căn giữa một số cột
    for row in range(2, qa_ws.max_row + 1):

        for col in [1, 2, 3, 4, 9, 10, 15]:

            qa_ws.cell(
                row=row,
                column=col
            ).alignment = Alignment(
                horizontal="center",
                vertical="top",
                wrap_text=True
            )


    # Width
    column_widths = {
        "A": 28,    # Nhóm ưu tiên
        "B": 28,    # Status
        "C": 12,    # Level
        "D": 15,    # New row

        "E": 48,    # New slug
        "F": 48,    # New slug norm

        "G": 70,    # New URL
        "H": 32,    # New context

        "I": 18,    # candidate count

        "J": 12,    # old row
        "K": 48,    # old slug
        "L": 48,    # old slug norm

        "M": 95,    # old URL
        "N": 32,    # old context

        "O": 24,    # path result
    }

    for col_letter, width in column_widths.items():

        qa_ws.column_dimensions[
            col_letter
        ].width = width


    # Freeze + Filter
    qa_ws.freeze_panes = "A2"
    qa_ws.auto_filter.ref = qa_ws.dimensions

    qa_ws.row_dimensions[1].height = 34


    # ============================================================
    # TẠO SHEET TỔNG QUAN NHỎ
    # ============================================================

    summary_ws = qa_wb.create_sheet(
        "Tổng quan",
        0
    )

    summary_ws["A1"] = "Nhóm kết quả"
    summary_ws["B1"] = "Số dòng QA"

    summary_ws["A2"] = "MAP ĐÚNG"
    summary_ws["A3"] = "SLUG ĐÚNG - NHIỀU KẾT QUẢ"
    summary_ws["A4"] = "SLUG ĐÚNG - PATH SAI"
    summary_ws["A5"] = "KHÔNG TÌM THẤY"

    status_counts = {}

    for item in qa_records:

        status_counts[
            item["status"]
        ] = status_counts.get(
            item["status"],
            0
        ) + 1

    for r in range(2, 6):

        summary_ws.cell(
            row=r,
            column=2
        ).value = status_counts.get(
            summary_ws.cell(
                row=r,
                column=1
            ).value,
            0
        )

        status_name = summary_ws.cell(
            row=r,
            column=1
        ).value

        style = STATUS_STYLES.get(
            status_name
        )

        if style:

            summary_ws.cell(
                row=r,
                column=1
            ).fill = PatternFill(
                "solid",
                fgColor=style["fill"]
            )

            summary_ws.cell(
                row=r,
                column=1
            ).font = Font(
                color=style["font"],
                bold=True
            )


    for cell in summary_ws[1]:

        cell.fill = header_fill
        cell.font = header_font


    summary_ws.column_dimensions["A"].width = 38
    summary_ws.column_dimensions["B"].width = 15

    summary_ws.freeze_panes = "A2"


    # ============================================================
    # SAVE QA
    # ============================================================

    _atomic_save(qa_wb, Path(QA_OUTPUT_FILE))


    # ============================================================
    # SUMMARY TERMINAL
    # ============================================================

    print()
    print("=" * 80)
    print("HOÀN THÀNH")
    print("=" * 80)

    print(f"Tổng URL/Slug mới       : {total:,}")

    print()
    print("LEVEL 1")
    print(f"  Map thành công        : {level1_matched:,}")
    print(f"  Trùng dữ liệu         : {level1_duplicate:,}")
    print(f"  Slug đúng, path sai   : {level1_slug_found_path_failed:,}")

    print()
    print("LEVEL 2")
    print(f"  Map thành công        : {level2_matched:,}")
    print(f"  Trùng dữ liệu         : {level2_duplicate:,}")
    print(f"  Slug đúng, path sai   : {level2_slug_found_path_failed:,}")

    print()
    print(f"Không tìm thấy          : {not_found:,}")
    print(f"Dòng mới trống          : {empty:,}")

    total_matched = (
        level1_matched
        + level2_matched
    )

    print()
    print(f"Tổng map thành công     : {total_matched:,}")

    if total > 0:

        percentage = (
            total_matched
            / total
            * 100
        )

        print(
            f"Tỷ lệ map              : "
            f"{percentage:.2f}%"
        )

    print()
    print("=" * 80)
    print("FILE OUTPUT")
    print("=" * 80)

    print(f"File mapping chính      : {OUTPUT_FILE}")
    print(f"File QA toàn bộ         : {QA_OUTPUT_FILE}")
    print(f"Số dòng QA              : {len(qa_records):,}")

    print()
    print(
        "Rich text tô đỏ Slug   : "
        + (
            "Có"
            if RICH_TEXT_SUPPORTED
            else "Không - openpyxl hiện tại không hỗ trợ"
        )
    )


    summary = {
        'total': total,
        'level1_matched': level1_matched,
        'level2_matched': level2_matched,
        'level1_duplicate': level1_duplicate,
        'level2_duplicate': level2_duplicate,
        'level1_slug_found_path_failed': level1_slug_found_path_failed,
        'level2_slug_found_path_failed': level2_slug_found_path_failed,
        'not_found': not_found,
        'empty': empty,
        'qa_rows': len(qa_records),
        'mapping_file': str(Path(OUTPUT_FILE).resolve()),
        'qa_file': str(Path(QA_OUTPUT_FILE).resolve()),
    }
    emit_event('finished', **summary)
    return summary


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='Tool SEO: Slug URL Mapping')
    parser.add_argument('input_file', help='Excel nguồn với dữ liệu cũ ở A/B và mới ở C/D')
    parser.add_argument('--output', required=True, help='File mapping kết quả (.xlsx)')
    parser.add_argument('--qa', required=True, help='File QA kết quả (.xlsx)')
    parser.add_argument('--domain', default='https://www.mbbank.com.vn', help='Domain gắn trước URL cũ tương đối')
    args = parser.parse_args(argv)
    try:
        # CLI and GUI both treat --output / --qa as base names. A new pair is
        # generated on every run; old results can never be replaced silently.
        mapping, qa = make_unique_run_paths(args.input_file, args.output, args.qa)
        run_mapping(args.input_file, mapping, qa, domain=args.domain)
        return 0
    except Exception as exc:
        message = f'{type(exc).__name__}: {exc}'
        print(f'LỖI SLUG URL MAPPING: {message}', file=sys.stderr, flush=True)
        emit_event('error', message=message)
        return 2


if __name__ == '__main__':
    raise SystemExit(main())
