from __future__ import annotations

import argparse
import ctypes
import html
import io
import json
import math
import os
import re
import sys
import time
import shutil
import threading
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from urllib.parse import parse_qs, parse_qsl, unquote, urlencode, urlparse

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont, ImageOps
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from urllib3.exceptions import ReadTimeoutError

from .resume import save_workbook

from core.chrome_profile_cache import (
    cleanup_chrome_runtime_artifacts,
    is_profile_cache_ready,
    mark_profile_cache_ready,
    profile_cache_dir,
)


CHATGPT_URL = "https://chatgpt.com/"
IMGBB_UPLOAD_URL = "https://api.imgbb.com/1/upload"
UI_EVENT_PREFIX = "@@UI_EVENT@@"


class ImgBBAllKeysRateLimitedError(RuntimeError):
    """Fatal run-level error: every configured ImgBB key hit the hard rate limit."""


class ImgBBApiKeyPool:
    """Ordered ImgBB key pool. A key is reused until ImgBB reports hard rate limit."""

    def __init__(self, keys: list[str]) -> None:
        cleaned: list[str] = []
        seen: set[str] = set()
        for value in keys:
            key = str(value or "").strip()
            if not key or key in seen:
                continue
            seen.add(key)
            cleaned.append(key)
        if not cleaned:
            raise ValueError("Thiếu ImgBB API key.")
        self.keys = cleaned
        self._rate_limited: set[int] = set()
        self._current_index = 0
        self._lock = threading.Lock()

    @staticmethod
    def masked(key: str) -> str:
        if len(key) <= 8:
            return "***"
        return f"{key[:4]}…{key[-4:]}"

    def current(self) -> tuple[int, str]:
        with self._lock:
            for offset in range(len(self.keys)):
                index = (self._current_index + offset) % len(self.keys)
                if index not in self._rate_limited:
                    self._current_index = index
                    return index, self.keys[index]
        raise ImgBBAllKeysRateLimitedError(
            "Tất cả ImgBB API key đã đạt giới hạn Rate limit."
        )

    def mark_rate_limited(self, index: int) -> tuple[int, str] | None:
        with self._lock:
            self._rate_limited.add(index)
            for offset in range(1, len(self.keys) + 1):
                candidate = (index + offset) % len(self.keys)
                if candidate not in self._rate_limited:
                    self._current_index = candidate
                    return candidate, self.keys[candidate]
        return None

    def total(self) -> int:
        return len(self.keys)

    def active_count(self) -> int:
        with self._lock:
            return len(self.keys) - len(self._rate_limited)


def _imgbb_error_message(payload) -> str:
    if not isinstance(payload, dict):
        return str(payload or "")
    error_info = payload.get("error", {})
    if isinstance(error_info, dict):
        return str(error_info.get("message") or error_info.get("error") or "")
    return str(error_info or "")


def _is_imgbb_hard_rate_limit(status_code: int, message: str) -> bool:
    """ImgBB currently reports exhausted free/API quota as HTTP 400 Rate limit reached."""
    text = str(message or "").casefold()
    return int(status_code) == 400 and (
        "rate limit" in text or "rate-limit" in text or "rate_limit" in text
    )


def _enable_windows_per_monitor_dpi_awareness() -> None:
    """Keep all Win32 geometry in physical pixels on mixed-DPI Windows PCs."""
    if os.name != "nt":
        return
    try:
        user32 = ctypes.windll.user32
        setter = getattr(user32, "SetProcessDpiAwarenessContext", None)
        if setter is not None and setter(ctypes.c_void_p(-4)):
            return
    except Exception:
        pass
    try:
        shcore = ctypes.windll.shcore
        setter = getattr(shcore, "SetProcessDpiAwareness", None)
        if setter is not None:
            setter(2)
            return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


_enable_windows_per_monitor_dpi_awareness()


def emit_ui_event(event: str, **payload) -> None:
    """Emit one machine-readable event for the desktop UI.

    A JSONL event file is the primary channel because it also works reliably when
    the application is packaged as a windowed PyInstaller EXE. Stdout is kept as
    a development fallback.
    """
    data = {"event": event, **payload}
    line = UI_EVENT_PREFIX + json.dumps(
        data, ensure_ascii=False, separators=(",", ":")
    )

    event_file = os.environ.get("GPT_TOOL_UI_EVENT_FILE", "").strip()
    if event_file:
        try:
            event_path = Path(event_file)
            event_path.parent.mkdir(parents=True, exist_ok=True)
            with event_path.open("a", encoding="utf-8", buffering=1) as handle:
                handle.write(line + "\n")
                handle.flush()
        except Exception:
            # UI events must never break the checker engine.
            pass

    try:
        if sys.stdout is not None:
            print(line, flush=True)
    except Exception:
        pass


MAX_TABS_PER_BATCH = 10
PAGE_TIMEOUT_SECONDS = 45
NAVIGATION_TIMEOUT_SECONDS = 35
NAVIGATION_RETRIES = 3
DRIVER_RESTART_RETRIES = 3
PROFILE_COPY_TIMEOUT_SECONDS = 120
PROFILE_COPY_PROGRESS_SECONDS = 2.0
PROFILE_SWITCH_DRIVER_RETRIES = 2
ANSWER_TIMEOUT_SECONDS = 60
ANSWER_STABLE_SECONDS = 4
ANSWER_PROGRESS_LOG_SECONDS = 5
SUBMIT_VERIFY_SECONDS = 15
SUBMIT_RETRIES = 3
POST_NAV_READY_SECONDS = 20
UPLOAD_TIMEOUT_SECONDS = 60
ZOOM_PERCENT = 125
CHROME_URL_BAR_HEIGHT = 48
# Mặc định Chrome automation chạy ngoài vùng màn hình để không giành focus.
# main() cập nhật giá trị này từ --show-chrome trước khi tạo driver.
CHROME_START_OFFSCREEN = True
REFERENCE_LINK_DOMAINS: list[str] = []

# OUTPUT_ROOT is the stable parent folder. Each execution gets its own
# self-contained run folder containing Excel and all offline screenshot backups.
OUTPUT_ROOT = Path("output")
RUN_OUTPUT_DIR = OUTPUT_ROOT
INDIVIDUAL_IMAGE_DIR = OUTPUT_ROOT / "individual_images"  # legacy compatibility
PROMPT_IMAGE_DIR = OUTPUT_ROOT / "images"
OVERVIEW_DIR = OUTPUT_ROOT


@dataclass
class ChromeProfile:
    directory: str
    display_name: str
    email: str = ""


@dataclass
class SearchJob:
    index: int
    prompt_index: int
    check_index: int
    prompt: str
    handle: str
    assistant_count_before: int


@dataclass
class SearchResult:
    index: int
    prompt_index: int
    check_index: int
    prompt: str
    keywords: list[str]
    matched_keywords: list[str]
    found: bool
    match_count: int
    image_url: str
    screenshot_path: Path | None
    reference_links: list[str]
    status: str = ""
    error: str = ""
    # Lưu số lượt bắt được theo từng từ khóa, dùng để xuất Excel GPT.
    keyword_counts: dict[str, int] = field(default_factory=dict)


class NavigationTimeoutError(RuntimeError):
    """Chrome/ChromeDriver không hoàn tất lệnh điều hướng trong thời gian cho phép."""


class PromptSubmissionError(RuntimeError):
    """Composer có mở nhưng không xác nhận được prompt đã submit."""


class MessageLimitError(RuntimeError):
    """ChatGPT đã hiển thị giới hạn sử dụng/tin nhắn; cần chuyển Chrome user."""


def is_driver_navigation_timeout(error: BaseException) -> bool:
    if isinstance(error, (NavigationTimeoutError, ReadTimeoutError, TimeoutError)):
        return True
    message = str(error).casefold()
    return any(
        token in message
        for token in (
            "read timed out",
            "timed out receiving message from renderer",
            "timeout: timed out receiving message",
            "__navigation_timeout__",
            "__webdriver_read_timeout__",
            "__prompt_submit_failed__",
        )
    )


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Gửi nhiều prompt tới ChatGPT, kiểm tra danh sách từ khóa, "
            "tìm chính xác, khoanh đỏ, chụp màn hình, upload ImgBB và xuất Excel."
        )
    )
    parser.add_argument(
        "prompt_excel",
        type=Path,
        help="File Excel (.xlsx), cột A chứa danh sách prompt.",
    )
    parser.add_argument(
        "keyword_file",
        type=Path,
        nargs="?",
        default=None,
        help=argparse.SUPPRESS,
    )
    parser.add_argument(
        "--keyword-value",
        action="append",
        default=[],
        help=(
            "Keyword cần kiểm tra. Có thể truyền tham số này nhiều lần. "
            "UI Tool SEO v1.3 dùng cách này thay cho file TXT."
        ),
    )
    parser.add_argument(
        "--checks-per-prompt",
        type=int,
        default=10,
        help=(
            "Số lần kiểm tra cho mỗi prompt. Mỗi lần tạo một chat/tab mới và một ảnh riêng. "
            "Mặc định: 10."
        ),
    )

    parser.add_argument(
        "--max-tabs",
        type=int,
        default=MAX_TABS_PER_BATCH,
        help="Số tab tối đa trong một batch, 1-10. Mặc định: 10.",
    )
    parser.add_argument(
        "--imgbb-key",
        default="",
        help=(
            "API key ImgBB. Nếu bỏ trống, chương trình đọc biến môi trường "
            "IMGBB_API_KEY."
        ),
    )
    parser.add_argument(
        "--upload-timeout",
        type=int,
        default=UPLOAD_TIMEOUT_SECONDS,
        help="Timeout upload ImgBB (giây). Mặc định: 60.",
    )
    parser.add_argument(
        "--link-type",
        choices=["viewer", "direct"],
        default="viewer",
        help=(
            "viewer = link trang ảnh ibb.co; direct = link file ảnh i.ibb.co. "
            "Mặc định: viewer."
        ),
    )
    parser.add_argument(
        "--upload-overview",
        action="store_true",
        help="Upload luôn ảnh tổng overview lên ImgBB sau khi hoàn tất.",
    )
    parser.add_argument(
        "--clock-box-width",
        type=int,
        default=0,
        help=(
            "Chiều rộng khung đỏ ngày/giờ Windows (px). "
            "0 = tự tính theo độ phân giải màn hình."
        ),
    )
    parser.add_argument(
        "--clock-box-height",
        type=int,
        default=0,
        help=(
            "Chiều cao khung đỏ ngày/giờ Windows (px). "
            "0 = tự tính theo độ phân giải màn hình."
        ),
    )
    parser.add_argument(
        "--clock-margin-right",
        type=int,
        default=3,
        help="Khoảng cách khung ngày/giờ tới mép phải màn hình (px).",
    )
    parser.add_argument(
        "--clock-margin-bottom",
        type=int,
        default=3,
        help="Khoảng cách khung ngày/giờ tới mép dưới màn hình (px).",
    )
    parser.add_argument(
        "--clock-line-width",
        type=int,
        default=5,
        help="Độ dày khung đỏ quanh ngày/giờ Windows (px).",
    )
    parser.add_argument(
        "--crop-tabs-height",
        type=int,
        default=0,
        help=(
            "Số pixel cắt bỏ ở phía trên ảnh để ẩn dải tab Chrome nhưng vẫn giữ thanh URL. "
            "0 = tự nhận diện linh hoạt theo DPI Windows + ranh giới tab/address bar. "
            "Mặc định: 0 (auto)."
        ),
    )
    parser.add_argument(
        "--chrome-user-data-dir",
        type=Path,
        default=None,
        help=(
            "Thư mục Chrome User Data. Nếu bỏ trống sẽ tự dùng "
            "%%LOCALAPPDATA%%\\Google\\Chrome\\User Data trên Windows."
        ),
    )
    parser.add_argument(
        "--chrome-profile",
        default="",
        help=(
            "Tên thư mục Chrome profile dùng đầu tiên, ví dụ Default hoặc Profile 1."
        ),
    )
    parser.add_argument(
        "--chrome-profile-pool",
        action="append",
        default=[],
        help=(
            "Chrome profile được phép tham gia vòng chuyển user. Có thể truyền "
            "tham số này nhiều lần. Nếu bỏ trống thì dùng toàn bộ profile."
        ),
    )
    parser.add_argument(
        "--show-chrome",
        action="store_true",
        help=(
            "Hiển thị cửa sổ Chrome automation trên màn hình. Mặc định Chrome "
            "chạy off-screen/ẩn nền để không giành focus khi người dùng làm việc."
        ),
    )
    parser.add_argument(
        "--reference-domain-file",
        type=Path,
        default=None,
        help=(
            "File TXT danh sách website/domain cần lấy link nguồn từ câu trả lời ChatGPT. "
            "Giữ lại để tương thích với các bản CLI cũ."
        ),
    )
    parser.add_argument(
        "--reference-domain-value",
        action="append",
        default=[],
        help=(
            "Website/domain cần lấy link nguồn. Có thể truyền nhiều lần. "
            "UI Tool SEO v1.3 dùng cách này thay cho file TXT."
        ),
    )
    # Giữ tham số cũ để tương thích khi chạy engine bằng CLI của các bản trước.
    parser.add_argument(
        "--reference-domain",
        default="",
        help=argparse.SUPPRESS,
    )
    parser.add_argument(
        "--no-clock-box",
        action="store_true",
        help="Không vẽ khung đỏ quanh ngày/giờ Windows.",
    )
    parser.add_argument("--no-keyword-box", action="store_true", help="Không khoanh từ khóa trên ảnh")
    parser.add_argument("--resume", type=Path, help="Excel kết quả GPT cần chạy tiếp (hoặc thư mục checkpoint cũ)")
    parser.add_argument('--ensure-rate', action='store_true', help='Bật kiểm tra lại để đạt tỷ lệ xuất hiện')
    parser.add_argument('--rate-trigger', type=int, default=30)
    parser.add_argument('--rate-target', type=int, default=70)
    parser.add_argument('--rate-rounds', type=int, default=3)
    args = parser.parse_args()
    if args.ensure_rate:
        from .rate_assurance import validate_settings
        try:
            validate_settings(args.rate_trigger, args.rate_target, args.rate_rounds)
        except ValueError as error:
            parser.error(str(error))
    return args


def load_prompts(prompt_excel: Path) -> list[str]:
    """Đọc prompt từ cột A của file Excel (.xlsx).

    Quy ước cố định:
    - Dòng 1 dành cho tiêu đề và luôn được bỏ qua.
    - Prompt bắt đầu đọc từ dòng 2 của cột A.
    - Bỏ các ô trống và giữ nguyên thứ tự các dòng.
    """
    if not prompt_excel.exists():
        raise FileNotFoundError(f"Không tìm thấy file Excel prompt: {prompt_excel}")

    if prompt_excel.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("File prompt phải là Excel .xlsx hoặc .xlsm.")

    wb = load_workbook(prompt_excel, read_only=True, data_only=True)
    ws = wb.active

    prompts: list[str] = []
    for cell in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
        value = cell[0]
        if value is None:
            continue
        prompt = str(value).strip()
        if not prompt:
            continue
        prompts.append(prompt)

    wb.close()

    if not prompts:
        raise ValueError("Cột A từ dòng 2 trở đi của file Excel không có prompt.")

    return prompts


def load_keywords(keyword_file: Path) -> list[str]:
    """
    Đọc danh sách từ khóa từ TXT, mỗi dòng một từ khóa.

    Quy tắc:
    - bỏ dòng trống;
    - loại bỏ khoảng trắng ở đầu/cuối dòng;
    - GIỮ NGUYÊN khoảng trắng bên trong từ khóa;
    - phân biệt hoa/thường khi tìm;
    - bỏ keyword trùng lặp nhưng giữ nguyên thứ tự đầu tiên.
    """
    if not keyword_file.exists():
        raise FileNotFoundError(f"Không tìm thấy file keyword: {keyword_file}")

    keywords: list[str] = []
    seen: set[str] = set()

    for raw_line in keyword_file.read_text(encoding="utf-8-sig").splitlines():
        keyword = raw_line.strip()
        if not keyword or keyword in seen:
            continue
        seen.add(keyword)
        keywords.append(keyword)

    if not keywords:
        raise ValueError("File keyword không có dữ liệu.")

    return keywords


def get_imgbb_api_keys(args: argparse.Namespace) -> list[str]:
    """Read ordered ImgBB keys without exposing them on the command line/log."""
    values: list[str] = []

    raw_json = os.getenv("IMGBB_API_KEYS_JSON", "").strip()
    if raw_json:
        try:
            parsed = json.loads(raw_json)
            if isinstance(parsed, list):
                values.extend(str(item or "").strip() for item in parsed)
        except Exception as error:
            raise ValueError(f"IMGBB_API_KEYS_JSON không hợp lệ: {error}") from error

    legacy_env = os.getenv("IMGBB_API_KEY", "").strip()
    if legacy_env:
        values.append(legacy_env)
    if str(args.imgbb_key or "").strip():
        values.append(str(args.imgbb_key).strip())

    keys: list[str] = []
    seen: set[str] = set()
    for value in values:
        key = str(value or "").strip()
        if not key or key in seen:
            continue
        seen.add(key)
        keys.append(key)

    if not keys:
        raise ValueError(
            "Thiếu ImgBB API key. Hãy nhập ít nhất 1 key trên giao diện."
        )
    return keys


def get_current_browser_context_id(driver: webdriver.Chrome) -> str:
    """Lấy BrowserContext ID của tab hiện tại qua Chrome DevTools.

    Incognito/Off-the-record tabs có browserContextId riêng. Code dùng ID này
    để đảm bảo mọi tab trong batch được tạo đúng trong cùng Incognito context.
    """
    try:
        info = driver.execute_cdp_cmd("Target.getTargetInfo", {})
    except WebDriverException as error:
        raise RuntimeError(
            f"Không lấy được Chrome browser context: {error}"
        ) from error

    target_info = (info or {}).get("targetInfo") or {}
    return str(target_info.get("browserContextId") or "").strip()


def get_default_chrome_user_data_dir() -> Path:
    """Trả về Chrome User Data mặc định trên Windows."""
    from core.app_paths import default_chrome_user_data_dir
    path = default_chrome_user_data_dir()
    if path is None:
        raise FileNotFoundError(
            "Không tìm thấy Chrome User Data. Hãy cài Google Chrome trên Windows "
            "và mở ít nhất một lần, hoặc chọn đường dẫn Chrome User Data thủ công."
        )
    if not path.exists():
        raise FileNotFoundError(
            f"Không tìm thấy Chrome User Data tại: {path}"
        )
    return path


def _profile_sort_key(directory: str) -> tuple[int, int, str]:
    if directory == "Default":
        return (0, 0, directory)
    match = re.fullmatch(r"Profile\s+(\d+)", directory)
    if match:
        return (1, int(match.group(1)), directory)
    return (2, 0, directory.casefold())


def load_existing_chrome_profiles(user_data_dir: Path) -> list[ChromeProfile]:
    """Đọc danh sách Chrome user/profile thật đang có trên máy.

    Ưu tiên tên hiển thị + email từ file Local State. Nếu Local State không đọc
    được thì fallback bằng các thư mục Default/Profile N thực tế.
    """
    if not user_data_dir.exists():
        raise FileNotFoundError(f"Không tồn tại Chrome User Data: {user_data_dir}")

    info_cache: dict = {}
    local_state = user_data_dir / "Local State"
    if local_state.exists():
        try:
            raw = json.loads(local_state.read_text(encoding="utf-8"))
            info_cache = ((raw.get("profile") or {}).get("info_cache") or {})
        except Exception as error:
            print(f"Cảnh báo: không đọc được Chrome Local State: {error}")

    candidate_dirs: set[str] = set()
    if isinstance(info_cache, dict):
        candidate_dirs.update(str(key) for key in info_cache.keys())

    try:
        for child in user_data_dir.iterdir():
            if not child.is_dir():
                continue
            if child.name == "Default" or re.fullmatch(r"Profile\s+\d+", child.name):
                candidate_dirs.add(child.name)
    except OSError as error:
        raise RuntimeError(f"Không đọc được thư mục Chrome User Data: {error}") from error

    profiles: list[ChromeProfile] = []
    for directory in sorted(candidate_dirs, key=_profile_sort_key):
        profile_path = user_data_dir / directory
        if not profile_path.exists():
            continue

        info = info_cache.get(directory, {}) if isinstance(info_cache, dict) else {}
        if not isinstance(info, dict):
            info = {}

        display_name = str(
            info.get("name")
            or info.get("shortcut_name")
            or info.get("gaia_name")
            or directory
        ).strip()
        email = str(info.get("user_name") or "").strip()

        profiles.append(
            ChromeProfile(
                directory=directory,
                display_name=display_name or directory,
                email=email,
            )
        )

    if not profiles:
        raise RuntimeError(
            f"Không tìm thấy Chrome profile nào trong {user_data_dir}"
        )

    return profiles


def choose_chrome_profile(
    profiles: list[ChromeProfile],
    requested_profile: str = "",
) -> ChromeProfile:
    """Chọn Chrome user theo tham số; nếu bỏ trống thì mặc định lấy user đầu tiên."""
    requested = requested_profile.strip()
    if requested:
        for profile in profiles:
            if profile.directory.casefold() == requested.casefold():
                return profile
            if profile.display_name.casefold() == requested.casefold():
                return profile
        raise ValueError(
            f"Không tìm thấy Chrome profile {requested!r}. "
            "Hãy kiểm tra lại --chrome-profile."
        )

    selected = profiles[0]
    identity = selected.display_name
    if selected.email:
        identity += f" | {selected.email}"

    print("\n" + "=" * 76)
    print("CHROME USER")
    print("=" * 76)
    print(f"Mặc định chọn user đầu tiên: {identity} ({selected.directory})")
    return selected


# Minimal Chrome profile cache.
#
# Tool SEO does NOT need a byte-for-byte copy of a Chrome profile.  Copying the
# whole profile can easily exceed 1 GB because of history, service-worker data,
# extension caches, site caches, thumbnails, etc.  For automation we only keep
# the small set of files that Chrome needs to identify the profile and preserve
# the browser/session state that can matter to ChatGPT.
_MINIMAL_PROFILE_ROOT_FILES = {
    "Preferences",
    "Secure Preferences",
    # Older Chrome builds may keep Cookies at profile root rather than Network/.
    "Cookies",
    "Cookies-journal",
}

_MINIMAL_NETWORK_FILES = {
    "Cookies",
    "Cookies-journal",
    "Network Persistent State",
    "TransportSecurity",
    "Trust Tokens",
    "Trust Tokens-journal",
}

# Local Storage is one shared LevelDB, so it cannot be filtered safely by site
# without parsing LevelDB.  It is normally small compared with Service Worker /
# cache / extension data, and keeping it improves session compatibility.
_MINIMAL_FULL_DIRS = {
    "Local Storage",
    "Session Storage",
}

# IndexedDB is split by origin, so copy only OpenAI/ChatGPT related origins.
_CHATGPT_STORAGE_TOKENS = (
    "chatgpt",
    "openai",
    "oaistatic",
    "oaiusercontent",
)


def _is_chatgpt_storage_name(name: str) -> bool:
    value = str(name).casefold()
    return any(token in value for token in _CHATGPT_STORAGE_TOKENS)


def _is_runtime_profile_file(name: str) -> bool:
    value = str(name).casefold()
    return value in {
        "singletoncookie",
        "singletonlock",
        "singletonsocket",
        "devtoolsactiveport",
        "lockfile",
    }


def prepare_cached_profile_for_automation(
    source_user_data_dir: Path,
    selected_profile: ChromeProfile,
    search_index: int = 0,
) -> Path:
    """Prepare/reuse a persistent Tool SEO cache for one Chrome profile.

    The real Chrome profile is copied only the first time (or after the user
    explicitly refreshes/deletes the cache). Driver restarts and later Tool SEO
    runs reuse the same cache, which removes the old repeated-copy bottleneck.
    """
    cache_dir = profile_cache_dir(
        source_user_data_dir,
        selected_profile.directory,
    )

    if is_profile_cache_ready(source_user_data_dir, selected_profile.directory):
        cleanup_chrome_runtime_artifacts(cache_dir)
        message = (
            f"Dùng Chrome profile cache: {selected_profile.display_name} "
            f"({selected_profile.directory})"
        )
        print(message)
        emit_ui_event(
            "stage",
            search_index=search_index,
            stage="profile_cache_hit",
            message=message,
        )
        return cache_dir

    # Remove an incomplete/old cache that has no valid ready marker.
    if cache_dir.exists():
        shutil.rmtree(cache_dir, ignore_errors=True)
    cache_dir.parent.mkdir(parents=True, exist_ok=True)

    # Build in a sibling staging directory, then rename atomically when ready.
    staging_dir = Path(
        tempfile.mkdtemp(
            prefix=f".{cache_dir.name}_building_",
            dir=str(cache_dir.parent),
        )
    )
    target_profile_dir = staging_dir / selected_profile.directory
    target_profile_dir.mkdir(parents=True, exist_ok=True)

    started_at = time.time()
    last_progress_at = started_at
    copied_files = 0
    copied_bytes = 0
    skipped_files = 0

    def report_progress(force: bool = False) -> None:
        nonlocal last_progress_at
        now = time.time()
        if not force and now - last_progress_at < PROFILE_COPY_PROGRESS_SECONDS:
            return
        elapsed = int(now - started_at)
        copied_mb = copied_bytes / (1024 * 1024)
        message = (
            f"Tạo cache Chrome tối giản lần đầu cho {selected_profile.display_name}: "
            f"{copied_files} file / {copied_mb:.1f} MB / {elapsed}s"
        )
        print(message)
        emit_ui_event(
            "stage",
            search_index=search_index,
            stage="profile_cache_build",
            message=message,
        )
        last_progress_at = now

    try:
        message = (
            f"Chưa có cache cho Chrome user {selected_profile.display_name}. "
            "Đang tạo cache tối giản một lần để các lần sau mở nhanh hơn..."
        )
        print(message)
        emit_ui_event(
            "stage",
            search_index=search_index,
            stage="profile_cache_prepare",
            message=message,
        )

        source_local_state = source_user_data_dir / "Local State"
        if source_local_state.exists():
            try:
                shutil.copy2(source_local_state, staging_dir / "Local State")
            except OSError as error:
                print(f"Cảnh báo: không copy được Local State: {error}")

        source_profile_dir = source_user_data_dir / selected_profile.directory
        if not source_profile_dir.exists():
            raise FileNotFoundError(f"Không tìm thấy profile: {source_profile_dir}")

        def check_copy_timeout() -> None:
            if time.time() - started_at > PROFILE_COPY_TIMEOUT_SECONDS:
                raise RuntimeError(
                    f"__PROFILE_COPY_TIMEOUT__: Tạo cache Chrome tối giản quá "
                    f"{PROFILE_COPY_TIMEOUT_SECONDS}s. Ổ đĩa có thể đang bận."
                )

        def copy_one(source_file: Path, destination_file: Path) -> None:
            nonlocal copied_files, copied_bytes, skipped_files
            check_copy_timeout()
            if _is_runtime_profile_file(source_file.name):
                skipped_files += 1
                return
            try:
                file_size = source_file.stat().st_size
            except OSError:
                file_size = 0
            try:
                destination_file.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(source_file, destination_file)
                copied_files += 1
                copied_bytes += max(0, int(file_size))
            except (PermissionError, OSError):
                skipped_files += 1
            report_progress()

        def copy_tree(source_dir: Path, destination_dir: Path) -> None:
            if not source_dir.is_dir():
                return
            for root, _dirs, files in os.walk(source_dir):
                check_copy_timeout()
                root_path = Path(root)
                relative = root_path.relative_to(source_dir)
                destination_root = destination_dir / relative
                for filename in files:
                    copy_one(root_path / filename, destination_root / filename)

        # 1) Small profile identity/settings files.
        for filename in _MINIMAL_PROFILE_ROOT_FILES:
            source_file = source_profile_dir / filename
            if source_file.is_file():
                copy_one(source_file, target_profile_dir / filename)

        # 2) Cookies and a few network-state files.  Do NOT copy HTTP caches.
        source_network = source_profile_dir / "Network"
        if source_network.is_dir():
            for filename in _MINIMAL_NETWORK_FILES:
                source_file = source_network / filename
                if source_file.is_file():
                    copy_one(source_file, target_profile_dir / "Network" / filename)

        # 3) Browser storage that may be needed by the ChatGPT session.
        #    These are much smaller than copying the entire profile.
        for dirname in _MINIMAL_FULL_DIRS:
            copy_tree(source_profile_dir / dirname, target_profile_dir / dirname)

        # 4) IndexedDB is origin-separated: keep only ChatGPT/OpenAI origins.
        source_indexeddb = source_profile_dir / "IndexedDB"
        if source_indexeddb.is_dir():
            for child in source_indexeddb.iterdir():
                check_copy_timeout()
                if not _is_chatgpt_storage_name(child.name):
                    continue
                destination = target_profile_dir / "IndexedDB" / child.name
                if child.is_dir():
                    copy_tree(child, destination)
                elif child.is_file():
                    copy_one(child, destination)

        mark_profile_cache_ready(
            staging_dir,
            source_user_data_dir,
            selected_profile.directory,
            selected_profile.display_name,
        )
        cleanup_chrome_runtime_artifacts(staging_dir)

        # No valid destination should exist here, but clean it defensively.
        if cache_dir.exists():
            shutil.rmtree(cache_dir, ignore_errors=True)
        staging_dir.replace(cache_dir)

        report_progress(force=True)
        elapsed = time.time() - started_at
        print(
            f"Đã tạo cache Chrome tối giản {selected_profile.display_name}: "
            f"{copied_files} file, {copied_bytes / (1024 * 1024):.1f} MB, "
            f"bỏ qua {skipped_files} file, {elapsed:.1f}s. "
            "Các lần mở sau sẽ dùng lại cache này."
        )
        return cache_dir
    except Exception:
        shutil.rmtree(staging_dir, ignore_errors=True)
        raise


# -----------------------------------------------------------------------------
# WINDOWS CHROME BACKGROUND / OFF-SCREEN GUARD
# -----------------------------------------------------------------------------
# Off-screen mode is EXPLICIT ONLY.
# - If the user enables "Chạy Chrome ẩn nền", Chrome is parked off-screen and
#   the guard keeps it there.
# - If the option is disabled, minimizing Chrome is respected as a normal
#   Windows minimize action. The tool must NOT reinterpret minimize as a request
#   to enter off-screen mode.


def _win32_is_window(hwnd: int | None) -> bool:
    if os.name != "nt" or not hwnd:
        return False
    try:
        return bool(ctypes.windll.user32.IsWindow(int(hwnd)))
    except Exception:
        return False


def _win32_is_iconic(hwnd: int | None) -> bool:
    if not _win32_is_window(hwnd):
        return False
    try:
        return bool(ctypes.windll.user32.IsIconic(int(hwnd)))
    except Exception:
        return False


def _win32_window_rect(hwnd: int | None) -> tuple[int, int, int, int] | None:
    if not _win32_is_window(hwnd):
        return None
    try:
        from ctypes import wintypes

        rect = wintypes.RECT()
        if not ctypes.windll.user32.GetWindowRect(int(hwnd), ctypes.byref(rect)):
            return None
        return int(rect.left), int(rect.top), int(rect.right), int(rect.bottom)
    except Exception:
        return None


def _win32_primary_work_area_size() -> tuple[int, int]:
    """Kích thước vùng làm việc chính của Windows (không gồm taskbar)."""
    if os.name != "nt":
        return 1920, 1080
    try:
        from ctypes import wintypes

        rect = wintypes.RECT()
        SPI_GETWORKAREA = 0x0030
        ok = ctypes.windll.user32.SystemParametersInfoW(
            SPI_GETWORKAREA, 0, ctypes.byref(rect), 0
        )
        if ok:
            return max(800, int(rect.right - rect.left)), max(600, int(rect.bottom - rect.top))
    except Exception:
        pass
    try:
        user32 = ctypes.windll.user32
        return (
            max(800, int(user32.GetSystemMetrics(0))),
            max(600, int(user32.GetSystemMetrics(1))),
        )
    except Exception:
        return 1920, 1080


def _win32_is_parked_offscreen(hwnd: int | None) -> bool:
    rect = _win32_window_rect(hwnd)
    if rect is None:
        return False
    left, top, right, bottom = rect
    # We intentionally park at x=-32000. A generous threshold avoids false
    # positives on legitimate multi-monitor layouts that use negative coords.
    return right < -10000 or left < -10000


def _win32_park_offscreen_no_activate(hwnd: int | None) -> bool:
    """Move Chrome off-screen without activating it.

    This function is used ONLY when explicit off-screen mode is enabled.
    """
    if not _win32_is_window(hwnd) or os.name != "nt":
        return False

    try:
        user32 = ctypes.windll.user32
        SW_SHOWNOACTIVATE = 4
        SWP_NOACTIVATE = 0x0010
        SWP_NOOWNERZORDER = 0x0200
        SWP_SHOWWINDOW = 0x0040
        HWND_BOTTOM = 1

        screen_w, screen_h = _win32_primary_work_area_size()
        user32.SetWindowPos(
            int(hwnd),
            HWND_BOTTOM,
            -32000,
            0,
            screen_w,
            screen_h,
            SWP_NOACTIVATE | SWP_NOOWNERZORDER,
        )
        user32.ShowWindow(int(hwnd), SW_SHOWNOACTIVATE)
        user32.SetWindowPos(
            int(hwnd),
            HWND_BOTTOM,
            -32000,
            0,
            screen_w,
            screen_h,
            SWP_NOACTIVATE | SWP_NOOWNERZORDER | SWP_SHOWWINDOW,
        )
        return True
    except Exception:
        return False


def _find_and_store_automation_hwnd(driver: webdriver.Chrome) -> int | None:
    """Resolve the top-level Chrome HWND once and keep it on the driver object."""
    if os.name != "nt":
        return None

    existing = getattr(driver, "_gpt_hwnd", None)
    if _win32_is_window(existing):
        return int(existing)

    marker = f"GPT_AUTOMATION_WINDOW_{os.getpid()}_{time.time_ns()}"
    old_title = ""
    try:
        try:
            old_title = str(driver.execute_script("return document.title || '';"))
        except Exception:
            old_title = ""
        driver.execute_script("document.title = arguments[0];", marker)
        deadline = time.time() + 5.0
        hwnd = None
        while time.time() < deadline and hwnd is None:
            hwnd = _find_chrome_window_by_title_marker(marker)
            if hwnd is None:
                time.sleep(0.05)
        if hwnd is not None:
            setattr(driver, "_gpt_hwnd", int(hwnd))
        return hwnd
    except Exception:
        return None
    finally:
        try:
            driver.execute_script("document.title = arguments[0];", old_title)
        except Exception:
            pass


def _start_chrome_offscreen_guard(
    driver: webdriver.Chrome,
    *,
    enabled: bool,
) -> None:
    """Keep Chrome off-screen only when the user explicitly enabled that mode.

    In normal/visible mode this function records the mode and returns immediately:
    manual minimize remains a normal Windows minimize and is never converted to
    off-screen mode.
    """
    setattr(driver, "_gpt_offscreen_enabled", bool(enabled))
    setattr(driver, "_gpt_background_offscreen", bool(enabled))
    setattr(driver, "_gpt_capture_in_progress", False)

    if os.name != "nt" or not enabled:
        return

    hwnd = _find_and_store_automation_hwnd(driver)
    if not hwnd:
        return

    stop_event = threading.Event()
    setattr(driver, "_gpt_window_guard_stop", stop_event)

    _win32_park_offscreen_no_activate(hwnd)
    print("Chrome automation: chạy ẩn nền (off-screen) từ khi khởi động.")
    try:
        emit_ui_event(
            "stage",
            stage="chrome_background",
            message="Chrome automation đang chạy ẩn nền (off-screen).",
        )
    except Exception:
        pass

    def worker() -> None:
        while not stop_event.wait(0.12):
            try:
                if not _win32_is_window(hwnd):
                    break
                if bool(getattr(driver, "_gpt_capture_in_progress", False)):
                    continue
                # Explicit off-screen mode only: keep Chrome parked outside all
                # visible monitors. If Windows/Chrome changes its state, repair it
                # directly off-screen without activating the window.
                if _win32_is_iconic(hwnd) or not _win32_is_parked_offscreen(hwnd):
                    _win32_park_offscreen_no_activate(hwnd)
            except Exception:
                # Window guarding must never break the automation workflow.
                pass

    thread = threading.Thread(
        target=worker,
        name=f"ToolSEO-ChromeOffscreenGuard-{os.getpid()}",
        daemon=True,
    )
    setattr(driver, "_gpt_window_guard_thread", thread)
    thread.start()


def _capture_hwnd_without_popping(
    driver: webdriver.Chrome,
    hwnd: int,
) -> Image.Image:
    """Capture Chrome without changing the user's chosen window mode.

    Explicit off-screen mode:
        keep Chrome off-screen before/after PrintWindow capture.

    Normal/visible mode:
        capture the HWND exactly as-is. If the user manually minimized Chrome,
        do NOT restore it and do NOT move it off-screen.
    """
    if os.name != "nt":
        return _capture_hwnd_with_printwindow(hwnd)

    offscreen_enabled = bool(getattr(driver, "_gpt_offscreen_enabled", False))
    if not offscreen_enabled:
        return _capture_hwnd_with_printwindow(hwnd)

    setattr(driver, "_gpt_capture_in_progress", True)
    try:
        _win32_park_offscreen_no_activate(hwnd)
        time.sleep(0.06)
        return _capture_hwnd_with_printwindow(hwnd)
    finally:
        _win32_park_offscreen_no_activate(hwnd)
        setattr(driver, "_gpt_capture_in_progress", False)


# Backward-compatible name for older internal call sites/tools.
def copy_selected_profile_for_automation(
    source_user_data_dir: Path,
    selected_profile: ChromeProfile,
    search_index: int = 0,
) -> Path:
    return prepare_cached_profile_for_automation(
        source_user_data_dir,
        selected_profile,
        search_index=search_index,
    )

def create_driver(
    source_user_data_dir: Path,
    selected_profile: ChromeProfile,
    search_index: int = 0,
) -> webdriver.Chrome:
    """V21 BACKGROUND TEST.

    Khởi động trực tiếp một Chrome Incognito automation từ bản sao user/profile
    đã chọn. Không gửi Incognito trực tiếp bằng bàn phím, vì thao tác đó phụ thuộc cửa
    sổ foreground và sẽ ảnh hưởng khi người dùng đang làm việc trên máy.
    """
    automation_user_data_dir = prepare_cached_profile_for_automation(
        source_user_data_dir,
        selected_profile,
        search_index=search_index,
    )

    options = webdriver.ChromeOptions()
    options.page_load_strategy = "eager"
    options.add_argument(f"--user-data-dir={automation_user_data_dir}")
    options.add_argument(f"--profile-directory={selected_profile.directory}")
    options.add_argument("--incognito")
    if CHROME_START_OFFSCREEN and os.name == "nt":
        work_w, work_h = _win32_primary_work_area_size()
        # Đặt ngoài desktop ngay từ command line để tránh cửa sổ lóe lên trước
        # khi Win32 guard kịp nhận HWND. Kích thước vẫn tương đương cửa sổ
        # maximize để PrintWindow/screenshot giữ bố cục ổn định.
        options.add_argument("--window-position=-32000,0")
        options.add_argument(f"--window-size={work_w},{work_h}")
    else:
        options.add_argument("--start-maximized")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-popup-blocking")
    options.add_argument("--disable-infobars")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    # Giữ renderer/timer hoạt động bình thường dù Chrome ở background/off-screen.
    options.add_argument("--disable-background-timer-throttling")
    options.add_argument("--disable-backgrounding-occluded-windows")
    options.add_argument("--disable-renderer-backgrounding")
    options.add_argument("--disable-features=CalculateNativeWinOcclusion")

    options.add_experimental_option(
        "excludeSwitches",
        ["enable-automation", "enable-logging"],
    )

    try:
        emit_ui_event(
            "stage",
            search_index=search_index,
            stage="profile_driver_start",
            message=f"Đang mở Chrome user: {selected_profile.display_name}...",
        )
        driver = webdriver.Chrome(options=options)
    except Exception:
        # Persistent cache is intentionally kept. A failed Chrome start must not
        # force an expensive profile copy on the next retry.
        raise

    driver.set_page_load_timeout(NAVIGATION_TIMEOUT_SECONDS)
    try:
        client_config = getattr(driver.command_executor, "_client_config", None)
        if client_config is not None:
            client_config.timeout = max(NAVIGATION_TIMEOUT_SECONDS + 10, 45)
    except Exception:
        pass

    setattr(driver, "_gpt_profile_dir", str(automation_user_data_dir))
    setattr(driver, "_gpt_selected_profile_directory", selected_profile.directory)
    setattr(driver, "_gpt_selected_profile_name", selected_profile.display_name)

    # Visible/debug mode vẫn maximize như trước. Hidden mode đã nhận kích thước
    # work-area từ command line và sẽ được Win32 guard park off-screen.
    if not CHROME_START_OFFSCREEN:
        try:
            driver.maximize_window()
            time.sleep(0.4)
        except WebDriverException:
            pass

    # Chrome được mở trực tiếp bằng --incognito, không cần hotkey Windows.
    try:
        driver.get("about:blank")
    except Exception:
        pass

    try:
        context_id = get_current_browser_context_id(driver)
    except Exception:
        context_id = ""
    setattr(driver, "_gpt_incognito_context_id", context_id)

    # Chỉ bật off-screen guard khi người dùng CHỦ ĐỘNG chọn chế độ ẩn nền.
    # Ở chế độ hiển thị bình thường, manual minimize được giữ nguyên và không
    # bao giờ bị chuyển thành off-screen.
    try:
        _start_chrome_offscreen_guard(
            driver,
            enabled=CHROME_START_OFFSCREEN,
        )
    except Exception as guard_error:
        print(f"  -> Cảnh báo: không bật được Chrome off-screen guard: {guard_error}")

    print(f"Đã mở Chrome user: {selected_profile.display_name}")
    emit_ui_event(
        "stage",
        search_index=search_index,
        stage="profile_ready",
        message=f"Đã mở Chrome user: {selected_profile.display_name}.",
    )
    return driver


def open_new_tab_background(driver: webdriver.Chrome) -> str:
    """Mở tab mới không dùng bàn phím/mouse và không cần foreground.

    Ưu tiên window.open từ chính tab Incognito hiện tại để tab mới kế thừa cùng
    browser context. Sau đó kiểm tra context; nếu khác thì đóng tab và báo lỗi.
    """
    old_handles = set(driver.window_handles)
    current_handle = driver.current_window_handle
    driver.switch_to.window(current_handle)

    driver.execute_script("window.open('about:blank', '_blank');")
    WebDriverWait(driver, 15).until(
        lambda d: len(set(d.window_handles) - old_handles) >= 1
    )

    new_handles = [h for h in driver.window_handles if h not in old_handles]
    if not new_handles:
        raise RuntimeError("Không tạo được tab mới bằng Selenium/JavaScript.")

    new_handle = new_handles[-1]
    driver.switch_to.window(new_handle)
    time.sleep(0.15)

    expected_context = str(getattr(driver, "_gpt_incognito_context_id", "") or "").strip()
    if expected_context:
        current_context = get_current_browser_context_id(driver)
        if current_context != expected_context:
            try:
                driver.close()
            finally:
                driver.switch_to.window(current_handle)
            raise RuntimeError(
                "Tab background mới không thuộc cùng Incognito context. "
                f"Expected={expected_context!r}, current={current_context!r}"
            )

    return new_handle

def visible_elements(driver: webdriver.Chrome, selector: str):
    return [
        element
        for element in driver.find_elements(By.CSS_SELECTOR, selector)
        if element.is_displayed()
    ]


def find_prompt_box(driver: webdriver.Chrome):
    selectors = [
        "#prompt-textarea",
        '[data-testid="prompt-textarea"]',
        'div[contenteditable="true"]',
        "textarea",
    ]
    deadline = time.time() + PAGE_TIMEOUT_SECONDS
    next_limit_check = 0.0

    while time.time() < deadline:
        now = time.time()
        if now >= next_limit_check:
            if detect_message_limit(driver):
                raise MessageLimitError("__MESSAGE_LIMIT__")
            next_limit_check = now + 0.75

        for selector in selectors:
            for element in visible_elements(driver, selector):
                if element.is_enabled():
                    return element
        time.sleep(0.35)

    raise TimeoutException(
        "Không tìm thấy ô nhập ChatGPT. Trang có thể đang yêu cầu CAPTCHA hoặc đăng nhập."
    )


def dismiss_cookie_banner(driver: webdriver.Chrome) -> None:
    xpath_candidates = [
        "//button[contains(normalize-space(.), 'Từ chối cookie không thiết yếu')]",
        "//button[contains(normalize-space(.), 'Chấp nhận tất cả')]",
        "//button[contains(normalize-space(.), 'Reject non-essential')]",
        "//button[contains(normalize-space(.), 'Accept all')]",
    ]

    for xpath in xpath_candidates:
        try:
            buttons = driver.find_elements(By.XPATH, xpath)
            for button in buttons:
                if button.is_displayed() and button.is_enabled():
                    driver.execute_script("arguments[0].click();", button)
                    time.sleep(0.4)
                    return
        except WebDriverException:
            continue


def get_assistant_messages(driver: webdriver.Chrome):
    """Lấy các câu trả lời assistant trên nhiều phiên bản DOM ChatGPT.

    ChatGPT thường xuyên thay đổi markup. Một số phiên bản/phiên đăng xuất không
    còn data-message-author-role="assistant", nhưng nội dung câu trả lời vẫn
    nằm trong article conversation-turn hoặc div.markdown.prose.

    Hàm thử selector từ đặc hiệu -> fallback. Khi tìm được một nhóm hợp lệ thì
    trả ngay nhóm đó để tránh cùng một answer bị đếm lặp bởi nhiều selector.
    """
    selectors = [
        # DOM cũ / DOM có role rõ ràng.
        '[data-message-author-role="assistant"]',
        'article [data-message-author-role="assistant"]',

        # Một số DOM mới gắn role trực tiếp trên conversation turn.
        'article[data-turn="assistant"]',
        '[data-turn="assistant"]',

        # Fallback rất hữu ích trên ChatGPT web hiện tại: phần nội dung answer
        # thường là markdown/prose trong conversation turn.
        'article[data-testid^="conversation-turn-"] .markdown.prose',
        'article[data-testid^="conversation-turn-"] .markdown',
        'main .markdown.prose',
        'main div.markdown',
        '.markdown.prose',
    ]

    for selector in selectors:
        try:
            elements = []
            seen_ids = set()
            for element in driver.find_elements(By.CSS_SELECTOR, selector):
                try:
                    if not element.is_displayed():
                        continue
                    text = element.text.strip()
                    if not text:
                        continue
                    element_id = element.id
                    if element_id in seen_ids:
                        continue
                    seen_ids.add(element_id)
                    elements.append(element)
                except WebDriverException:
                    continue

            if elements:
                return elements
        except WebDriverException:
            continue

    return []


def set_browser_zoom_125(driver: webdriver.Chrome) -> None:
    body = WebDriverWait(driver, PAGE_TIMEOUT_SECONDS).until(
        lambda current_driver: current_driver.find_element(By.TAG_NAME, "body")
    )
    body.click()
    body.send_keys(Keys.CONTROL, "0")
    time.sleep(0.2)

    # Chrome: 100% -> 110% -> 125%.
    # Dùng phím tắt zoom thật của Chrome để mức zoom hiển thị trên trình duyệt là 125%.
    body.send_keys(Keys.CONTROL, "+")
    time.sleep(0.15)
    body.send_keys(Keys.CONTROL, "+")
    time.sleep(0.4)


def get_user_messages(driver: webdriver.Chrome):
    selectors = [
        '[data-message-author-role="user"]',
        'article [data-message-author-role="user"]',
    ]

    for selector in selectors:
        elements = [
            element
            for element in driver.find_elements(By.CSS_SELECTOR, selector)
            if element.is_displayed() and element.text.strip()
        ]
        if elements:
            return elements

    return []


def find_send_button(driver: webdriver.Chrome):
    """Tìm nút Send/Gửi của composer ChatGPT theo nhiều phiên bản UI."""
    selectors = [
        'button[data-testid="send-button"]',
        'button[data-testid="composer-submit-button"]',
        'button[aria-label="Send prompt"]',
        'button[aria-label="Send message"]',
        'button[aria-label="Gửi lời nhắc"]',
        'button[aria-label="Gửi tin nhắn"]',
        'button[aria-label*="Send"]',
        'button[aria-label*="Gửi"]',
    ]

    for selector in selectors:
        try:
            for button in driver.find_elements(By.CSS_SELECTOR, selector):
                if button.is_displayed() and button.is_enabled():
                    return button
        except WebDriverException:
            continue

    return None


def _normalize_message_text(value: str) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def _composer_text_quick(driver: webdriver.Chrome) -> tuple[bool, str]:
    """Đọc nhanh composer mà không dùng WebDriverWait dài."""
    selectors = [
        "#prompt-textarea",
        '[data-testid="prompt-textarea"]',
        'div[contenteditable="true"]',
        "textarea",
    ]
    for selector in selectors:
        try:
            for box in driver.find_elements(By.CSS_SELECTOR, selector):
                if not box.is_displayed():
                    continue
                content = (
                    box.get_attribute("textContent")
                    or box.get_attribute("value")
                    or box.text
                    or ""
                )
                return True, _normalize_message_text(content)
        except WebDriverException:
            continue
    return False, ""


def _visible_user_message_matches(driver: webdriver.Chrome, prompt: str) -> bool:
    """Xác nhận mạnh: prompt đã xuất hiện thành user message trên trang."""
    expected = _normalize_message_text(prompt)
    if not expected:
        return False
    try:
        messages = get_user_messages(driver)
    except WebDriverException:
        return False
    for message in reversed(messages[-4:]):
        try:
            actual = _normalize_message_text(message.text)
        except WebDriverException:
            continue
        if actual == expected or (len(expected) > 24 and expected in actual):
            return True
    return False


def prompt_was_submitted(
    driver: webdriver.Chrome,
    user_count_before: int,
    assistant_count_before: int,
    expected_prompt: str = "",
) -> bool:
    """Xác nhận prompt đã rời composer và được ChatGPT nhận.

    Dùng nhiều tín hiệu để tránh false-negative khi ChatGPT thay đổi DOM:
    user message tăng/khớp prompt, assistant message tăng, hoặc composer đã clear.
    """
    if expected_prompt and _visible_user_message_matches(driver, expected_prompt):
        return True

    try:
        if len(get_user_messages(driver)) > user_count_before:
            return True
    except WebDriverException:
        pass

    try:
        if len(get_assistant_messages(driver)) > assistant_count_before:
            return True
    except WebDriverException:
        pass

    found_box, content = _composer_text_quick(driver)
    if found_box and not content:
        return True

    # Composer biến mất trong lúc route đổi sang conversation mới cũng là tín hiệu submit.
    if not found_box:
        try:
            current_url = str(driver.current_url or "")
            if "/c/" in current_url or "/uc/" in current_url:
                return True
        except WebDriverException:
            pass

    return False


def _wait_chatgpt_composer_ready(driver: webdriver.Chrome, timeout: float) -> bool:
    """Chờ composer thật sự usable sau renderer/navigation timeout."""
    deadline = time.time() + max(1.0, timeout)
    while time.time() < deadline:
        try:
            if detect_message_limit(driver):
                return True
        except Exception:
            pass
        try:
            found, _ = _composer_text_quick(driver)
            if found:
                return True
        except Exception:
            pass
        time.sleep(0.4)
    return False


def submit_prompt(
    driver: webdriver.Chrome,
    prompt: str,
    assistant_count_before: int,
) -> None:
    """Nhập + gửi prompt và xác nhận chắc chắn prompt đã được nhận."""
    prompt_box = find_prompt_box(driver)
    user_count_before = len(get_user_messages(driver))

    driver.execute_script(
        "arguments[0].scrollIntoView({block: 'center'});",
        prompt_box,
    )
    prompt_box.click()
    prompt_box.send_keys(Keys.CONTROL, "a")
    prompt_box.send_keys(Keys.BACKSPACE)
    prompt_box.send_keys(prompt)
    time.sleep(0.45)

    # Nếu renderer vừa timeout, đôi khi send_keys trả về nhưng React chưa nhận đủ text.
    # Chờ ngắn để composer phản ánh nội dung trước khi submit.
    typed_deadline = time.time() + 4
    while time.time() < typed_deadline:
        found_box, composer_text = _composer_text_quick(driver)
        if found_box and composer_text:
            break
        time.sleep(0.2)

    send_method = "Enter"
    send_button = find_send_button(driver)
    if send_button is not None:
        try:
            driver.execute_script("arguments[0].click();", send_button)
            send_method = "Send button"
        except WebDriverException:
            prompt_box = find_prompt_box(driver)
            prompt_box.send_keys(Keys.ENTER)
    else:
        prompt_box.send_keys(Keys.ENTER)

    verify_deadline = time.time() + SUBMIT_VERIFY_SECONDS
    while time.time() < verify_deadline:
        if detect_message_limit(driver):
            raise RuntimeError("__MESSAGE_LIMIT__")

        if prompt_was_submitted(
            driver,
            user_count_before=user_count_before,
            assistant_count_before=assistant_count_before,
            expected_prompt=prompt,
        ):
            print("  -> Đã gửi prompt.")
            return
        time.sleep(0.5)

    # Chỉ submit lại nếu prompt VẪN còn trong composer. Nếu composer đã clear thì
    # không bấm lần hai để tránh gửi duplicate trong trường hợp DOM user-message đổi.
    found_box, composer_text = _composer_text_quick(driver)
    expected = _normalize_message_text(prompt)
    prompt_still_in_composer = bool(
        found_box and composer_text and (
            composer_text == expected or expected in composer_text or composer_text in expected
        )
    )

    if prompt_still_in_composer:
        try:
            send_button = find_send_button(driver)
            if send_button is not None:
                driver.execute_script("arguments[0].click();", send_button)
                print("  -> Composer vẫn còn prompt, thử Send lần cuối...")
            else:
                prompt_box = find_prompt_box(driver)
                prompt_box.send_keys(Keys.ENTER)
                print("  -> Composer vẫn còn prompt, thử Enter lần cuối...")
        except Exception:
            pass

        second_deadline = time.time() + 8
        while time.time() < second_deadline:
            if detect_message_limit(driver):
                raise RuntimeError("__MESSAGE_LIMIT__")
            if prompt_was_submitted(
                driver,
                user_count_before=user_count_before,
                assistant_count_before=assistant_count_before,
                expected_prompt=prompt,
            ):
                print("  -> Đã gửi prompt.")
                return
            time.sleep(0.5)

    raise PromptSubmissionError(
        "__PROMPT_SUBMIT_FAILED__: Không xác nhận được prompt đã gửi. "
        "Sẽ phục hồi tab/ChromeDriver thay vì dừng toàn bộ chương trình."
    )

def is_login_signup_modal_visible(driver: webdriver.Chrome) -> bool:
    """Kiểm tra popup Đăng nhập/Đăng ký đang che nội dung ChatGPT hay không."""
    script = r"""
    const norm = (s) => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
    const visible = (el) => {
        if (!el) return false;
        const st = getComputedStyle(el);
        if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') return false;
        const r = el.getBoundingClientRect();
        return r.width > 120 && r.height > 80 && r.bottom > 0 && r.right > 0;
    };
    const markers = [
        'đăng nhập hoặc đăng ký',
        'log in or sign up',
        'login or sign up',
        'continue with google',
        'tiếp tục với google'
    ];
    for (const dialog of document.querySelectorAll('[role="dialog"]')) {
        if (!visible(dialog)) continue;
        const t = norm(dialog.innerText);
        if (markers.some(m => t.includes(m))) return true;
    }
    return false;
    """
    try:
        return bool(driver.execute_script(script))
    except WebDriverException:
        return False


def dismiss_login_signup_modal(
    driver: webdriver.Chrome,
    *,
    log_when_closed: bool = False,
) -> bool:
    """Tự đóng popup Đăng nhập/Đăng ký dạng có nút X.

    Chỉ thao tác bên trong element role=dialog có nội dung đăng nhập/đăng ký;
    không click nút Đăng nhập ở header/sidebar.
    """
    script = r"""
    const norm = (s) => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
    const visible = (el) => {
        if (!el) return false;
        const st = getComputedStyle(el);
        if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') return false;
        const r = el.getBoundingClientRect();
        return r.width > 120 && r.height > 80 && r.bottom > 0 && r.right > 0;
    };
    const markers = [
        'đăng nhập hoặc đăng ký',
        'log in or sign up',
        'login or sign up',
        'continue with google',
        'tiếp tục với google'
    ];

    let dialog = null;
    for (const d of document.querySelectorAll('[role="dialog"]')) {
        if (!visible(d)) continue;
        const t = norm(d.innerText);
        if (markers.some(m => t.includes(m))) {
            dialog = d;
            break;
        }
    }
    if (!dialog) return {found:false, clicked:false};

    const directSelectors = [
        'button[aria-label="Close"]',
        'button[aria-label="Đóng"]',
        'button[aria-label*="close" i]',
        'button[aria-label*="đóng" i]',
        'button[title*="close" i]',
        'button[title*="đóng" i]',
        'button[data-testid*="close" i]'
    ];
    for (const sel of directSelectors) {
        const b = dialog.querySelector(sel);
        if (b && visible(b)) {
            b.click();
            return {found:true, clicked:true};
        }
    }

    // Fallback: nút ở góc trên-phải của chính dialog (nút X trong UI hiện tại).
    const dr = dialog.getBoundingClientRect();
    let best = null;
    let bestScore = Infinity;
    for (const b of dialog.querySelectorAll('button')) {
        if (!visible(b)) continue;
        const r = b.getBoundingClientRect();
        const cx = (r.left + r.right) / 2;
        const cy = (r.top + r.bottom) / 2;
        if (cy > dr.top + dr.height * 0.33) continue;
        if (cx < dr.left + dr.width * 0.55) continue;
        const score = Math.abs(dr.right - cx) + Math.abs(dr.top - cy);
        if (score < bestScore) { bestScore = score; best = b; }
    }
    if (best) {
        best.click();
        return {found:true, clicked:true};
    }
    return {found:true, clicked:false};
    """

    closed = False
    for _ in range(3):
        try:
            result = driver.execute_script(script) or {}
        except WebDriverException:
            result = {}

        if not result.get("found"):
            return closed

        if result.get("clicked"):
            time.sleep(0.35)
            if not is_login_signup_modal_visible(driver):
                closed = True
                if log_when_closed:
                    print("  -> Đã tự đóng popup Đăng nhập/Đăng ký")
                return True

        # Fallback ESC nếu nút X chưa được nhận diện/click chưa đóng modal.
        try:
            driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
        except Exception:
            pass
        time.sleep(0.3)
        if not is_login_signup_modal_visible(driver):
            closed = True
            if log_when_closed:
                print("  -> Đã tự đóng popup Đăng nhập/Đăng ký (ESC)")
            return True

    return closed


def is_answer_generating(driver: webdriver.Chrome) -> bool:
    """Kiểm tra ChatGPT còn đang generate hay không."""
    selectors = [
        'button[data-testid="stop-button"]',
        'button[aria-label="Stop generating"]',
        'button[aria-label="Stop streaming"]',
        'button[aria-label*="Stop"]',
        'button[aria-label*="Dừng"]',
    ]

    for selector in selectors:
        try:
            for element in driver.find_elements(By.CSS_SELECTOR, selector):
                if element.is_displayed():
                    return True
        except WebDriverException:
            continue

    return False


def detect_chatgpt_page_error(driver: webdriver.Chrome) -> str:
    """Trả về mô tả lỗi ChatGPT nếu trang hiện lỗi rõ ràng."""
    try:
        body_text = driver.find_element(By.TAG_NAME, "body").text.casefold()
    except Exception:
        return ""

    markers = [
        ("something went wrong", "ChatGPT: Something went wrong"),
        ("there was an error generating a response", "ChatGPT: lỗi tạo câu trả lời"),
        ("network error", "ChatGPT: Network error"),
        ("unable to load conversation", "ChatGPT: không tải được conversation"),
        ("failed to load", "ChatGPT: failed to load"),
        ("đã xảy ra lỗi", "ChatGPT: đã xảy ra lỗi"),
        ("lỗi mạng", "ChatGPT: lỗi mạng"),
        ("không thể tải cuộc trò chuyện", "ChatGPT: không thể tải cuộc trò chuyện"),
    ]

    for marker, label in markers:
        if marker in body_text:
            return label

    return ""


def get_answer_snapshot(driver: webdriver.Chrome, prompt: str) -> dict:
    """Lấy phần text hiển thị SAU bubble prompt, không phụ thuộc selector assistant.

    Cách làm:
    - tìm element nhỏ nhất có innerText đúng bằng prompt;
    - duyệt text node phía sau element đó trong <main>;
    - bỏ composer, button, nav, footer và các chuỗi UI cố định;
    - trả về text + element đầu tiên của vùng answer để scroll khi cần.

    Đây là fallback chính cho ChatGPT guest/incognito khi DOM không còn
    data-message-author-role="assistant".
    """
    script = r"""
    const prompt = arguments[0] || '';
    const norm = (s) => (s || '').replace(/\s+/g, ' ').trim();
    const target = norm(prompt);
    const root = document.querySelector('main') || document.body;

    const visible = (el) => {
        if (!el) return false;
        const style = getComputedStyle(el);
        if (style.display === 'none' || style.visibility === 'hidden') return false;
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
    };

    let promptEl = null;
    const exact = [];
    for (const el of root.querySelectorAll('*')) {
        if (!visible(el)) continue;
        if (['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT','BUTTON'].includes(el.tagName)) continue;
        if (norm(el.innerText) === target && target) exact.push(el);
    }

    if (exact.length) {
        // Element sâu/nhỏ nhất thường chính là bubble text của user.
        exact.sort((a, b) => {
            const areaA = a.getBoundingClientRect().width * a.getBoundingClientRect().height;
            const areaB = b.getBoundingClientRect().width * b.getBoundingClientRect().height;
            if (areaA !== areaB) return areaA - areaB;
            let da = 0, db = 0;
            for (let x=a; x; x=x.parentElement) da++;
            for (let x=b; x; x=x.parentElement) db++;
            return db - da;
        });
        promptEl = exact[0];
    }

    if (!promptEl && target) {
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
        let n;
        while ((n = walker.nextNode())) {
            if (norm(n.nodeValue) === target && n.parentElement && visible(n.parentElement)) {
                promptEl = n.parentElement;
                break;
            }
        }
    }

    if (!promptEl) {
        return {promptFound:false, text:'', nodeCount:0, anchor:null};
    }

    const ignoredClosest = [
        'nav','aside','header','footer','form','button','textarea','input',
        '[contenteditable="true"]','[role="dialog"]'
    ].join(',');

    const ignoredExact = new Set([
        'ChatGPT can make mistakes. Check important info.',
        'ChatGPT có thể mắc lỗi. Hãy kiểm tra thông tin quan trọng.',
        'Hỏi ChatGPT', 'Ask anything', 'Ask ChatGPT'
    ].map(norm));

    const chunks = [];
    const parents = [];
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
        const parent = node.parentElement;
        if (!parent || !visible(parent)) continue;
        if (promptEl.contains(parent)) continue;

        const relation = promptEl.compareDocumentPosition(parent);
        if (!(relation & Node.DOCUMENT_POSITION_FOLLOWING)) continue;

        if (parent.closest(ignoredClosest)) continue;
        if (parent.closest('#keyword-check-badge')) continue;
        if (parent.closest('.keyword-red-overlay')) continue;

        const raw = node.nodeValue || '';
        const cleaned = raw.replace(/\u00a0/g, ' ');
        if (!cleaned.trim()) continue;
        if (ignoredExact.has(norm(cleaned))) continue;
        if (norm(cleaned) === target) continue;

        chunks.push(cleaned);
        parents.push(parent);
    }

    // Ghép nguyên text node; thêm newline nhẹ giữa các block để tránh nối chữ giả.
    let text = '';
    let prevParent = null;
    for (let i = 0; i < chunks.length; i++) {
        const p = parents[i];
        const chunk = chunks[i];
        if (text && prevParent && p !== prevParent) {
            const d1 = getComputedStyle(prevParent).display;
            const d2 = getComputedStyle(p).display;
            const blockish = ['block','list-item','flex','grid','table','table-row','table-cell'];
            if (blockish.includes(d1) || blockish.includes(d2)) text += '\n';
        }
        text += chunk;
        prevParent = p;
    }

    text = text.trim();
    return {
        promptFound:true,
        text,
        nodeCount:chunks.length,
        anchor:parents.length ? parents[0] : null
    };
    """
    result = driver.execute_script(script, prompt) or {}
    return {
        "prompt_found": bool(result.get("promptFound")),
        "text": str(result.get("text") or "").strip(),
        "node_count": int(result.get("nodeCount") or 0),
        "anchor": result.get("anchor"),
    }


def wait_for_new_answer(
    driver: webdriver.Chrome,
    prompt: str,
    search_index: int = 0,
):
    """Chờ text xuất hiện phía sau prompt; không dùng assistant selector."""
    started_at = time.time()
    deadline = started_at + ANSWER_TIMEOUT_SECONDS
    latest_text = ""
    latest_anchor = None
    stable_since: float | None = None
    next_progress_log = started_at

    while time.time() < deadline:
        now = time.time()

        # Popup đăng nhập/đăng ký có thể tự xuất hiện sau vài request guest.
        # Tự đóng để nó không che answer và không làm ảnh bằng chứng bị hỏng.
        dismiss_login_signup_modal(driver, log_when_closed=True)

        if detect_message_limit(driver):
            raise RuntimeError("__MESSAGE_LIMIT__")

        page_error = detect_chatgpt_page_error(driver)
        if page_error:
            raise RuntimeError(f"__CHATGPT_PAGE_ERROR__:{page_error}")

        snapshot = get_answer_snapshot(driver, prompt)
        candidate_text = snapshot["text"]
        generating = is_answer_generating(driver)

        if candidate_text:
            latest_anchor = snapshot["anchor"] or latest_anchor
            if candidate_text == latest_text:
                if stable_since is None:
                    stable_since = now
                elif now - stable_since >= ANSWER_STABLE_SECONDS:
                    return latest_anchor, candidate_text
            else:
                latest_text = candidate_text
                stable_since = now

        if now >= next_progress_log:
            elapsed = int(now - started_at)
            prefix = f"Search {search_index}" if search_index else "Search"
            print(
                f"  -> Chờ câu trả lời: {elapsed}s/{ANSWER_TIMEOUT_SECONDS}s | "
                f"{len(latest_text)} ký tự | "
                f"đang tạo={'Có' if generating else 'Không'}"
            )
            emit_ui_event(
                "waiting",
                search_index=search_index,
                elapsed=elapsed,
                timeout=ANSWER_TIMEOUT_SECONDS,
                text_length=len(latest_text),
                generating=bool(generating),
            )
            next_progress_log = now + ANSWER_PROGRESS_LOG_SECONDS

        time.sleep(0.8)

    if latest_text:
        print(f"  -> Hết thời gian chờ nhưng đã có {len(latest_text)} ký tự, tiếp tục xử lý.")
        return latest_anchor, latest_text

    raise TimeoutException(
        f"Không lấy được text câu trả lời sau {ANSWER_TIMEOUT_SECONDS} giây. "
        "Bản V10 không dùng selector assistant; nếu vẫn lỗi hãy xem log promptFound/nodes."
    )


def _is_message_limit_error(error: BaseException | str | None) -> bool:
    """Only ChatGPT quota signals, never a generic upload/HTTP rate limit."""
    if isinstance(error, MessageLimitError):
        return True
    raw = str(error or "").casefold()
    compact = re.sub(r"[^a-z0-9]+", "", raw)
    return ("messagelimit" in compact or "usagelimit" in compact
            or ("chatgpt" in compact and "ratelimit" in compact))


def detect_message_limit(driver: webdriver.Chrome) -> bool:
    """Inspect service UI, excluding prompts, answers, composer and history."""
    try:
        snapshot = driver.execute_script(r"""
            if (!['chatgpt.com', 'chat.openai.com'].includes(location.hostname)) return '';
            const excluded = '[data-message-author-role], .markdown, .prose, ' +
                '[contenteditable="true"], textarea, input, nav, aside, ' +
                '[data-testid="history"], script, style, template';
            const visible = (el) => {
                if (!el || el.closest(excluded)) return false;
                for (let p = el; p; p = p.parentElement) {
                    const s = getComputedStyle(p);
                    if (s.display === 'none' || s.visibility === 'hidden' ||
                        Number(s.opacity || 1) === 0 || p.hidden) return false;
                }
                const r = el.getBoundingClientRect();
                return r.width > 0 && r.height > 0;
            };
            const pieces = [];
            // Text nodes avoid pulling conversation text through a parent alert
            // or a full-page wrapper. This also covers a full-page quota screen.
            if (!document.body) return '';
            const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
            while (walker.nextNode()) {
                if (visible(walker.currentNode.parentElement))
                    pieces.push(walker.currentNode.textContent || '');
            }
            for (const el of document.querySelectorAll(
                '[role="alert"], [role="dialog"], [aria-live="assertive"], [data-testid*="limit" i]')) {
                if (visible(el)) pieces.push(el.getAttribute('aria-label') || '', el.getAttribute('title') || '');
            }
            return pieces.join(' ').slice(0, 50000);
        """)
        page_text = re.sub(r"\s+", " ", str(snapshot or "").casefold())
    except Exception:
        # A broken/closed tab is not evidence that this account has hit quota.
        # Never fall back to body.text, which includes the user's conversation.
        return False
    markers = (
        "usage limit", "message limit", "message cap", "limit resets",
        "daily limit", "weekly limit", "usage cap", "free plan limit",
        "out of messages", "no messages left", "0 messages left",
        "run out of messages", "giới hạn tin nhắn", "đã đạt giới hạn",
        "đạt giới hạn sử dụng", "đã hết lượt", "hết lượt sử dụng",
    )
    limited = any(marker in page_text for marker in markers) or bool(re.search(
        r"you(?:['’]ve| have) (?:reached|hit).{0,100}limit|"
        r"(?:rate limit|too many requests).{0,120}(?:try again|reset)|"
        r"(?:try again|reset).{0,120}(?:rate limit|too many requests)", page_text))
    if limited:
        profile = getattr(driver, '_gpt_selected_profile_directory', None)
        if isinstance(profile, str):
            remember_reset(profile, page_text)
    return limited


_reset_deadlines = {}


def remember_reset(profile, text):
    from datetime import datetime, timedelta
    delay = None
    relative = re.search(r"(?:try again in|resets? in|thử lại sau|đặt lại sau)\s+(\d+)\s*(minutes?|hours?|seconds?|phút|giờ|giây)\b", text)
    if relative:
        amount, unit = relative.groups()
        delay = int(amount) * (3600 if unit.startswith(('hour','giờ')) else 60 if unit.startswith(('min','phút')) else 1)
        extra = re.match(r"\s*(?:and |và )?(\d+)\s*(minutes?|phút)\b", text[relative.end():])
        if extra and unit.startswith(('hour','giờ')):
            delay += int(extra.group(1))*60
    else:
        clock = re.search(r"(?:resets? at|try again (?:at|after)|thử lại (?:lúc|sau)|đặt lại lúc)\s+(\d{1,2}):(\d{2})\s*(am|pm)?", text)
        if clock:
            hour, minute, period = clock.groups()
            hour, minute = int(hour), int(minute)
            if minute < 60 and (1 <= hour <= 12 if period else hour < 24):
                now = datetime.now()
                if period:
                    hour = hour % 12 + (12 if period == 'pm' else 0)
                when = now.replace(hour=hour,minute=minute,second=0,microsecond=0)
                if when <= now:
                    when += timedelta(days=1)
                delay = (when-now).total_seconds()
    _reset_deadlines[profile] = time.monotonic()+delay if delay is not None else float('inf')


def available_profiles(profiles, start):
    for index in list(range(start,len(profiles))) + list(range(min(start,len(profiles)-1))):
        directory = profiles[index].directory
        deadline = _reset_deadlines.get(directory)
        if index < start and deadline is None:
            continue
        if deadline is not None and time.monotonic() < deadline:
            continue
        _reset_deadlines.pop(directory,None)
        yield index



def normalize_reference_domain(value: str) -> str:
    """Chuẩn hóa domain người dùng nhập: URL hoặc hostname đều được."""
    raw = (value or "").strip()
    if not raw:
        return ""
    candidate = raw if "://" in raw else "https://" + raw
    try:
        host = (urlparse(candidate).hostname or "").strip().lower().rstrip(".")
    except Exception:
        host = ""
    if host.startswith("www."):
        host = host[4:]
    if not host or "." not in host:
        raise ValueError(
            f"Domain lấy link nguồn không hợp lệ: {value!r}. Ví dụ hợp lệ: mbbank.com.vn"
        )
    return host


def load_reference_domains(domain_file: Path) -> list[str]:
    """Đọc TXT website: mỗi dòng một domain/URL, bỏ trống/comment/trùng."""
    path = Path(domain_file).expanduser().resolve()
    if not path.exists():
        raise FileNotFoundError(f"Không tìm thấy file TXT website: {path}")

    domains: list[str] = []
    seen: set[str] = set()
    for line_no, raw_line in enumerate(
        path.read_text(encoding="utf-8-sig").splitlines(), start=1
    ):
        value = raw_line.strip()
        if not value or value.startswith("#"):
            continue
        try:
            domain = normalize_reference_domain(value)
        except ValueError as error:
            raise ValueError(
                f"TXT website dòng {line_no} không hợp lệ: {value!r}. {error}"
            ) from error
        if domain and domain not in seen:
            seen.add(domain)
            domains.append(domain)

    if not domains:
        raise ValueError("File TXT website không có domain hợp lệ.")
    return domains


def _unwrap_reference_candidate(url: str, depth: int = 0) -> list[str]:
    """Trả về URL gốc và các URL đích có thể nằm trong query redirect."""
    raw = (url or "").strip()
    if not raw or depth > 2:
        return []
    try:
        parsed = urlparse(raw)
    except Exception:
        return []
    if parsed.scheme not in {"http", "https"}:
        return []

    candidates = [raw]
    query = parse_qs(parsed.query)
    for key in (
        "url", "q", "u", "target", "dest", "destination", "redirect", "redirect_url"
    ):
        for value in query.get(key, []):
            decoded = unquote(str(value or "").strip())
            if decoded.startswith(("http://", "https://")):
                candidates.extend(_unwrap_reference_candidate(decoded, depth + 1))
    return candidates


_REFERENCE_TRACKING_QUERY_KEYS = {
    "gclid", "dclid", "fbclid", "msclkid", "mc_cid", "mc_eid",
    "igshid", "yclid", "gbraid", "wbraid", "srsltid",
}


def _canonicalize_reference_url(url: str) -> str:
    """Chuẩn hóa URL nguồn để loại trùng nhưng không làm mất query chức năng.

    Chỉ bỏ fragment và các tham số tracking phổ biến (utm_*, fbclid, gclid...).
    Các query có ý nghĩa nội dung như ?id=, ?page=, ?product= vẫn được giữ nguyên.
    """
    raw = (url or "").strip()
    if not raw:
        return ""
    try:
        parsed = urlparse(raw)
        if parsed.scheme.lower() not in {"http", "https"}:
            return raw
        kept = []
        for key, value in parse_qsl(parsed.query, keep_blank_values=True):
            lowered = key.lower().strip()
            if lowered.startswith("utm_") or lowered in _REFERENCE_TRACKING_QUERY_KEYS:
                continue
            kept.append((key, value))
        query = urlencode(kept, doseq=True)
        return parsed._replace(query=query, fragment="").geturl()
    except Exception:
        return raw.split("#", 1)[0]


def _reference_url_matches_domain(url: str, target_domain: str) -> bool:
    try:
        host = (urlparse(url).hostname or "").lower().rstrip(".")
    except Exception:
        return False
    if host.startswith("www."):
        host = host[4:]
    return host == target_domain or host.endswith("." + target_domain)


def extract_reference_links_for_domains(
    driver: webdriver.Chrome,
    prompt: str,
    target_domains: list[str],
) -> list[str]:
    """Find source URLs by scanning the complete live HTML after the answer.

    If Website/domain is empty in the UI, retain all external HTTP(S) URLs found
    in the page HTML. Domain filtering and URL canonicalization happen below.
    """
    from features.chatgpt_checker.source_links import collect_source_url_candidates

    domains = list(dict.fromkeys(
        normalize_reference_domain(value)
        for value in (target_domains or []) if str(value or '').strip()
    ))

    def candidates(raw: str) -> list[str]:
        # Also decode URL targets inside redirect wrappers (e.g. ?url=https%3A...).
        return _unwrap_reference_candidate(str(raw or ''))

    def useful(candidate: str) -> bool:
        parsed = urlparse(candidate)
        host = (parsed.hostname or '').lower().rstrip('.')
        # Keep actual external citations, not ChatGPT app navigation URLs.
        if not host or host in {'chatgpt.com', 'www.chatgpt.com'}:
            return False
        return (any(_reference_url_matches_domain(candidate, d) for d in domains)
                if domains else True)

    def matches(raw: str) -> bool:
        return any(useful(url) for url in candidates(raw))

    try:
        raw_urls, diag = collect_source_url_candidates(driver, prompt, matches)
    except Exception as error:
        print(f'  -> Lỗi thu thập link nguồn: {type(error).__name__}: {error}')
        return []

    matched: list[str] = []
    seen: set[str] = set()
    for raw in raw_urls:
        for candidate in candidates(raw):
            if not useful(candidate):
                continue
            cleaned = _canonicalize_reference_url(candidate)
            if cleaned and cleaned not in seen:
                seen.add(cleaned)
                matched.append(cleaned)
            # The wrapper URL and decoded final URL should not both be stored.
            break

    print(
        f'  -> Link nguồn: {len(matched)} khớp / {len(raw_urls)} URL tìm thấy trong HTML; '
        f'HTML={diag.get("htmlChars", 0)} ký tự, '
        f'answer={diag.get("answerFound")}, prompt={diag.get("promptFound")}, '
        f'shadow_roots={diag.get("shadowRoots", 0)}, '
        f'iframes={diag.get("iframeDocuments", 0)}, '
        f'target_matches={diag.get("targetMatches", 0)}'
    )
    if not matched and domains:
        print('  -> Không tìm thấy URL thuộc website đã chọn trong HTML của trang.')
    for link in matched:
        print(f'     {link}')
    return matched


def remove_previous_annotations(driver: webdriver.Chrome) -> None:
    driver.execute_script(
        """
        document.querySelectorAll('.keyword-red-box').forEach((span) => {
            const parent = span.parentNode;
            if (parent) {
                // Unwrap nhưng giữ nguyên toàn bộ child element/formatting/link bên trong.
                while (span.firstChild) parent.insertBefore(span.firstChild, span);
                parent.removeChild(span);
                parent.normalize();
            }
        });
        document.querySelectorAll('.keyword-red-overlay').forEach(el => el.remove());
        document.getElementById('toolseo-hide-keyword-box')?.remove();

        const badge = document.getElementById('keyword-check-badge');
        if (badge) badge.remove();
        """
    )

def highlight_keywords_v26_text(
    driver: webdriver.Chrome,
    prompt: str,
    keywords: list[str],
) -> dict[str, int]:
    """V20: match keyword robustly kể cả text là link/underline hoặc bị tách nhiều DOM node.

    Xử lý các case như:
    - `MB Bank` được render bằng <a>, <span>, <strong> hoặc CSS underline;
    - `MB Bank...`, `, MB Bank...` vẫn match vì dấu câu không phá word boundary;
    - text có NBSP/narrow-space/zero-width/word-joiner/bidi mark vẫn được normalize;
    - keyword bị chia thành nhiều text node inline vẫn ghép lại để tìm;
    - chỉ scan vùng câu trả lời sau prompt và bỏ UI/citation/source.
    """
    if not keywords:
        raise ValueError("Danh sách từ khóa rỗng.")

    remove_previous_annotations(driver)

    script = r"""
    const prompt = arguments[0] || '';
    const keywords = arguments[1] || [];

    // Các ký tự format/ẩn hay xuất hiện trong link, citation hoặc UI render.
    const INVISIBLE_RE = /[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/gu;
    const UNDERLINE_COMBINING_RE = /[\u0331\u0332\u0333\u0347\u035F]/gu;
    const SPACE_RE = /[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]+/gu;

    const canonical = (s) => (s || '')
        .normalize('NFC')
        .replace(INVISIBLE_RE, '')
        .replace(UNDERLINE_COMBINING_RE, '')
        .replace(SPACE_RE, ' ')
        .trim();

    const target = canonical(prompt);
    const pageRoot = document.querySelector('main') || document.body;

    const emptyCounts = {};
    for (const k of keywords) emptyCounts[k] = 0;

    const visibleForScan = (el) => {
        if (!el) return false;
        if (el.closest('[hidden], [aria-hidden="true"]')) return false;
        const style = getComputedStyle(el);
        if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') {
            return false;
        }
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
    };

    // 1) Tìm prompt bubble hiện tại.
    let promptEl = null;
    const exact = [];
    for (const el of pageRoot.querySelectorAll('*')) {
        if (!visibleForScan(el)) continue;
        if (['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT','BUTTON'].includes(el.tagName)) continue;
        if (target && canonical(el.innerText || '') === target) exact.push(el);
    }

    if (exact.length) {
        exact.sort((a, b) => {
            const ar = a.getBoundingClientRect();
            const br = b.getBoundingClientRect();
            const areaDiff = (ar.width * ar.height) - (br.width * br.height);
            if (areaDiff !== 0) return areaDiff;
            let da = 0, db = 0;
            for (let x = a; x; x = x.parentElement) da++;
            for (let x = b; x; x = x.parentElement) db++;
            return db - da;
        });
        promptEl = exact[0];
    }

    if (!promptEl && target) {
        const pw = document.createTreeWalker(pageRoot, NodeFilter.SHOW_TEXT);
        let pn;
        while ((pn = pw.nextNode())) {
            const pe = pn.parentElement;
            if (!pe || !visibleForScan(pe)) continue;
            if (canonical(pn.nodeValue || '') === target) {
                promptEl = pe;
                break;
            }
        }
    }

    if (!promptEl) {
        return {
            counts: emptyCounts,
            visualTotal: 0,
            firstKeyword: '',
            firstVisible: false,
            answerRootFound: false,
            debugFlat: ''
        };
    }

    // 2) Ưu tiên tìm container của assistant turn thay vì chỉ markdown con đầu tiên.
    let answerRoot = null;
    const assistantSelectors = [
        '[data-message-author-role="assistant"]',
        '[data-turn="assistant"]',
        'article[data-testid^="conversation-turn-"]'
    ];

    for (const selector of assistantSelectors) {
        for (const el of pageRoot.querySelectorAll(selector)) {
            if (!visibleForScan(el)) continue;
            if (promptEl.contains(el) || el.contains(promptEl)) continue;
            const relation = promptEl.compareDocumentPosition(el);
            if (!(relation & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
            const txt = canonical(el.innerText || '');
            if (!txt || txt === target) continue;
            answerRoot = el;
            break;
        }
        if (answerRoot) break;
    }

    // Fallback: markdown/prose sau prompt.
    if (!answerRoot) {
        const candidateSelectors = [
            '.markdown.prose', '.prose.markdown', '.markdown', '.prose', '[class*="markdown"]'
        ];
        for (const selector of candidateSelectors) {
            for (const el of pageRoot.querySelectorAll(selector)) {
                if (!visibleForScan(el)) continue;
                if (promptEl.contains(el) || el.contains(promptEl)) continue;
                const relation = promptEl.compareDocumentPosition(el);
                if (!(relation & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
                const txt = canonical(el.innerText || '');
                if (!txt || txt === target) continue;
                answerRoot = el;
                break;
            }
            if (answerRoot) break;
        }
    }

    const scanRoot = answerRoot || pageRoot;

    const ignoredExact = new Set([
        'ChatGPT can make mistakes. Check important info.',
        'ChatGPT có thể mắc lỗi. Hãy kiểm tra thông tin quan trọng.',
        'Hỏi ChatGPT', 'Ask anything', 'Ask ChatGPT',
        'Nguồn', 'Sources', 'Source'
    ].map(canonical));

    const ancestorLooksLikeUi = (el) => {
        let x = el;
        for (let depth = 0; x && depth < 10; depth++, x = x.parentElement) {
            if (x.matches && x.matches('button,[role="button"],[role="dialog"],form,textarea,input,[contenteditable="true"]')) {
                return true;
            }
            const testId = (x.getAttribute && (x.getAttribute('data-testid') || '')) || '';
            const aria = (x.getAttribute && (x.getAttribute('aria-label') || '')) || '';
            const title = (x.getAttribute && (x.getAttribute('title') || '')) || '';
            const cls = String(x.className || '');
            const combined = `${testId} ${aria} ${title} ${cls}`.toLowerCase();
            if (/citation|sources?\b|reference|footnote|composer|prompt-textarea/.test(combined)) return true;
        }
        return false;
    };

    // 3) Lấy toàn bộ text nodes trong answer. Link/underline KHÔNG bị loại.
    const nodes = [];
    const walker = document.createTreeWalker(scanRoot, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
        const parent = node.parentElement;
        if (!parent || !visibleForScan(parent)) continue;
        if (parent.closest('.keyword-red-overlay,#keyword-check-badge')) continue;
        if (ancestorLooksLikeUi(parent)) continue;

        if (!answerRoot) {
            if (promptEl.contains(parent)) continue;
            const relation = promptEl.compareDocumentPosition(parent);
            if (!(relation & Node.DOCUMENT_POSITION_FOLLOWING)) continue;
        }

        const raw = node.nodeValue || '';
        if (!canonical(raw)) continue;
        if (ignoredExact.has(canonical(raw))) continue;
        if (canonical(raw) === target) continue;
        nodes.push(node);
    }

    // 4) Flatten DOM nhưng giữ map về node thật.
    //    Quan trọng: text node inline khác nhau được nối bằng space hợp lý,
    //    không chèn newline chỉ vì <a>/<span>/<strong> khác DOM.
    let flat = '';
    const mapStart = [];
    const mapEnd = [];

    const isInvisible = (ch) => /[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/u.test(ch);
    const isUnderlineCombining = (ch) => /[\u0331\u0332\u0333\u0347\u035F]/u.test(ch);
    const isWhitespace = (ch) => /[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]/u.test(ch);

    function appendSpace(pointNode=null, startOffset=0, endOffset=0) {
        if (!flat || flat.endsWith(' ')) return;
        flat += ' ';
        mapStart.push(pointNode ? {node: pointNode, offset: startOffset} : null);
        mapEnd.push(pointNode ? {node: pointNode, offset: endOffset} : null);
    }

    function nearestAnchor(el) {
        return el && el.closest ? el.closest('a') : null;
    }

    function nearestBlock(el) {
        let x = el;
        while (x && x !== scanRoot) {
            const d = getComputedStyle(x).display;
            if (['block','list-item','flex','grid','table','table-row','table-cell'].includes(d)) return x;
            x = x.parentElement;
        }
        return scanRoot;
    }

    let prevNode = null;
    let prevBlock = null;
    let prevAnchor = null;

    for (const n of nodes) {
        const parent = n.parentElement;
        const block = nearestBlock(parent);
        const anchor = nearestAnchor(parent);

        if (flat && prevNode) {
            // Nếu đang trong cùng một link thì tuyệt đối không chèn separator do DOM split.
            // Nếu khác block thật sự thì chèn space, không newline, để phrase vẫn bắt được
            // khi ChatGPT split phrase qua các span/link wrapper.
            if (!(anchor && prevAnchor && anchor === prevAnchor)) {
                if (block !== prevBlock) appendSpace();
            }
        }

        const raw = n.nodeValue || '';
        for (let i = 0; i < raw.length; i++) {
            const ch = raw[i];
            if (isInvisible(ch) || isUnderlineCombining(ch)) continue;

            if (isWhitespace(ch)) {
                appendSpace(n, i, i + 1);
                continue;
            }

            flat += ch;
            mapStart.push({node: n, offset: i});
            mapEnd.push({node: n, offset: i + 1});
        }

        prevNode = n;
        prevBlock = block;
        prevAnchor = anchor;
    }

    const canonicalKeyword = canonical;
    const wordCharacter = /[\p{L}\p{N}_]/u;
    const counts = {};
    const matches = [];

    for (let keywordIndex = 0; keywordIndex < keywords.length; keywordIndex++) {
        const originalKeyword = keywords[keywordIndex];
        const keyword = canonicalKeyword(originalKeyword);
        counts[originalKeyword] = 0;
        if (!keyword) continue;

        let from = 0;
        while (from <= flat.length - keyword.length) {
            const start = flat.indexOf(keyword, from);
            if (start === -1) break;
            const end = start + keyword.length;

            const before = start > 0 ? flat[start - 1] : '';
            const after = end < flat.length ? flat[end] : '';
            const startsWord = wordCharacter.test(keyword[0] || '');
            const endsWord = wordCharacter.test(keyword[keyword.length - 1] || '');

            // Dấu câu như comma, period, ellipsis, colon... đều hợp lệ vì không phải wordCharacter.
            const validLeft = !startsWord || !before || !wordCharacter.test(before);
            const validRight = !endsWord || !after || !wordCharacter.test(after);

            if (validLeft && validRight) {
                // Tìm điểm DOM đầu/cuối thực, bỏ qua separator synthetic nếu có.
                let s = start;
                while (s < end && !mapStart[s]) s++;
                let e = end - 1;
                while (e >= start && !mapEnd[e]) e--;

                const startPoint = s < end ? mapStart[s] : null;
                const endPoint = e >= start ? mapEnd[e] : null;

                if (startPoint && endPoint) {
                    counts[originalKeyword] += 1;
                    matches.push({
                        start, end,
                        keyword: originalKeyword,
                        canonical: keyword,
                        keywordIndex,
                        length: keyword.length,
                        startPoint, endPoint
                    });
                }
            }

            from = start + Math.max(keyword.length, 1);
        }
    }

    // Visual: cùng vị trí ưu tiên keyword dài hơn (MB Bank trước MB).
    matches.sort((a, b) => a.start - b.start || b.length - a.length || a.keywordIndex - b.keywordIndex);
    const selected = [];
    let occupiedUntil = -1;
    for (const m of matches) {
        if (m.start >= occupiedUntil) {
            selected.push(m);
            occupiedUntil = m.end;
        }
    }

    function makeRange(m) {
        try {
            const range = document.createRange();
            range.setStart(m.startPoint.node, m.startPoint.offset);
            range.setEnd(m.endPoint.node, m.endPoint.offset);
            return range;
        } catch (e) {
            return null;
        }
    }

    let targetMatch = null;
    let targetRange = null;
    for (const m of selected) {
        const range = makeRange(m);
        if (!range || range.collapsed) continue;
        const el = m.startPoint.node.parentElement;
        if (!el) continue;

        try {
            el.scrollIntoView({behavior:'instant', block:'center', inline:'nearest'});
        } catch (e) {
            try { el.scrollIntoView(true); } catch (_) {}
        }
        targetMatch = m;
        targetRange = range;
        break;
    }

    let visualTotal = 0;
    let firstKeyword = '';
    let firstVisible = false;

    // V34: KHÔNG dùng overlay position:fixed nữa.
    // Overlay theo tọa độ sẽ bị lệch khi ChatGPT render thêm citation/source hoặc
    // thay đổi chiều cao layout sau khi đã đo getClientRects(). Thay vào đó,
    // bọc chính Range keyword bằng span có outline. Span nằm trong DOM cùng chữ,
    // nên scroll/layout/zoom thay đổi thì khung luôn đi theo đúng keyword.
    if (targetMatch && targetRange) {
        try {
            const span = document.createElement('span');
            span.className = 'keyword-red-box';
            span.dataset.keyword = targetMatch.keyword;
            span.dataset.source = 'v34-range-wrapper';
            span.style.display = 'inline';
            span.style.outline = '3px solid #ff0000';
            span.style.outlineOffset = '2px';
            span.style.borderRadius = '2px';
            span.style.background = 'rgba(255,0,0,0.035)';
            span.style.boxDecorationBreak = 'clone';
            span.style.webkitBoxDecorationBreak = 'clone';

            const fragment = targetRange.extractContents();
            span.appendChild(fragment);
            targetRange.insertNode(span);
            span.normalize();

            try {
                span.scrollIntoView({behavior:'instant', block:'center', inline:'nearest'});
            } catch (_) {}
            void document.body.offsetHeight;

            const r = span.getBoundingClientRect();
            if (r.width > 0 && r.height > 0) {
                visualTotal = 1;
                firstKeyword = targetMatch.keyword;
                firstVisible = true;
            }
        } catch (e) {
            // Nếu browser từ chối wrap Range hiếm gặp thì không vẽ overlay stale.
            // Counts vẫn giữ nguyên; screenshot chỉ thiếu khung thay vì khoanh sai chỗ.
        }
    }

    return {
        counts,
        visualTotal,
        firstKeyword,
        firstVisible,
        answerRootFound: !!answerRoot,
        debugFlat: flat.slice(0, 5000)
    };
    """

    result = driver.execute_script(script, prompt, keywords) or {}
    raw_counts = result.get("counts", {}) or {}
    counts = {keyword: int(raw_counts.get(keyword, 0)) for keyword in keywords}

    return counts



def highlight_keywords_v27_link_fallback(
    driver: webdriver.Chrome,
    prompt: str,
    keywords: list[str],
) -> dict[str, int]:
    """V32: matcher thứ 2 luôn chạy sau V26 để bắt keyword dạng link/interactive.

    ChatGPT không phải lúc nào cũng dùng thẻ <a>. Một số text gạch chân/có dẫn link
    có thể được render bằng button/span/div với cursor:pointer hoặc CSS underline.
    Vì vậy matcher này quét rộng hơn nhưng vẫn chỉ lấy element nằm sau prompt.
    """
    if not keywords:
        return {}

    script = r"""
    const prompt = arguments[0] || '';
    const keywords = arguments[1] || [];

    const INVISIBLE_RE = /[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/gu;
    const UNDERLINE_COMBINING_RE = /[\u0331\u0332\u0333\u0347\u035F]/gu;
    const SPACE_RE = /[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]+/gu;

    const canonical = (s) => (s || '')
        .normalize('NFC')
        .replace(INVISIBLE_RE, '')
        .replace(UNDERLINE_COMBINING_RE, '')
        .replace(SPACE_RE, ' ')
        .trim();

    const target = canonical(prompt);
    const pageRoot = document.querySelector('main') || document.body;
    const counts = {};
    for (const k of keywords) counts[k] = 0;

    const visible = (el) => {
        if (!el) return false;
        if (el.closest('[hidden], [aria-hidden="true"]')) return false;
        const st = getComputedStyle(el);
        if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') return false;
        const r = el.getBoundingClientRect();
        return r.width > 0 && r.height > 0;
    };

    // Tìm prompt hiện tại.
    let promptEl = null;
    const exact = [];
    for (const el of pageRoot.querySelectorAll('*')) {
        if (!visible(el)) continue;
        if (['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT'].includes(el.tagName)) continue;
        if (target && canonical(el.innerText || '') === target) exact.push(el);
    }
    if (exact.length) {
        exact.sort((a, b) => {
            const ar = a.getBoundingClientRect();
            const br = b.getBoundingClientRect();
            const areaDiff = (ar.width * ar.height) - (br.width * br.height);
            if (areaDiff !== 0) return areaDiff;
            let da = 0, db = 0;
            for (let x = a; x; x = x.parentElement) da++;
            for (let x = b; x; x = x.parentElement) db++;
            return db - da;
        });
        promptEl = exact[0];
    }
    if (!promptEl && target) {
        const walker = document.createTreeWalker(pageRoot, NodeFilter.SHOW_TEXT);
        let n;
        while ((n = walker.nextNode())) {
            const el = n.parentElement;
            if (!el || !visible(el)) continue;
            if (canonical(n.nodeValue || '') === target) {
                promptEl = el;
                break;
            }
        }
    }
    if (!promptEl) return {counts, candidates:0, found:[]};

    const wordCharacter = /[\p{L}\p{N}_]/u;
    const boundaryMatch = (haystack, needle) => {
        let from = 0;
        while (from <= haystack.length - needle.length) {
            const s = haystack.indexOf(needle, from);
            if (s < 0) return -1;
            const e = s + needle.length;
            const before = s > 0 ? haystack[s - 1] : '';
            const after = e < haystack.length ? haystack[e] : '';
            const okL = !wordCharacter.test(needle[0] || '') || !before || !wordCharacter.test(before);
            const okR = !wordCharacter.test(needle[needle.length - 1] || '') || !after || !wordCharacter.test(after);
            if (okL && okR) return s;
            from = s + Math.max(1, needle.length);
        }
        return -1;
    };

    const isAfterPrompt = (el) => {
        if (promptEl.contains(el) || el.contains(promptEl)) return false;
        const relation = promptEl.compareDocumentPosition(el);
        return !!(relation & Node.DOCUMENT_POSITION_FOLLOWING);
    };

    const looksInteractive = (el) => {
        if (!visible(el) || !isAfterPrompt(el)) return false;
        if (el.closest('.keyword-red-overlay,#keyword-check-badge')) return false;
        if (el.matches('textarea,input,form')) return false;

        // Loại composer / action UI rõ ràng.
        const attrs = `${el.getAttribute('data-testid') || ''} ${el.getAttribute('aria-label') || ''} ${el.getAttribute('title') || ''} ${String(el.className || '')}`.toLowerCase();
        if (/composer|prompt-textarea|copy|share|thumb|feedback|regenerate|microphone|voice|sidebar|new-chat/.test(attrs)) return false;

        if (el.matches('a,[role="link"],button,[role="button"]')) return true;

        const st = getComputedStyle(el);
        const decoration = `${st.textDecorationLine || ''} ${st.textDecoration || ''}`.toLowerCase();
        if (decoration.includes('underline')) return true;
        if ((st.cursor || '').toLowerCase() === 'pointer') return true;

        // Một số wrapper không có underline trực tiếp nhưng parent gần nhất có.
        let p = el.parentElement;
        for (let i = 0; p && i < 3; i++, p = p.parentElement) {
            const ps = getComputedStyle(p);
            const pd = `${ps.textDecorationLine || ''} ${ps.textDecoration || ''}`.toLowerCase();
            if (p.matches('a,[role="link"],button,[role="button"]') || pd.includes('underline') || (ps.cursor || '').toLowerCase() === 'pointer') {
                return true;
            }
        }
        return false;
    };

    // Quét tất cả element tương tác/gạch chân sau prompt.
    const candidates = [];
    for (const el of pageRoot.querySelectorAll('*')) {
        if (!looksInteractive(el)) continue;
        const txt = canonical(el.innerText || el.textContent || '');
        if (!txt || txt === target) continue;

        // Bỏ element quá lớn chứa cả đoạn dài; ưu tiên node text gần keyword.
        if (txt.length > 240) continue;
        candidates.push({el, txt});
    }

    const matches = [];
    for (const original of keywords) {
        const needle = canonical(original);
        if (!needle) continue;

        let best = null;
        for (const item of candidates) {
            const pos = boundaryMatch(item.txt, needle);
            if (pos < 0) continue;
            const r = item.el.getBoundingClientRect();
            const score = item.txt.length * 1000 + Math.round(r.width * r.height);
            if (!best || score < best.score) {
                best = {el:item.el, txt:item.txt, score, pos};
            }
        }

        if (best) {
            counts[original] = 1;
            matches.push({keyword:original, length:needle.length, el:best.el});
        }
    }

    // Khoanh link/interactive match. Chỉ matcher fallback mới vẽ các keyword
    // mà matcher text chính chưa bắt được (được lọc từ Python).
    matches.sort((a,b) => b.length - a.length);

    // Scroll tới match trước khi bọc Range. V34 dùng span gắn trực tiếp vào chữ,
    // nên sau đó trang có scroll/reflow thì khung vẫn đi cùng keyword.
    if (matches.length) {
        try {
            matches[0].el.scrollIntoView({behavior:'instant', block:'center', inline:'nearest'});
        } catch (_) {}
        void document.body.offsetHeight;
    }

    // Tạo Range chính xác cho riêng substring keyword bên trong element tương tác.
    // Không dùng bounding box của cả <a>/<button>/wrapper vì wrapper có thể chứa
    // icon/citation hoặc chỉ phủ một phần text, làm khung rộng/hẹp sai.
    function exactKeywordRange(rootEl, originalKeyword) {
        const needle = canonical(originalKeyword);
        if (!rootEl || !needle) return null;

        let flat = '';
        const starts = [];
        const ends = [];
        const walker = document.createTreeWalker(rootEl, NodeFilter.SHOW_TEXT);
        let n;

        const appendSpace = (node=null, startOffset=0, endOffset=0) => {
            if (!flat || flat.endsWith(' ')) return;
            flat += ' ';
            starts.push(node ? {node, offset:startOffset} : null);
            ends.push(node ? {node, offset:endOffset} : null);
        };

        while ((n = walker.nextNode())) {
            const parent = n.parentElement;
            if (!parent || !visible(parent)) continue;
            const raw = n.nodeValue || '';

            for (let i = 0; i < raw.length; i++) {
                const ch = raw[i];
                if (/[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/u.test(ch)) continue;
                if (/[\u0331\u0332\u0333\u0347\u035F]/u.test(ch)) continue;
                if (/[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]/u.test(ch)) {
                    appendSpace(n, i, i + 1);
                    continue;
                }
                flat += ch;
                starts.push({node:n, offset:i});
                ends.push({node:n, offset:i + 1});
            }
        }

        // DOM text của ChatGPT thông thường đã ở NFC; normalize để so khớp.
        const haystack = canonical(flat);
        const pos = boundaryMatch(haystack, needle);
        if (pos < 0) return null;

        // canonical() ở đây chỉ bỏ ký tự ẩn/gộp whitespace; mapping flat giữ cùng
        // chỉ số trong các case link/interactive thường gặp. Tìm điểm DOM thật gần nhất.
        let s = pos;
        const end = pos + needle.length;
        while (s < end && !starts[s]) s++;
        let e = end - 1;
        while (e >= pos && !ends[e]) e--;
        if (s >= end || e < pos) return null;

        try {
            const range = document.createRange();
            range.setStart(starts[s].node, starts[s].offset);
            range.setEnd(ends[e].node, ends[e].offset);
            return range;
        } catch (_) {
            return null;
        }
    }

    // Chỉ cần một khung bằng chứng. Dùng wrapper gắn trực tiếp vào keyword để
    // không bao giờ bị lệch khi trang tự reflow sau khi citation/source render.
    for (const item of matches.slice(0, 1)) {
        let targetEl = item.el;

        // Lấy wrapper tương tác gần nhất nếu nó vẫn chứa đúng keyword.
        let p = item.el;
        for (let i = 0; p && i < 4; i++, p = p.parentElement) {
            const st = getComputedStyle(p);
            const dec = `${st.textDecorationLine || ''} ${st.textDecoration || ''}`.toLowerCase();
            if (p.matches('a,[role="link"],button,[role="button"]') || dec.includes('underline')) {
                const t = canonical(p.innerText || p.textContent || '');
                if (boundaryMatch(t, canonical(item.keyword)) >= 0 && t.length <= 240) {
                    targetEl = p;
                    break;
                }
            }
        }

        const range = exactKeywordRange(targetEl, item.keyword);
        if (!range || range.collapsed) continue;

        try {
            const span = document.createElement('span');
            span.className = 'keyword-red-box';
            span.dataset.keyword = item.keyword;
            span.dataset.source = 'v34-interactive-wrapper';
            span.style.display = 'inline';
            span.style.outline = '3px solid #ff0000';
            span.style.outlineOffset = '2px';
            span.style.borderRadius = '2px';
            span.style.background = 'rgba(255,0,0,0.035)';
            span.style.boxDecorationBreak = 'clone';
            span.style.webkitBoxDecorationBreak = 'clone';

            const fragment = range.extractContents();
            span.appendChild(fragment);
            range.insertNode(span);
            span.normalize();
            try {
                span.scrollIntoView({behavior:'instant', block:'center', inline:'nearest'});
            } catch (_) {}
            void document.body.offsetHeight;
        } catch (_) {}
    }

    return {
        counts,
        candidates: candidates.length,
        found: matches.map(x => x.keyword),
    };
    """

    result = driver.execute_script(script, prompt, keywords) or {}
    raw_counts = result.get("counts") or {}
    counts = {keyword: int(raw_counts.get(keyword, 0) or 0) for keyword in keywords}

    return counts

def highlight_keywords_exact(
    driver: webdriver.Chrome,
    prompt: str,
    keywords: list[str],
) -> dict[str, int]:
    """Luôn chạy 2 matcher: text thường trước, link/interactive sau, rồi gộp."""
    if not keywords:
        raise ValueError("Danh sách từ khóa rỗng.")

    text_counts = highlight_keywords_v26_text(driver, prompt, keywords)

    # Matcher interactive chỉ xử lý keyword matcher text chưa bắt được.
    # Tránh vẽ hai overlay ở cùng một keyword (một Range chính xác + một wrapper box),
    # vốn có thể tạo cảm giác khung bị lệch/nhỏ hơn chữ thật.
    missing_keywords = [
        keyword
        for keyword in keywords
        if int(text_counts.get(keyword, 0) or 0) <= 0
    ]
    fallback_counts = (
        highlight_keywords_v27_link_fallback(driver, prompt, missing_keywords)
        if missing_keywords
        else {}
    )
    link_counts = {
        keyword: int(fallback_counts.get(keyword, 0) or 0)
        for keyword in keywords
    }

    merged: dict[str, int] = {}
    for keyword in keywords:
        merged[keyword] = max(
            int(text_counts.get(keyword, 0) or 0),
            int(link_counts.get(keyword, 0) or 0),
        )

    matched = [
        f"{keyword}={merged[keyword]}"
        for keyword in keywords
        if merged[keyword] > 0
    ]
    if matched:
        print("  -> Từ khóa tìm thấy: " + ", ".join(matched))
    else:
        print("  -> Không tìm thấy từ khóa.")
    emit_ui_event(
        "keyword_result",
        matched=matched,
        counts=merged,
        found=bool(matched),
    )

    return merged

def add_status_badge(
    driver: webdriver.Chrome,
    search_index: int,
    keywords: list[str],
    keyword_counts: dict[str, int],
) -> None:
    matched_keywords = [
        keyword for keyword in keywords if keyword_counts.get(keyword, 0) > 0
    ]
    total_occurrences = sum(keyword_counts.values())

    driver.execute_script(
        """
        const oldBadge = document.getElementById('keyword-check-badge');
        if (oldBadge) oldBadge.remove();

        const searchIndex = arguments[0];
        const matchedCount = arguments[1];
        const totalKeywords = arguments[2];
        const totalOccurrences = arguments[3];
        const preview = arguments[4];

        const badge = document.createElement('div');
        badge.id = 'keyword-check-badge';

        if (matchedCount > 0) {
            badge.textContent =
                `Search ${searchIndex}: tìm thấy ${matchedCount}/${totalKeywords} từ khóa` +
                ` (${totalOccurrences} vị trí)` +
                (preview ? ` — ${preview}` : '');
        } else {
            badge.textContent =
                `Search ${searchIndex}: không tìm thấy từ khóa nào (${totalKeywords} từ khóa)`;
        }

        badge.style.position = 'fixed';
        badge.style.top = '14px';
        badge.style.right = '18px';
        badge.style.zIndex = '2147483647';
        badge.style.maxWidth = '55vw';
        badge.style.padding = '10px 14px';
        badge.style.border = matchedCount > 0
            ? '4px solid #ff0000'
            : '4px solid #444444';
        badge.style.borderRadius = '8px';
        badge.style.background = '#ffffff';
        badge.style.color = '#111111';
        badge.style.font = '700 16px Arial, sans-serif';
        badge.style.boxShadow = '0 4px 16px rgba(0,0,0,.3)';

        document.body.appendChild(badge);
        """,
        search_index,
        len(matched_keywords),
        len(keywords),
        total_occurrences,
        ", ".join(matched_keywords[:5]),
    )


def scroll_for_capture(
    driver: webdriver.Chrome,
    prompt: str,
    answer_anchor,
    match_count: int,
) -> None:
    """Căn trang thông minh ngay trước khi chụp bằng chứng.

    Quy tắc:
    - Nếu prompt và keyword được khoanh có thể cùng nằm trong vùng nhìn thấy,
      ưu tiên giữ CẢ HAI trong ảnh và chừa một ít ngữ cảnh xung quanh.
    - Nếu câu trả lời quá dài, khoảng cách prompt -> keyword lớn hơn viewport,
      ưu tiên keyword và đưa keyword về gần giữa màn hình.
    - Nếu không có keyword, giữ nguyên vùng màn hình đang hiển thị, không cuộn.

    Marker keyword là ``span.keyword-red-box`` nằm trực tiếp trong DOM nên việc
    scroll/reflow không làm khung đỏ tách khỏi chữ.
    """
    if match_count > 0:
        try:
            result = driver.execute_script(
                r"""
                const prompt = arguments[0] || '';

                const INVISIBLE_RE = /[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/gu;
                const UNDERLINE_COMBINING_RE = /[\u0331\u0332\u0333\u0347\u035F]/gu;
                const SPACE_RE = /[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]+/gu;
                const canonical = (s) => (s || '')
                    .normalize('NFC')
                    .replace(INVISIBLE_RE, '')
                    .replace(UNDERLINE_COMBINING_RE, '')
                    .replace(SPACE_RE, ' ')
                    .trim();

                const visible = (el) => {
                    if (!el || !el.isConnected) return false;
                    if (el.closest('[hidden], [aria-hidden="true"]')) return false;
                    const st = getComputedStyle(el);
                    if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') {
                        return false;
                    }
                    const r = el.getBoundingClientRect();
                    return r.width > 0 && r.height > 0;
                };

                // 1) Keyword marker: lấy marker đầu tiên đang hiển thị.
                const markers = Array.from(document.querySelectorAll('.keyword-red-box'))
                    .filter(visible);
                const marker = markers[0] || null;
                if (!marker) {
                    return {mode:'marker_missing', promptFound:false};
                }

                // 2) Tìm prompt bubble nhỏ nhất có text đúng prompt hiện tại.
                const target = canonical(prompt);
                const pageRoot = document.querySelector('main') || document.body;
                let promptEl = null;

                if (target) {
                    const exact = [];
                    const preferred = pageRoot.querySelectorAll(
                        '[data-message-author-role="user"], [data-message-author-role="user"] *,' +
                        'article[data-testid^="conversation-turn-"] *'
                    );
                    for (const el of preferred) {
                        if (!visible(el)) continue;
                        if (['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT','BUTTON'].includes(el.tagName)) continue;
                        if (canonical(el.innerText || '') === target) exact.push(el);
                    }

                    // Fallback rộng hơn nếu ChatGPT đổi selector.
                    if (!exact.length) {
                        for (const el of pageRoot.querySelectorAll('*')) {
                            if (!visible(el)) continue;
                            if (['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT','BUTTON'].includes(el.tagName)) continue;
                            if (canonical(el.innerText || '') === target) exact.push(el);
                        }
                    }

                    if (exact.length) {
                        exact.sort((a, b) => {
                            const ar = a.getBoundingClientRect();
                            const br = b.getBoundingClientRect();
                            const areaDiff = (ar.width * ar.height) - (br.width * br.height);
                            if (areaDiff !== 0) return areaDiff;
                            let da = 0, db = 0;
                            for (let x = a; x; x = x.parentElement) da++;
                            for (let x = b; x; x = x.parentElement) db++;
                            return db - da;
                        });
                        promptEl = exact[0];
                    }

                    if (!promptEl) {
                        const walker = document.createTreeWalker(pageRoot, NodeFilter.SHOW_TEXT);
                        let n;
                        while ((n = walker.nextNode())) {
                            const parent = n.parentElement;
                            if (!parent || !visible(parent)) continue;
                            if (canonical(n.nodeValue || '') === target) {
                                promptEl = parent;
                                break;
                            }
                        }
                    }
                }

                if (!promptEl) {
                    try {
                        marker.scrollIntoView({behavior:'instant', block:'center', inline:'nearest'});
                    } catch (_) {}
                    return {mode:'keyword_only_prompt_missing', promptFound:false};
                }

                // 3) Tìm vùng scroll gần nhất chứa CẢ prompt và keyword.
                const isScrollableY = (el) => {
                    if (!el || el === document.body || el === document.documentElement) return false;
                    const st = getComputedStyle(el);
                    const oy = st.overflowY || '';
                    return /(auto|scroll|overlay)/.test(oy) && el.scrollHeight > el.clientHeight + 4;
                };

                let scroller = marker.parentElement;
                while (scroller && scroller !== document.body && scroller !== document.documentElement) {
                    if (scroller.contains(promptEl) && isScrollableY(scroller)) break;
                    scroller = scroller.parentElement;
                }

                let useDocument = false;
                if (!scroller || scroller === document.body || scroller === document.documentElement) {
                    scroller = document.scrollingElement || document.documentElement;
                    useDocument = true;
                }

                const viewportHeight = useDocument ? window.innerHeight : scroller.clientHeight;
                const scrollerRect = useDocument
                    ? {top:0, bottom:window.innerHeight}
                    : scroller.getBoundingClientRect();
                const currentScrollTop = useDocument
                    ? (window.scrollY || scroller.scrollTop || 0)
                    : scroller.scrollTop;

                const promptRect = promptEl.getBoundingClientRect();
                const markerRect = marker.getBoundingClientRect();

                // Tọa độ nội dung tương đối với scroll container.
                const promptTop = promptRect.top - scrollerRect.top + currentScrollTop;
                const promptBottom = promptRect.bottom - scrollerRect.top + currentScrollTop;
                const markerTop = markerRect.top - scrollerRect.top + currentScrollTop;
                const markerBottom = markerRect.bottom - scrollerRect.top + currentScrollTop;

                const unionTop = Math.min(promptTop, markerTop);
                const unionBottom = Math.max(promptBottom, markerBottom);
                const unionHeight = Math.max(1, unionBottom - unionTop);

                // Chừa khoảng trống để prompt/keyword không dính sát mép ảnh.
                // Bottom margin lớn hơn vì ChatGPT thường có composer fixed ở dưới.
                const topMargin = Math.min(80, Math.max(36, viewportHeight * 0.08));
                const bottomMargin = Math.min(150, Math.max(90, viewportHeight * 0.14));
                const usableHeight = Math.max(120, viewportHeight - topMargin - bottomMargin);

                const setScrollTop = (value) => {
                    const maxScroll = Math.max(0, scroller.scrollHeight - viewportHeight);
                    const targetScroll = Math.max(0, Math.min(maxScroll, value));
                    if (useDocument) {
                        window.scrollTo({top:targetScroll, behavior:'instant'});
                    } else {
                        scroller.scrollTop = targetScroll;
                    }
                    return targetScroll;
                };

                // 4) Nếu prompt + keyword vừa màn hình: căn cả cụm vào giữa.
                if (unionHeight <= usableHeight) {
                    const extra = Math.max(0, usableHeight - unionHeight);
                    const desiredVisibleTop = topMargin + extra * 0.42;
                    const desiredScrollTop = unionTop - desiredVisibleTop;
                    const applied = setScrollTop(desiredScrollTop);
                    void document.body.offsetHeight;
                    return {
                        mode:'prompt_and_keyword',
                        promptFound:true,
                        spanPx:Math.round(unionHeight),
                        viewportPx:Math.round(viewportHeight),
                        scrollTop:Math.round(applied),
                    };
                }

                // 5) Câu trả lời quá dài: không cố kéo prompt vào vì sẽ làm mất keyword.
                //    Ưu tiên keyword và để nó hơi cao hơn chính giữa để thấy thêm nội dung sau.
                const markerCenter = (markerTop + markerBottom) / 2;
                const preferredCenter = topMargin + usableHeight * 0.46;
                const desiredScrollTop = markerCenter - preferredCenter;
                const applied = setScrollTop(desiredScrollTop);
                void document.body.offsetHeight;
                return {
                    mode:'keyword_priority_long_answer',
                    promptFound:true,
                    spanPx:Math.round(unionHeight),
                    viewportPx:Math.round(viewportHeight),
                    scrollTop:Math.round(applied),
                };
                """,
                prompt,
            ) or {}

            mode = str(result.get("mode") or "")
            if mode == "prompt_and_keyword":
                print(
                    "  -> Căn ảnh: giữ cả prompt và keyword "
                    f"(khoảng {result.get('spanPx', '?')}px / viewport {result.get('viewportPx', '?')}px)."
                )
            elif mode == "keyword_priority_long_answer":
                print(
                    "  -> Căn ảnh: câu trả lời dài, ưu tiên keyword; "
                    "prompt có thể nằm ngoài ảnh."
                )
            elif mode == "keyword_only_prompt_missing":
                print("  -> Căn ảnh: không xác định được prompt DOM, ưu tiên keyword.")
            elif mode == "marker_missing":
                print("  -> Cảnh báo: match_count > 0 nhưng không thấy .keyword-red-box để căn ảnh.")
        except WebDriverException as error:
            print(f"  -> Cảnh báo căn ảnh thông minh: {error}")

    else:
        # Không có keyword: tuyệt đối không căn lại bằng scrollIntoView().
        print("  -> Căn ảnh: không thấy keyword, giữ nguyên màn hình để chụp.")

    # Cho layout/citation/composer ổn định trước khi chụp.
    time.sleep(0.45)



# ================================================================
# NO KEYWORD: REMEMBER THE VISIBLE PAGE, RESTORE IF SOURCES SCROLLED
# ================================================================
def _save_no_keyword_capture_viewport(driver: webdriver.Chrome) -> None:
    """Save viewport after answer, without changing its scroll or zoom."""
    try:
        driver.execute_script(
            r"""
            const scrollers = [];
            for (const el of document.querySelectorAll('*')) {
                if (scrollers.length >= 60) break;
                const style = getComputedStyle(el);
                if (!/(auto|scroll|overlay)/.test(style.overflowY || '')) continue;
                if (el.scrollHeight <= el.clientHeight + 3) continue;
                scrollers.push({el, top: el.scrollTop, left: el.scrollLeft});
            }
            window.__toolSeoNoKeywordCaptureView = {
                x: window.scrollX, y: window.scrollY, scrollers
            };
            """
        )
    except WebDriverException as error:
        print(f"  -> Cảnh báo lưu viewport trước khi check keyword: {error}")


def _restore_no_keyword_capture_viewport(driver: webdriver.Chrome) -> None:
    """Undo incidental citation/source scroll, keeping the after-answer view."""
    try:
        driver.execute_script(
            r"""
            const saved = window.__toolSeoNoKeywordCaptureView;
            if (!saved) return;
            for (const item of saved.scrollers) {
                if (item.el && item.el.isConnected) {
                    if (Math.abs(item.el.scrollTop - item.top) > 1) item.el.scrollTop = item.top;
                    if (Math.abs(item.el.scrollLeft - item.left) > 1) item.el.scrollLeft = item.left;
                }
            }
            if (Math.abs(window.scrollY - saved.y) > 1 ||
                Math.abs(window.scrollX - saved.x) > 1) {
                window.scrollTo({left: saved.x, top: saved.y, behavior: 'instant'});
            }
            """
        )
    except WebDriverException as error:
        print(f"  -> Cảnh báo khôi phục viewport ảnh không có keyword: {error}")


def _clear_no_keyword_capture_viewport(driver: webdriver.Chrome) -> None:
    """Drop stored references after screenshot; next run starts fresh."""
    try:
        driver.execute_script("delete window.__toolSeoNoKeywordCaptureView;")
    except WebDriverException:
        pass


# ================================================================
# SMART SCREENSHOT: TEMPORARY ZOOM DOWN TO 75%, KEYWORD FALLBACK
# ================================================================
# Chrome automation sets browser zoom to 125% before submitting prompts.
# CSS zoom temporarily changes only the ChatGPT page, never the Chrome bar.
# Therefore 75 / 125 = .60 CSS zoom is equivalent to 75% page display.
CAPTURE_ZOOM_STEPS_PERCENT = (125, 110, 100, 90, 80, 75)
CAPTURE_MIN_ZOOM_PERCENT = 75
CAPTURE_ZOOM_MIN_SETTLE_SECONDS = 0.70  # Give weaker CPUs/GPUs time to reflow.
CAPTURE_ZOOM_MAX_SETTLE_SECONDS = 3.50  # Bounded; no indefinite waiting.
CAPTURE_ZOOM_POLL_INTERVAL_SECONDS = 0.25


def _wait_for_capture_layout_stable(
    driver: webdriver.Chrome,
    *,
    min_wait: float = CAPTURE_ZOOM_MIN_SETTLE_SECONDS,
    max_wait: float = CAPTURE_ZOOM_MAX_SETTLE_SECONDS,
    poll_interval: float = CAPTURE_ZOOM_POLL_INTERVAL_SECONDS,
    stable_samples: int = 3,
) -> bool:
    """Wait for page geometry to settle after CSS zoom / scrolling.

    A fixed 150ms sleep was unreliable on slower Windows machines. We now
    wait at least 700ms and then compare successive Chrome layout snapshots.
    Three stable samples (within 2px) indicate reflow has stopped. The wait
    is bounded at 3.5s per zoom step, so the tool can still proceed if an
    animation, delayed font, or third-party widget never becomes fully still.

    No requestAnimationFrame or asynchronous script: both can pause on a
    background/off-screen Chrome. Measurements are lightweight and synchronous.
    """
    min_wait = max(0.0, float(min_wait))
    max_wait = max(min_wait, float(max_wait))
    poll_interval = max(0.10, float(poll_interval))
    stable_samples = max(2, int(stable_samples))
    start = time.monotonic()
    time.sleep(min_wait)
    previous = None
    stable_count = 0
    while True:
        try:
            snapshot = driver.execute_script(
                r"""
                const page = document.documentElement;
                const body = document.body;
                const main = document.querySelector('main');
                const keyword = document.querySelector('.keyword-red-box');
                const user = document.querySelector('[data-message-author-role="user"]');
                const markerRect = keyword ? keyword.getBoundingClientRect() : null;
                const userRect = user ? user.getBoundingClientRect() : null;
                const round = (value) => Math.round(Number(value) || 0);
                return [
                    round(page.scrollHeight), round(body?.scrollHeight),
                    round(main?.scrollHeight), round(main?.clientHeight),
                    round(window.innerHeight), round(window.innerWidth),
                    round(window.scrollY),
                    round(markerRect?.top), round(markerRect?.bottom),
                    round(userRect?.top), round(userRect?.bottom),
                    document.fonts?.status === 'loaded' ? 1 : 0,
                ];
                """
            )
        except WebDriverException as error:
            print(f'  -> Cảnh báo: không đọc được bố cục sau zoom: {error}')
            return False
        if (
            isinstance(snapshot, (list, tuple))
            and isinstance(previous, (list, tuple))
            and len(snapshot) == len(previous)
            and all(abs(float(a) - float(b)) <= 2 for a, b in zip(snapshot, previous))
            and snapshot[-1] == 1
        ):
            stable_count += 1
        else:
            stable_count = 1
        if stable_count >= stable_samples:
            return True
        previous = snapshot
        elapsed = time.monotonic() - start
        if elapsed >= max_wait:
            print(f'  -> Bố cục chưa ổn định sau {elapsed:.1f}s; tiếp tục với vị trí mới nhất.')
            return False
        time.sleep(min(poll_interval, max_wait - elapsed))


def _apply_temporary_capture_zoom(
    driver: webdriver.Chrome,
    page_zoom_percent: int,
) -> None:
    """Temporarily scale ChatGPT content, preserving exact old CSS/scroll state.

    The actual browser zoom (normally 125%) stays untouched.  Keeping zoom
    changes within the page also works when Chrome runs off-screen.
    """
    if page_zoom_percent < CAPTURE_MIN_ZOOM_PERCENT:
        raise ValueError('Capture zoom must not be below 75%.')
    factor = float(page_zoom_percent) / float(ZOOM_PERCENT)
    driver.execute_script(
        r"""
        const root = document.documentElement;
        if (!window.__toolSeoCaptureZoomState) {
            const list = [];
            for (const el of document.querySelectorAll('*')) {
                if (list.length >= 40) break;
                if (el.scrollHeight <= el.clientHeight + 3) continue;
                const overflow = getComputedStyle(el).overflowY || '';
                if (!/(auto|scroll|overlay)/.test(overflow)) continue;
                list.push({el, left: el.scrollLeft, top: el.scrollTop});
            }
            window.__toolSeoCaptureZoomState = {
                zoomValue: root.style.getPropertyValue('zoom'),
                zoomPriority: root.style.getPropertyPriority('zoom'),
                originValue: root.style.getPropertyValue('transform-origin'),
                originPriority: root.style.getPropertyPriority('transform-origin'),
                x: window.scrollX,
                y: window.scrollY,
                scrollers: list,
            };
        }
        root.style.setProperty('zoom', String(arguments[0]), 'important');
        root.style.setProperty('transform-origin', 'top center', 'important');
        void document.body.offsetHeight;
        """,
        factor,
    )


def _restore_temporary_capture_zoom(driver: webdriver.Chrome) -> None:
    """Restore the page and scroll even after screenshot errors (best effort)."""
    try:
        driver.execute_script(
            r"""
            const old = window.__toolSeoCaptureZoomState;
            if (!old) return;
            const root = document.documentElement;
            const restore = (name, value, priority) => {
                if (value) root.style.setProperty(name, value, priority || '');
                else root.style.removeProperty(name);
            };
            restore('zoom', old.zoomValue, old.zoomPriority);
            restore('transform-origin', old.originValue, old.originPriority);
            void document.body.offsetHeight;
            for (const item of old.scrollers) {
                if (item.el && item.el.isConnected) {
                    item.el.scrollLeft = item.left;
                    item.el.scrollTop = item.top;
                }
            }
            window.scrollTo({left: old.x, top: old.y, behavior: 'instant'});
            delete window.__toolSeoCaptureZoomState;
            """
        )
    except WebDriverException as error:
        print(f'  -> Cảnh báo: không khôi phục được zoom/scroll sau chụp: {error}')


def _align_prompt_and_keyword_for_capture(
    driver: webdriver.Chrome,
    prompt: str,
    *,
    keyword_only: bool = False,
) -> dict:
    """Align & VERIFY prompt and first red keyword fit inside visible page.

    This checks bounding rectangles *after* zoom and scroll, rather than
    estimating the required zoom from the original content height.  A result
    'both_visible' means both are inside the safe viewport; long answers may
    return 'too_far', prompting a smaller zoom (until 75% only).
    """
    result = driver.execute_script(
        r"""
        const prompt = arguments[0] || '';
        const keywordOnly = !!arguments[1];
        const INVISIBLE_RE = /[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF]/gu;
        const UNDERLINE_RE = /[\u0331\u0332\u0333\u0347\u035F]/gu;
        const SPACE_RE = /[\s\u00A0\u1680\u2000-\u200A\u202F\u205F\u3000]+/gu;
        const canon = (s) => (s || '').normalize('NFC')
            .replace(INVISIBLE_RE, '').replace(UNDERLINE_RE, '')
            .replace(SPACE_RE, ' ').trim();
        const visible = (el) => {
            if (!el || !el.isConnected) return false;
            if (el.closest('[hidden], [aria-hidden="true"]')) return false;
            const st = getComputedStyle(el);
            if (st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') return false;
            const r = el.getBoundingClientRect();
            return r.width > 0 && r.height > 0;
        };
        const markers = [...document.querySelectorAll('.keyword-red-box')].filter(visible);
        const marker = markers[0] || null;
        if (!marker) return {mode:'marker_missing', promptFound:false, keywordVisible:false};

        const pageRoot = document.querySelector('main') || document.body;
        let promptEl = null;
        if (!keywordOnly && canon(prompt)) {
            let matches = [];
            for (const el of pageRoot.querySelectorAll(
                '[data-message-author-role="user"], [data-message-author-role="user"] *,' +
                'article[data-testid^="conversation-turn-"] *'
            )) {
                if (!visible(el) || ['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT','BUTTON'].includes(el.tagName)) continue;
                if (canon(el.innerText || '') === canon(prompt)) matches.push(el);
            }
            if (!matches.length) {
                for (const el of pageRoot.querySelectorAll('*')) {
                    if (!visible(el) || ['SCRIPT','STYLE','NOSCRIPT','TEXTAREA','INPUT','BUTTON'].includes(el.tagName)) continue;
                    if (canon(el.innerText || '') === canon(prompt)) matches.push(el);
                }
            }
            if (matches.length) {
                matches.sort((a,b) => {
                    const ar=a.getBoundingClientRect(), br=b.getBoundingClientRect();
                    return (ar.width * ar.height) - (br.width * br.height);
                });
                promptEl = matches[0];
            } else {
                const walker = document.createTreeWalker(pageRoot, NodeFilter.SHOW_TEXT);
                let n;
                while ((n = walker.nextNode())) {
                    if (n.parentElement && visible(n.parentElement) && canon(n.nodeValue || '') === canon(prompt)) {
                        promptEl = n.parentElement;
                        break;
                    }
                }
            }
        }

        const isScrollable = (el) => {
            if (!el || el === document.body || el === document.documentElement) return false;
            const st = getComputedStyle(el);
            return /(auto|scroll|overlay)/.test(st.overflowY || '') &&
                el.scrollHeight > el.clientHeight + 4;
        };
        let scroller = marker.parentElement;
        while (scroller && scroller !== document.body && scroller !== document.documentElement) {
            if ((!promptEl || scroller.contains(promptEl)) && isScrollable(scroller)) break;
            scroller = scroller.parentElement;
        }
        const useDocument = !scroller || scroller === document.body || scroller === document.documentElement;
        if (useDocument) scroller = document.scrollingElement || document.documentElement;
        const viewport = () => {
            const r = useDocument ? {top:0,bottom:window.innerHeight} : scroller.getBoundingClientRect();
            const top = Math.max(0, r.top), bottom = Math.min(window.innerHeight, r.bottom);
            const height = Math.max(1, bottom - top);
            return {
                top: top + Math.min(80, Math.max(36, height * .08)),
                bottom: bottom - Math.min(150, Math.max(90, height * .14)),
            };
        };
        const rect = el => el.getBoundingClientRect();
        const inView = (el, v) => {
            if (!el) return false;
            const r = rect(el);
            // Near the absolute start of a conversation, scrolling farther up
            // is impossible. A visible prompt is valid even if it sits inside
            // the preferred top margin (but never above the viewport itself).
            const atStart = (useDocument ? window.scrollY : scroller.scrollTop) <= 2;
            const topLimit = atStart ? Math.max(8, v.top - 75) : v.top;
            return r.top >= topLimit - 3 && r.bottom <= v.bottom + 3 &&
                r.left >= -3 && r.right <= window.innerWidth + 3;
        };
        const moveBy = (dy) => {
            if (useDocument) window.scrollBy({top:dy, behavior:'instant'});
            else scroller.scrollTop += dy;
        };

        // When a prompt is not identifiable or the 75% bound is reached,
        // target the keyword directly, without inserting/compositing content.
        if (keywordOnly || !promptEl) {
            marker.scrollIntoView({block:'center', inline:'nearest', behavior:'instant'});
            for (let i=0; i<4; i++) {
                const v = viewport(), mr = rect(marker);
                if (inView(marker, v)) break;
                const center = (v.top + v.bottom) / 2;
                moveBy((mr.top + mr.bottom) / 2 - center);
            }
            return {
                mode: keywordOnly ? 'keyword_priority' : 'prompt_missing_keyword_priority',
                promptFound: !!promptEl,
                keywordVisible: inView(marker, viewport()),
            };
        }

        const v = viewport();
        const usableHeight = Math.max(1, v.bottom - v.top);
        const union = () => {
            const pr = rect(promptEl), mr = rect(marker);
            return {top:Math.min(pr.top,mr.top), bottom:Math.max(pr.bottom,mr.bottom)};
        };
        const start = union();
        const span = start.bottom - start.top;
        if (span > usableHeight + 2) {
            return {mode:'too_far', promptFound:true, keywordVisible:inView(marker,v),
                spanPx:Math.round(span), availablePx:Math.round(usableHeight)};
        }

        // Align both and verify the final positions with actual rectangles.
        // Iteration also compensates for scroll scaling when CSS zoom != 1.
        for (let i=0; i<6; i++) {
            const clip = viewport(), u = union();
            if (inView(promptEl,clip) && inView(marker,clip)) break;
            const h = clip.bottom - clip.top;
            const desired = clip.top + Math.max(0, h - (u.bottom-u.top)) * .42;
            const delta = u.top - desired;
            if (Math.abs(delta) < 1) break;
            moveBy(delta);
        }
        const finalV = viewport();
        const both = inView(promptEl, finalV) && inView(marker, finalV);
        return {mode:both?'both_visible':'both_not_visible', promptFound:true,
            keywordVisible:inView(marker,finalV),
            spanPx:Math.round(span), availablePx:Math.round(usableHeight)};
        """,
        prompt,
        keyword_only,
    )
    return result if isinstance(result, dict) else {'mode': 'unknown'}


def prepare_smart_capture_75(
    driver: webdriver.Chrome,
    prompt: str,
    answer_anchor,
    match_count: int,
) -> dict:
    """Try 125% down to 75%; when both do not fit, photograph the keyword.

    Each CSS zoom waits for Chrome to render *and* stabilize its geometry.
    Always restore the temporary style and scroll in process_job's finally.
    """
    if match_count <= 0:
        # Không thấy keyword: không tự cuộn, không thay đổi zoom.
        return {'mode': 'no_keyword_keep_view', 'zoomPercent': ZOOM_PERCENT}

    for zoom_percent in CAPTURE_ZOOM_STEPS_PERCENT:
        if zoom_percent != ZOOM_PERCENT:
            _apply_temporary_capture_zoom(driver, zoom_percent)
            print(f'  -> Smart capture: đang ổn định bố cục tại {zoom_percent}%...')
            _wait_for_capture_layout_stable(driver)

        try:
            result = _align_prompt_and_keyword_for_capture(driver, prompt)
        except WebDriverException as error:
            print(f'  -> Cảnh báo căn ảnh tại {zoom_percent}%: {error}')
            continue
        mode = result.get('mode')
        if mode == 'both_visible':
            # Alignment itself may move an inner scroller; verify again once it
            # settles before accepting the snapshot on slower computers.
            _wait_for_capture_layout_stable(driver, min_wait=0.35, max_wait=1.50)
            try:
                verified = _align_prompt_and_keyword_for_capture(driver, prompt)
            except WebDriverException:
                verified = {'mode': 'layout_changed'}
            if verified.get('mode') == 'both_visible':
                print(f'  -> Smart capture: prompt + keyword cùng ảnh ({zoom_percent}%).')
                return {'mode': 'both_visible', 'zoomPercent': zoom_percent}
            mode = str(verified.get('mode') or 'layout_changed')
        if mode in ('prompt_missing_keyword_priority', 'marker_missing'):
            print(f'  -> Smart capture: {mode}, giữ nguyên zoom và ưu tiên keyword.')
            return {'mode': mode, 'zoomPercent': zoom_percent}
        print(f'  -> Smart capture: {zoom_percent}% chưa đủ cho prompt + keyword ({mode}).')

    # Never zoom below 75%; do not stitch different screenshots together.
    try:
        result = _align_prompt_and_keyword_for_capture(driver, prompt, keyword_only=True)
        _wait_for_capture_layout_stable(driver, min_wait=0.40, max_wait=1.75)
        # Recenter once more in case delayed reflow displaced the red marker.
        result = _align_prompt_and_keyword_for_capture(driver, prompt, keyword_only=True)
        if not result.get('keywordVisible'):
            print('  -> Cảnh báo: chưa xác nhận keyword nằm trọn vùng ảnh.')
    except WebDriverException as error:
        print(f'  -> Cảnh báo căn ưu tiên keyword ở 75%: {error}')
        scroll_for_capture(driver, prompt, answer_anchor, match_count)
    print('  -> Smart capture: 75% vẫn không đủ; CHỤP ƯU TIÊN KEYWORD.')
    return {'mode': 'keyword_priority_at_75', 'zoomPercent': CAPTURE_MIN_ZOOM_PERCENT}


def safe_name(value: str, max_length: int = 45) -> str:
    value = re.sub(r'[<>:"/\\|?*\r\n\t]+', "_", value.strip())
    value = re.sub(r"\s+", "_", value).strip("._")
    return value[:max_length] or "search"




def build_prompt_folder_name(prompt_index: int, prompt: str) -> str:
    return f"prompt_{prompt_index:03d}_{safe_name(prompt, max_length=70)}"


def _get_window_dpi(hwnd: int | None) -> int:
    """Lấy DPI thật của cửa sổ Windows; fallback 96 nếu API không hỗ trợ."""
    if os.name != "nt" or not hwnd:
        return 96

    try:
        import ctypes

        user32 = ctypes.windll.user32
        get_dpi_for_window = getattr(user32, "GetDpiForWindow", None)
        if get_dpi_for_window is not None:
            get_dpi_for_window.argtypes = [ctypes.c_void_p]
            get_dpi_for_window.restype = ctypes.c_uint
            dpi = int(get_dpi_for_window(hwnd) or 0)
            if 72 <= dpi <= 480:
                return dpi
    except Exception:
        pass

    try:
        import ctypes

        user32 = ctypes.windll.user32
        get_dpi_for_system = getattr(user32, "GetDpiForSystem", None)
        if get_dpi_for_system is not None:
            get_dpi_for_system.restype = ctypes.c_uint
            dpi = int(get_dpi_for_system() or 0)
            if 72 <= dpi <= 480:
                return dpi
    except Exception:
        pass

    return 96


def _row_transition_score(gray: Image.Image, y: int) -> float:
    """Đo mức thay đổi toàn hàng giữa y-1 và y để tìm mép dưới dải tab."""
    width, height = gray.size
    if y <= 0 or y >= height:
        return 0.0

    # Bỏ mép trái/phải vì icon/window control có thể tạo edge mạnh giả.
    x1 = max(0, round(width * 0.08))
    x2 = min(width, round(width * 0.92))
    if x2 <= x1:
        return 0.0

    # Khoảng 400-600 mẫu/hàng là đủ, tránh scan toàn bộ pixel ở màn hình 4K.
    step = max(1, (x2 - x1) // 500)
    pixels = gray.load()

    total = 0
    count = 0
    for x in range(x1, x2, step):
        total += abs(int(pixels[x, y]) - int(pixels[x, y - 1]))
        count += 1

    return (total / count) if count else 0.0


def auto_detect_chrome_tab_strip_height(
    image: Image.Image,
    hwnd: int | None = None,
) -> tuple[int, dict[str, float | int | str]]:
    """Tự nhận diện chiều cao dải tab Chrome.

    Cơ chế V24:
    1. Lấy DPI thật của chính cửa sổ Chrome.
    2. Tính mốc dự kiến từ ~34px ở 96 DPI.
    3. Trong vùng quanh mốc đó, tìm horizontal transition mạnh nhất giữa
       dải tab và address bar trên chính ảnh PrintWindow.
    4. Nếu ảnh không có edge đủ rõ thì fallback về mốc DPI.

    Nhờ vậy cùng code chạy được ở 100%, 125%, 150%, 175%, 200% scaling
    mà không cần nhập --crop-tabs-height thủ công.
    """
    output = image.convert("RGB")
    width, height = output.size

    dpi = _get_window_dpi(hwnd)
    scale = max(0.75, min(dpi / 96.0, 5.0))

    # Chrome trên Windows thường khoảng 34px cho dải tab ở 100% scaling.
    expected = int(round(34 * scale))

    # Tìm quanh mốc DPI; vùng đủ rộng để chịu khác biệt Chrome version/theme.
    margin_before = int(round(13 * scale))
    margin_after = int(round(18 * scale))
    min_y = max(int(round(18 * scale)), expected - margin_before)
    max_y = min(height - int(round(28 * scale)), expected + margin_after)

    # Không để vùng tìm kiếm vô lý trên ảnh/window bất thường.
    min_y = max(8, min(min_y, max(8, height - 2)))
    max_y = max(min_y, min(max_y, height - 1))

    gray = output.convert("L")
    scores: list[tuple[int, float]] = []
    for y in range(min_y, max_y + 1):
        scores.append((y, _row_transition_score(gray, y)))

    if not scores:
        detected = expected
        best_score = 0.0
        method = "dpi-fallback"
    else:
        best_score = max(score for _, score in scores)

        # Các edge gần bằng edge mạnh nhất: ưu tiên edge gần mốc DPI nhất.
        # Điều này tránh chọn nhầm viền tab/icon bên trong dải tab.
        threshold = max(2.2, best_score * 0.72)
        candidates = [(y, score) for y, score in scores if score >= threshold]

        if best_score >= 2.2 and candidates:
            detected, selected_score = min(
                candidates,
                key=lambda item: (abs(item[0] - expected), -item[1]),
            )
            best_score = selected_score
            method = "dpi+edge"
        else:
            detected = expected
            method = "dpi-fallback"

    # Clamp an toàn theo DPI và kích thước ảnh.
    lower = max(18, int(round(22 * scale)))
    upper = min(max(lower, int(round(72 * scale))), max(lower, height - 30))
    detected = max(lower, min(int(detected), upper))

    info: dict[str, float | int | str] = {
        "dpi": dpi,
        "scale": round(scale, 3),
        "expected": expected,
        "detected": detected,
        "edge_score": round(float(best_score), 3),
        "method": method,
        "search_min": min_y,
        "search_max": max_y,
    }
    return detected, info



def get_auto_extra_top_crop(dpi: int) -> int:
    """Cắt thêm một chút dưới dải tab để không lộ nhiều tab đang mở.

    Bản V26 tăng nhẹ khoảng bù so với V25, vì trên một số máy vẫn còn
    lộ mép tab ở phía trên. Mục tiêu là cắt sâu hơn một chút nhưng vẫn
    giữ thanh URL nhìn tự nhiên.
    """
    scale = max(0.75, min(dpi / 96.0, 5.0))
    return max(9, min(int(round(14 * scale)), 28))



def crop_chrome_tab_strip(
    image: Image.Image,
    crop_tabs_height: int = 0,
) -> tuple[Image.Image, int]:
    """Cắt dải TAB Chrome và giữ address bar.

    - > 0: dùng đúng số pixel override.
    - == 0: auto detect bằng DPI + horizontal edge trên ảnh.

    Hàm generic này không có HWND nên DPI fallback 96. Trong luồng V24 chính,
    capture_real_chrome_body_from_urlbar() truyền HWND thật và có DPI chính xác.
    """
    output = image.convert("RGB")
    width, height = output.size

    if crop_tabs_height > 0:
        crop_top = int(crop_tabs_height)
    else:
        crop_top, _ = auto_detect_chrome_tab_strip_height(output, hwnd=None)

    crop_top = max(0, min(crop_top, max(0, height - 30)))
    if crop_top <= 0:
        return output, 0

    return output.crop((0, crop_top, width, height)), crop_top


def draw_windows_clock_box(
    image: Image.Image,
    clock_box_width: int = 0,
    clock_box_height: int = 0,
    margin_right: int = 3,
    margin_bottom: int = 3,
    line_width: int = 5,
) -> Image.Image:
    """
    Vẽ một khung đỏ quanh vùng ngày/giờ Windows ở góc phải dưới.

    Mặc định chiều rộng/chiều cao được tự tính theo độ phân giải để phù hợp
    với phần lớn cấu hình Windows 10/11 có taskbar nằm ở dưới.

    Nếu khung bị lệch do Windows scaling hoặc taskbar tùy chỉnh, có thể truyền:
        --clock-box-width
        --clock-box-height
        --clock-margin-right
        --clock-margin-bottom
    """
    output = image.convert("RGB")
    screen_width, screen_height = output.size

    # Auto-size dựa trên độ phân giải màn hình.
    # 1920x1080 -> khoảng 134 x 59 px.
    width = clock_box_width if clock_box_width > 0 else max(
        120,
        round(screen_width * 0.070),
    )
    height = clock_box_height if clock_box_height > 0 else max(
        52,
        round(screen_height * 0.055),
    )

    margin_right = max(0, margin_right)
    margin_bottom = max(0, margin_bottom)
    line_width = max(1, line_width)

    x2 = screen_width - margin_right - 1
    y2 = screen_height - margin_bottom - 1
    x1 = max(0, x2 - width)
    y1 = max(0, y2 - height)

    draw = ImageDraw.Draw(output)
    draw.rectangle(
        [x1, y1, x2, y2],
        outline=(255, 0, 0),
        width=line_width,
    )

    return output


def _get_windows_taskbar_hwnd() -> int | None:
    """Return the primary Windows taskbar HWND (Shell_TrayWnd)."""
    if os.name != "nt":
        return None
    try:
        hwnd = ctypes.windll.user32.FindWindowW("Shell_TrayWnd", None)
        return int(hwnd) if hwnd else None
    except Exception:
        return None


def _get_hwnd_rect(hwnd: int | None) -> tuple[int, int, int, int] | None:
    """Get a Win32 WindowRect in physical screen pixels."""
    if os.name != "nt" or not hwnd:
        return None

    class RECT(ctypes.Structure):
        _fields_ = [
            ("left", ctypes.c_long),
            ("top", ctypes.c_long),
            ("right", ctypes.c_long),
            ("bottom", ctypes.c_long),
        ]

    try:
        rect = RECT()
        if not ctypes.windll.user32.GetWindowRect(int(hwnd), ctypes.byref(rect)):
            return None
        if rect.right <= rect.left or rect.bottom <= rect.top:
            return None
        return int(rect.left), int(rect.top), int(rect.right), int(rect.bottom)
    except Exception:
        return None


@dataclass(frozen=True)
class WindowsTaskbarInfo:
    hwnd: int
    rect: tuple[int, int, int, int]
    edge: int  # ABE_LEFT=0, TOP=1, RIGHT=2, BOTTOM=3
    dpi: int
    auto_hide: bool
    monitor_rect: tuple[int, int, int, int] | None = None
    work_rect: tuple[int, int, int, int] | None = None


def _get_monitor_rects_for_window(
    hwnd: int,
) -> tuple[tuple[int, int, int, int] | None, tuple[int, int, int, int] | None]:
    """Return monitor/work rectangles containing ``hwnd`` in physical pixels."""
    if os.name != "nt" or not hwnd:
        return None, None
    try:
        from ctypes import wintypes

        class MONITORINFO(ctypes.Structure):
            _fields_ = [
                ("cbSize", wintypes.DWORD),
                ("rcMonitor", wintypes.RECT),
                ("rcWork", wintypes.RECT),
                ("dwFlags", wintypes.DWORD),
            ]

        user32 = ctypes.windll.user32
        user32.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]
        user32.MonitorFromWindow.restype = wintypes.HMONITOR
        user32.GetMonitorInfoW.argtypes = [wintypes.HMONITOR, ctypes.c_void_p]
        user32.GetMonitorInfoW.restype = wintypes.BOOL

        monitor = user32.MonitorFromWindow(int(hwnd), 2)  # MONITOR_DEFAULTTONEAREST
        if not monitor:
            return None, None
        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        if not user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
            return None, None
        mr = info.rcMonitor
        wr = info.rcWork
        return (
            (int(mr.left), int(mr.top), int(mr.right), int(mr.bottom)),
            (int(wr.left), int(wr.top), int(wr.right), int(wr.bottom)),
        )
    except Exception:
        return None, None


def _infer_taskbar_edge(
    rect: tuple[int, int, int, int],
    monitor_rect: tuple[int, int, int, int] | None,
) -> int:
    """Infer taskbar edge if SHAppBarMessage is unavailable."""
    if monitor_rect is None:
        # Most Windows 11 systems use the bottom edge.
        return 3
    left, top, right, bottom = rect
    ml, mt, mr, mb = monitor_rect
    distances = {
        0: abs(left - ml),
        1: abs(top - mt),
        2: abs(right - mr),
        3: abs(bottom - mb),
    }
    return min(distances, key=distances.get)


def _get_windows_taskbar_info() -> WindowsTaskbarInfo | None:
    """Resolve taskbar geometry dynamically for the current Windows machine.

    No resolution, DPI or fixed taskbar-height assumptions are used.  The
    process is Per-Monitor-DPI-aware, so all coordinates are physical pixels.
    """
    if os.name != "nt":
        return None

    hwnd = _get_windows_taskbar_hwnd()
    if not hwnd:
        return None

    hwnd_rect = _get_hwnd_rect(hwnd)
    monitor_rect, work_rect = _get_monitor_rects_for_window(hwnd)
    rect = hwnd_rect
    edge = _infer_taskbar_edge(hwnd_rect, monitor_rect) if hwnd_rect else 3
    auto_hide = False

    try:
        from ctypes import wintypes

        class APPBARDATA(ctypes.Structure):
            _fields_ = [
                ("cbSize", wintypes.DWORD),
                ("hWnd", wintypes.HWND),
                ("uCallbackMessage", wintypes.UINT),
                ("uEdge", wintypes.UINT),
                ("rc", wintypes.RECT),
                ("lParam", wintypes.LPARAM),
            ]

        shell32 = ctypes.windll.shell32
        shell32.SHAppBarMessage.argtypes = [wintypes.DWORD, ctypes.POINTER(APPBARDATA)]
        shell32.SHAppBarMessage.restype = ctypes.c_size_t

        data = APPBARDATA()
        data.cbSize = ctypes.sizeof(APPBARDATA)
        data.hWnd = int(hwnd)

        ABM_GETTASKBARPOS = 0x00000005
        if shell32.SHAppBarMessage(ABM_GETTASKBARPOS, ctypes.byref(data)):
            candidate = (
                int(data.rc.left), int(data.rc.top),
                int(data.rc.right), int(data.rc.bottom),
            )
            if candidate[2] > candidate[0] and candidate[3] > candidate[1]:
                rect = candidate
                edge = int(data.uEdge)

        ABM_GETSTATE = 0x00000004
        state_data = APPBARDATA()
        state_data.cbSize = ctypes.sizeof(APPBARDATA)
        state = int(shell32.SHAppBarMessage(ABM_GETSTATE, ctypes.byref(state_data)))
        auto_hide = bool(state & 0x00000001)  # ABS_AUTOHIDE
    except Exception:
        pass

    # With Auto-hide, ABM_GETTASKBARPOS can describe the *reserved/full* bar
    # even while the real taskbar window is currently collapsed to the edge.
    # Prefer the actual HWND rect so we never capture unrelated application
    # pixels where a hidden taskbar would normally be.
    if auto_hide and hwnd_rect is not None:
        rect = hwnd_rect

    if rect is None:
        return None

    dpi = _get_window_dpi(hwnd)
    return WindowsTaskbarInfo(
        hwnd=int(hwnd),
        rect=rect,
        edge=int(edge),
        dpi=int(dpi),
        auto_hide=bool(auto_hide),
        monitor_rect=monitor_rect,
        work_rect=work_rect,
    )


def _get_windows_taskbar_rect() -> tuple[int, int, int, int] | None:
    info = _get_windows_taskbar_info()
    return info.rect if info else None


def _temporarily_raise_taskbar_for_capture(hwnd: int) -> tuple[bool, int | None]:
    """Put the Windows taskbar above covering windows without activating it.

    Desktop-DC BitBlt sees the *final visible pixels*.  Therefore a maximized or
    always-on-top application can otherwise hide the taskbar in the evidence
    image.  For the few milliseconds around capture we move Shell_TrayWnd to the
    topmost Z-order using SWP_NOACTIVATE, flush DWM, then the caller restores its
    previous topmost state.

    Returns ``(was_topmost, foreground_hwnd)`` so restoration can be conservative.
    """
    if os.name != "nt" or not hwnd:
        return False, None

    user32 = ctypes.windll.user32
    try:
        from ctypes import wintypes

        user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
        user32.GetWindowLongW.restype = ctypes.c_long
        user32.SetWindowPos.argtypes = [
            wintypes.HWND, wintypes.HWND,
            ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
            wintypes.UINT,
        ]
        user32.SetWindowPos.restype = wintypes.BOOL
        user32.GetForegroundWindow.restype = wintypes.HWND

        GWL_EXSTYLE = -20
        WS_EX_TOPMOST = 0x00000008
        exstyle = int(user32.GetWindowLongW(int(hwnd), GWL_EXSTYLE))
        was_topmost = bool(exstyle & WS_EX_TOPMOST)
        foreground = user32.GetForegroundWindow()
        foreground_hwnd = int(foreground) if foreground else None

        HWND_TOPMOST = wintypes.HWND(-1)
        SWP_NOSIZE = 0x0001
        SWP_NOMOVE = 0x0002
        SWP_NOACTIVATE = 0x0010
        SWP_SHOWWINDOW = 0x0040
        flags = SWP_NOSIZE | SWP_NOMOVE | SWP_NOACTIVATE | SWP_SHOWWINDOW
        user32.SetWindowPos(int(hwnd), HWND_TOPMOST, 0, 0, 0, 0, flags)

        # Give the compositor one frame to present notification-area/XAML pixels.
        try:
            ctypes.windll.dwmapi.DwmFlush()
        except Exception:
            pass
        time.sleep(0.06)
        return was_topmost, foreground_hwnd
    except Exception as exc:
        print(f"  -> Cảnh báo: không thể tạm đưa taskbar lên trên để chụp: {exc}")
        return False, None


def _restore_taskbar_after_capture(
    hwnd: int,
    was_topmost: bool,
    foreground_hwnd: int | None,
) -> None:
    """Restore taskbar Z-order without stealing foreground focus."""
    if os.name != "nt" or not hwnd:
        return
    try:
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        user32.SetWindowPos.argtypes = [
            wintypes.HWND, wintypes.HWND,
            ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
            wintypes.UINT,
        ]
        user32.SetWindowPos.restype = wintypes.BOOL

        if not was_topmost:
            HWND_NOTOPMOST = wintypes.HWND(-2)
            SWP_NOSIZE = 0x0001
            SWP_NOMOVE = 0x0002
            SWP_NOACTIVATE = 0x0010
            user32.SetWindowPos(
                int(hwnd), HWND_NOTOPMOST, 0, 0, 0, 0,
                SWP_NOSIZE | SWP_NOMOVE | SWP_NOACTIVATE,
            )

        # SetWindowPos(...NOACTIVATE) should preserve focus.  Only if Windows
        # unexpectedly changed it do we restore the old foreground window.
        if foreground_hwnd:
            try:
                current = user32.GetForegroundWindow()
                if current and int(current) != int(foreground_hwnd):
                    user32.SetForegroundWindow(int(foreground_hwnd))
            except Exception:
                pass
    except Exception:
        pass


def _find_taskbar_clock_rect_relative(
    taskbar_hwnd: int,
    *,
    taskbar_rect: tuple[int, int, int, int] | None = None,
) -> tuple[int, int, int, int] | None:
    """Try to find the actual clock/notification HWND exposed by Windows.

    Windows 11 XAML taskbars do not always expose a dedicated clock child.  In
    that case the caller uses a DPI-aware geometry fallback instead of relying
    on a fixed screen resolution.
    """
    if os.name != "nt" or not taskbar_hwnd:
        return None

    taskbar_rect = taskbar_rect or _get_hwnd_rect(taskbar_hwnd)
    if taskbar_rect is None:
        return None
    tb_left, tb_top, tb_right, tb_bottom = taskbar_rect
    tb_w = tb_right - tb_left
    tb_h = tb_bottom - tb_top

    user32 = ctypes.windll.user32
    candidates: list[tuple[int, int]] = []
    fallback_notify: list[int] = []
    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def callback(hwnd, _lparam):
        try:
            h = int(hwnd)
            cls = _get_window_class(h)
            title = _get_window_text(h)
            cls_l = cls.casefold()
            title_l = title.casefold()
            score = 0
            if cls == "TrayClockWClass":
                score = 100
            elif "clock" in cls_l:
                score = 90
            elif "clock" in title_l or "time" in title_l:
                score = 80
            if score:
                candidates.append((score, h))
            if cls == "TrayNotifyWnd":
                fallback_notify.append(h)
        except Exception:
            pass
        return True

    try:
        user32.EnumChildWindows(int(taskbar_hwnd), WNDENUMPROC(callback), 0)
    except Exception:
        return None

    target_hwnd = None
    if candidates:
        candidates.sort(key=lambda item: item[0], reverse=True)
        target_hwnd = candidates[0][1]
    elif fallback_notify:
        target_hwnd = fallback_notify[0]
    if not target_hwnd:
        return None

    rect = _get_hwnd_rect(target_hwnd)
    if rect is None:
        return None
    left, top, right, bottom = rect
    x1 = max(0, min(tb_w, left - tb_left))
    y1 = max(0, min(tb_h, top - tb_top))
    x2 = max(0, min(tb_w, right - tb_left))
    y2 = max(0, min(tb_h, bottom - tb_top))
    if x2 - x1 < 8 or y2 - y1 < 5:
        return None
    return int(x1), int(y1), int(x2), int(y2)


def _fallback_clock_rect_for_taskbar(info: WindowsTaskbarInfo) -> tuple[int, int, int, int]:
    """DPI-aware fallback clock region for Windows builds using XAML taskbar.

    It is relative to the *captured taskbar*, so it works at 1366x768, 1080p,
    2K/4K and common 100-200% display scales without hard-coded screen pixels.
    """
    left, top, right, bottom = info.rect
    w = max(1, right - left)
    h = max(1, bottom - top)
    scale = max(0.75, min(info.dpi / 96.0, 4.0))

    if info.edge in (1, 3):  # horizontal taskbar
        # Clock + language/system tray block. Keep a sensible logical width,
        # but never let it consume an excessive portion of a small screen.
        region_w = int(round(185 * scale))
        region_w = max(int(round(120 * scale)), region_w)
        region_w = min(region_w, max(80, int(round(w * 0.22))), w)
        return max(0, w - region_w), 0, w, h

    # Vertical taskbar (mainly Windows 10/custom configurations): clock is at
    # the lower end. Use logical height scaled by the taskbar DPI.
    region_h = int(round(120 * scale))
    region_h = min(max(int(round(80 * scale)), region_h), max(60, int(h * 0.28)), h)
    return 0, max(0, h - region_h), w, h


def _image_has_visible_content(image: Image.Image) -> bool:
    """Detect a Win32 capture that is essentially empty/black."""
    if image.width <= 2 or image.height <= 2:
        return False
    thumb = image.convert("RGB").resize((32, 8 if image.height < image.width else 32))
    extrema = thumb.getextrema()
    max_value = max(channel[1] for channel in extrema)
    return max_value > 8


def _image_region_has_detail(
    image: Image.Image,
    rect: tuple[int, int, int, int] | None,
) -> bool:
    """Detect text/icons in a region (used to validate clock/system tray pixels)."""
    if rect is None:
        return False
    x1, y1, x2, y2 = rect
    x1 = max(0, min(image.width, int(x1)))
    x2 = max(0, min(image.width, int(x2)))
    y1 = max(0, min(image.height, int(y1)))
    y2 = max(0, min(image.height, int(y2)))
    if x2 - x1 < 4 or y2 - y1 < 4:
        return False
    crop = image.crop((x1, y1, x2, y2)).convert("L")
    crop.thumbnail((96, 32))
    lo, hi = crop.getextrema()
    return int(hi) - int(lo) >= 10


def _capture_screen_region_win32(
    rect: tuple[int, int, int, int],
    *,
    region_name: str = "vùng màn hình",
) -> Image.Image:
    """Capture final DWM-composited screen pixels for an arbitrary Win32 rect.

    This is deliberately used for the taskbar instead of PrintWindow.  Modern
    Windows 11 renders notification/clock XAML in compositor surfaces that can
    be absent from PrintWindow even though they are visible on screen.
    """
    if os.name != "nt":
        raise RuntimeError("Screen-DC BitBlt chỉ hỗ trợ Windows.")

    left, top, right, bottom = [int(v) for v in rect]
    width = right - left
    height = bottom - top
    if width <= 4 or height <= 2:
        raise RuntimeError(f"Kích thước {region_name} không hợp lệ: {width}x{height}")

    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    HWND = ctypes.c_void_p
    HDC = ctypes.c_void_p
    HGDIOBJ = ctypes.c_void_p
    HBITMAP = ctypes.c_void_p

    user32.GetDC.argtypes = [HWND]
    user32.GetDC.restype = HDC
    user32.ReleaseDC.argtypes = [HWND, HDC]
    user32.ReleaseDC.restype = ctypes.c_int
    gdi32.CreateCompatibleDC.argtypes = [HDC]
    gdi32.CreateCompatibleDC.restype = HDC
    gdi32.CreateCompatibleBitmap.argtypes = [HDC, ctypes.c_int, ctypes.c_int]
    gdi32.CreateCompatibleBitmap.restype = HBITMAP
    gdi32.SelectObject.argtypes = [HDC, HGDIOBJ]
    gdi32.SelectObject.restype = HGDIOBJ
    gdi32.BitBlt.argtypes = [
        HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        HDC, ctypes.c_int, ctypes.c_int, ctypes.c_uint,
    ]
    gdi32.BitBlt.restype = ctypes.c_bool

    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [
            ("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_long),
            ("biHeight", ctypes.c_long), ("biPlanes", ctypes.c_ushort),
            ("biBitCount", ctypes.c_ushort), ("biCompression", ctypes.c_uint32),
            ("biSizeImage", ctypes.c_uint32), ("biXPelsPerMeter", ctypes.c_long),
            ("biYPelsPerMeter", ctypes.c_long), ("biClrUsed", ctypes.c_uint32),
            ("biClrImportant", ctypes.c_uint32),
        ]

    class RGBQUAD(ctypes.Structure):
        _fields_ = [
            ("rgbBlue", ctypes.c_ubyte), ("rgbGreen", ctypes.c_ubyte),
            ("rgbRed", ctypes.c_ubyte), ("rgbReserved", ctypes.c_ubyte),
        ]

    class BITMAPINFO(ctypes.Structure):
        _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", RGBQUAD * 1)]

    gdi32.GetDIBits.argtypes = [
        HDC, HBITMAP, ctypes.c_uint, ctypes.c_uint,
        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint,
    ]
    gdi32.GetDIBits.restype = ctypes.c_int
    gdi32.DeleteObject.argtypes = [HGDIOBJ]
    gdi32.DeleteObject.restype = ctypes.c_bool
    gdi32.DeleteDC.argtypes = [HDC]
    gdi32.DeleteDC.restype = ctypes.c_bool

    screen_dc = user32.GetDC(None)
    if not screen_dc:
        raise RuntimeError(f"Không lấy được Desktop DC để chụp {region_name}.")
    mem_dc = gdi32.CreateCompatibleDC(screen_dc)
    bitmap = gdi32.CreateCompatibleBitmap(screen_dc, width, height)
    old_obj = gdi32.SelectObject(mem_dc, bitmap)
    try:
        SRCCOPY = 0x00CC0020
        CAPTUREBLT = 0x40000000
        if not gdi32.BitBlt(
            mem_dc, 0, 0, width, height,
            screen_dc, left, top, SRCCOPY | CAPTUREBLT,
        ):
            raise RuntimeError(f"Desktop BitBlt không capture được {region_name}.")

        bmi = BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = width
        bmi.bmiHeader.biHeight = -height
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 32
        bmi.bmiHeader.biCompression = 0
        buf = ctypes.create_string_buffer(width * height * 4)
        lines = gdi32.GetDIBits(mem_dc, bitmap, 0, height, buf, ctypes.byref(bmi), 0)
        if lines != height:
            raise RuntimeError(
                f"GetDIBits chỉ đọc được {lines}/{height} dòng của {region_name}."
            )
        return Image.frombuffer(
            "RGB", (width, height), buf, "raw", "BGRX", 0, 1
        ).copy()
    finally:
        try:
            if old_obj:
                gdi32.SelectObject(mem_dc, old_obj)
        except Exception:
            pass
        if bitmap:
            gdi32.DeleteObject(bitmap)
        if mem_dc:
            gdi32.DeleteDC(mem_dc)
        user32.ReleaseDC(None, screen_dc)


_LAST_TASKBAR_DIAGNOSTIC: tuple | None = None


def _log_taskbar_diagnostic(info: WindowsTaskbarInfo) -> None:
    """Log display/taskbar geometry only when it changes, useful across PCs."""
    global _LAST_TASKBAR_DIAGNOSTIC
    signature = (
        info.rect, info.edge, info.dpi, info.auto_hide,
        info.monitor_rect, info.work_rect,
    )
    if signature == _LAST_TASKBAR_DIAGNOSTIC:
        return
    _LAST_TASKBAR_DIAGNOSTIC = signature
    left, top, right, bottom = info.rect
    print(
        "Taskbar Win32: "
        f"rect=({left},{top})-({right},{bottom}) "
        f"size={right-left}x{bottom-top} edge={info.edge} "
        f"DPI={info.dpi} auto_hide={info.auto_hide} "
        f"monitor={info.monitor_rect} work={info.work_rect}"
    )



def _taskbar_is_exposed_on_screen(info: WindowsTaskbarInfo) -> bool:
    """Best-effort check that sampled taskbar pixels really belong to the taskbar.

    Desktop BitBlt captures what is actually visible.  A fullscreen/topmost window
    can still cover Shell_TrayWnd even after a NOACTIVATE SetWindowPos.  Sample a
    few points and require at least one to resolve back to the taskbar root.
    """
    if os.name != "nt" or not info.hwnd:
        return False
    try:
        from ctypes import wintypes

        class POINT(ctypes.Structure):
            _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

        user32 = ctypes.windll.user32
        user32.WindowFromPoint.argtypes = [POINT]
        user32.WindowFromPoint.restype = wintypes.HWND
        user32.GetAncestor.argtypes = [wintypes.HWND, ctypes.c_uint]
        user32.GetAncestor.restype = wintypes.HWND
        GA_ROOT = 2

        left, top, right, bottom = info.rect
        w = max(1, right - left)
        h = max(1, bottom - top)
        if info.edge in (1, 3):
            points = [
                (left + w // 2, top + h // 2),
                (right - max(8, w // 50), top + h // 2),
                (left + max(8, w // 50), top + h // 2),
            ]
        else:
            points = [
                (left + w // 2, top + h // 2),
                (left + w // 2, bottom - max(8, h // 50)),
            ]

        for x, y in points:
            hit = user32.WindowFromPoint(POINT(int(x), int(y)))
            if not hit:
                continue
            root = user32.GetAncestor(hit, GA_ROOT)
            root_value = int(root) if root else int(hit)
            if root_value == int(info.hwnd):
                return True
            # Some shell builds expose XAML/taskbar surfaces under a separate
            # root.  Accept well-known shell/taskbar classes, but never generic
            # application windows.
            cls = _get_window_class(root_value).casefold()
            if any(token in cls for token in ("shell_traywnd", "traynotifywnd", "taskbar", "xaml")):
                return True
        return False
    except Exception:
        return False


def capture_windows_taskbar_with_clock(
) -> tuple[Image.Image, tuple[int, int, int, int] | None]:
    """Capture the *real, currently visible* Windows taskbar only.

    Cross-machine policy:
    1. Resolve taskbar/monitor/DPI dynamically.
    2. Do NOT raise/restore the taskbar or fabricate a replacement strip.
    3. Verify the taskbar is actually exposed on screen.
    4. Capture final DWM screen pixels with Desktop-DC BitBlt.
    5. Require visible detail in the clock/system-tray region.

    If the taskbar is covered, auto-hidden, unavailable, or the clock/tray
    cannot be captured reliably, this function raises RuntimeError.  The
    screenshot caller then saves the Chrome image by itself: no taskbar and
    no red date/time box.
    """
    if os.name != "nt":
        raise RuntimeError("Chụp taskbar Win32 chỉ hỗ trợ Windows.")

    info = _get_windows_taskbar_info()
    if info is None:
        raise RuntimeError("Không tìm thấy taskbar Windows (Shell_TrayWnd).")
    _log_taskbar_diagnostic(info)

    left, top, right, bottom = info.rect
    width = right - left
    height = bottom - top
    if width < 40 or height < 3:
        raise RuntimeError(
            "Taskbar đang Auto-hide/ẩn hoặc geometry quá nhỏ; bỏ phần taskbar khỏi ảnh."
        )

    clock_rect = _find_taskbar_clock_rect_relative(
        info.hwnd,
        taskbar_rect=info.rect,
    )
    if clock_rect is None:
        clock_rect = _fallback_clock_rect_for_taskbar(info)

    # Do not manipulate Z-order here. If another application is covering the
    # taskbar, the evidence image must omit the taskbar rather than forcing it
    # above the user's current application.
    try:
        try:
            ctypes.windll.dwmapi.DwmFlush()
        except Exception:
            pass
        time.sleep(0.05)

        if not _taskbar_is_exposed_on_screen(info):
            raise RuntimeError(
                "Taskbar đang bị cửa sổ khác che; bỏ phần taskbar khỏi ảnh."
            )

        image = _capture_screen_region_win32(
            info.rect, region_name="taskbar Windows"
        ).convert("RGB")

        if not _image_has_visible_content(image):
            raise RuntimeError(
                "Ảnh taskbar không có nội dung hiển thị hợp lệ; bỏ phần taskbar khỏi ảnh."
            )

        if clock_rect is None or not _image_region_has_detail(image, clock_rect):
            raise RuntimeError(
                "Không chụp được vùng ngày/giờ hoặc system tray; bỏ phần taskbar khỏi ảnh."
            )

        return image, clock_rect
    except RuntimeError:
        raise
    except Exception as exc:
        raise RuntimeError(f"Chụp taskbar Windows thất bại: {exc}") from exc

def capture_windows_taskbar() -> Image.Image:
    """Compatibility wrapper returning the dynamically captured taskbar."""
    image, _clock_rect = capture_windows_taskbar_with_clock()
    return image


def capture_browser_viewport(driver: webdriver.Chrome) -> Image.Image:
    """Chụp riêng viewport của tab ChatGPT bằng WebDriver, không chụp desktop."""
    png = driver.get_screenshot_as_png()
    if not png:
        raise RuntimeError("WebDriver không trả về dữ liệu screenshot.")
    with Image.open(io.BytesIO(png)) as source:
        return source.convert("RGB")


def _get_window_text(hwnd: int) -> str:
    if os.name != "nt":
        return ""
    user32 = ctypes.windll.user32
    length = user32.GetWindowTextLengthW(hwnd)
    if length <= 0:
        return ""
    buffer = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buffer, length + 1)
    return buffer.value


def _get_window_class(hwnd: int) -> str:
    if os.name != "nt":
        return ""
    user32 = ctypes.windll.user32
    buffer = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(hwnd, buffer, 256)
    return buffer.value


def _find_chrome_window_by_title_marker(marker: str) -> int | None:
    """Tìm HWND Chrome automation bằng marker tạm trong document.title."""
    if os.name != "nt":
        return None

    user32 = ctypes.windll.user32
    found: list[int] = []

    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def callback(hwnd, _lparam):
        try:
            if not user32.IsWindowVisible(hwnd):
                return True
            class_name = _get_window_class(int(hwnd))
            if class_name != "Chrome_WidgetWin_1":
                return True
            title = _get_window_text(int(hwnd))
            if marker in title:
                found.append(int(hwnd))
                return False
        except Exception:
            pass
        return True

    user32.EnumWindows(WNDENUMPROC(callback), 0)
    return found[0] if found else None


def _capture_hwnd_with_printwindow(hwnd: int, window_name: str = "cửa sổ") -> Image.Image:
    """Chụp trực tiếp một HWND bằng Win32 PrintWindow, không cần foreground."""
    if os.name != "nt":
        raise RuntimeError("PrintWindow chỉ hỗ trợ Windows.")

    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32

    # Khai báo kiểu Win32 handle rõ ràng để không bị truncate trên Python/Windows 64-bit.
    HWND = ctypes.c_void_p
    HDC = ctypes.c_void_p
    HGDIOBJ = ctypes.c_void_p
    HBITMAP = ctypes.c_void_p

    user32.GetWindowRect.argtypes = [HWND, ctypes.c_void_p]
    user32.GetWindowRect.restype = ctypes.c_bool
    user32.GetWindowDC.argtypes = [HWND]
    user32.GetWindowDC.restype = HDC
    user32.ReleaseDC.argtypes = [HWND, HDC]
    user32.ReleaseDC.restype = ctypes.c_int
    user32.PrintWindow.argtypes = [HWND, HDC, ctypes.c_uint]
    user32.PrintWindow.restype = ctypes.c_bool

    gdi32.CreateCompatibleDC.argtypes = [HDC]
    gdi32.CreateCompatibleDC.restype = HDC
    gdi32.CreateCompatibleBitmap.argtypes = [HDC, ctypes.c_int, ctypes.c_int]
    gdi32.CreateCompatibleBitmap.restype = HBITMAP
    gdi32.SelectObject.argtypes = [HDC, HGDIOBJ]
    gdi32.SelectObject.restype = HGDIOBJ
    gdi32.GetDIBits.argtypes = [
        HDC, HBITMAP, ctypes.c_uint, ctypes.c_uint,
        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint,
    ]
    gdi32.GetDIBits.restype = ctypes.c_int
    gdi32.DeleteObject.argtypes = [HGDIOBJ]
    gdi32.DeleteObject.restype = ctypes.c_bool
    gdi32.DeleteDC.argtypes = [HDC]
    gdi32.DeleteDC.restype = ctypes.c_bool

    class RECT(ctypes.Structure):
        _fields_ = [
            ("left", ctypes.c_long),
            ("top", ctypes.c_long),
            ("right", ctypes.c_long),
            ("bottom", ctypes.c_long),
        ]

    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [
            ("biSize", ctypes.c_uint32),
            ("biWidth", ctypes.c_long),
            ("biHeight", ctypes.c_long),
            ("biPlanes", ctypes.c_ushort),
            ("biBitCount", ctypes.c_ushort),
            ("biCompression", ctypes.c_uint32),
            ("biSizeImage", ctypes.c_uint32),
            ("biXPelsPerMeter", ctypes.c_long),
            ("biYPelsPerMeter", ctypes.c_long),
            ("biClrUsed", ctypes.c_uint32),
            ("biClrImportant", ctypes.c_uint32),
        ]

    class RGBQUAD(ctypes.Structure):
        _fields_ = [
            ("rgbBlue", ctypes.c_ubyte),
            ("rgbGreen", ctypes.c_ubyte),
            ("rgbRed", ctypes.c_ubyte),
            ("rgbReserved", ctypes.c_ubyte),
        ]

    class BITMAPINFO(ctypes.Structure):
        _fields_ = [
            ("bmiHeader", BITMAPINFOHEADER),
            ("bmiColors", RGBQUAD * 1),
        ]

    rect = RECT()
    if not user32.GetWindowRect(hwnd, ctypes.byref(rect)):
        raise RuntimeError(f"Không lấy được kích thước {window_name}.")

    width = int(rect.right - rect.left)
    height = int(rect.bottom - rect.top)
    if width <= 10 or height <= 10:
        raise RuntimeError(f"Kích thước {window_name} không hợp lệ: {width}x{height}")

    hdc_window = user32.GetWindowDC(hwnd)
    if not hdc_window:
        raise RuntimeError(f"Không lấy được Window DC của {window_name}.")

    hdc_mem = gdi32.CreateCompatibleDC(hdc_window)
    hbitmap = gdi32.CreateCompatibleBitmap(hdc_window, width, height)
    old_object = gdi32.SelectObject(hdc_mem, hbitmap)

    try:
        # PW_RENDERFULLCONTENT = 0x00000002, hữu ích với cửa sổ Chromium hiện đại.
        printed = user32.PrintWindow(hwnd, hdc_mem, 0x00000002)
        if not printed:
            printed = user32.PrintWindow(hwnd, hdc_mem, 0)
        if not printed:
            raise RuntimeError(f"Windows PrintWindow không capture được {window_name}.")

        bmi = BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = width
        # Âm để ảnh top-down, tránh phải flip dọc.
        bmi.bmiHeader.biHeight = -height
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 32
        bmi.bmiHeader.biCompression = 0  # BI_RGB

        buffer_size = width * height * 4
        buffer = ctypes.create_string_buffer(buffer_size)
        scan_lines = gdi32.GetDIBits(
            hdc_mem,
            hbitmap,
            0,
            height,
            buffer,
            ctypes.byref(bmi),
            0,
        )
        if scan_lines != height:
            raise RuntimeError(
                f"GetDIBits chỉ đọc được {scan_lines}/{height} dòng ảnh {window_name}."
            )

        image = Image.frombuffer(
            "RGB",
            (width, height),
            buffer,
            "raw",
            "BGRX",
            0,
            1,
        ).copy()
        return image
    finally:
        try:
            if old_object:
                gdi32.SelectObject(hdc_mem, old_object)
        except Exception:
            pass
        if hbitmap:
            gdi32.DeleteObject(hbitmap)
        if hdc_mem:
            gdi32.DeleteDC(hdc_mem)
        user32.ReleaseDC(hwnd, hdc_window)



def _capture_hwnd_with_bitblt(hwnd: int, window_name: str = "cửa sổ") -> Image.Image:
    """Fallback Win32: BitBlt trực tiếp từ Window DC của đúng HWND.

    Không dùng ImageGrab/desktop crop, vì desktop có thể đang bị Tool SEO hoặc
    ứng dụng khác che. Hàm này chủ yếu dùng fallback cho taskbar shell.
    """
    if os.name != "nt":
        raise RuntimeError("BitBlt Win32 chỉ hỗ trợ Windows.")

    rect = _get_hwnd_rect(hwnd)
    if rect is None:
        raise RuntimeError(f"Không lấy được kích thước {window_name}.")
    left, top, right, bottom = rect
    width = right - left
    height = bottom - top
    if width <= 10 or height <= 4:
        raise RuntimeError(f"Kích thước {window_name} không hợp lệ: {width}x{height}")

    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    HWND = ctypes.c_void_p
    HDC = ctypes.c_void_p
    HGDIOBJ = ctypes.c_void_p
    HBITMAP = ctypes.c_void_p

    user32.GetWindowDC.argtypes = [HWND]
    user32.GetWindowDC.restype = HDC
    user32.ReleaseDC.argtypes = [HWND, HDC]
    user32.ReleaseDC.restype = ctypes.c_int
    gdi32.CreateCompatibleDC.argtypes = [HDC]
    gdi32.CreateCompatibleDC.restype = HDC
    gdi32.CreateCompatibleBitmap.argtypes = [HDC, ctypes.c_int, ctypes.c_int]
    gdi32.CreateCompatibleBitmap.restype = HBITMAP
    gdi32.SelectObject.argtypes = [HDC, HGDIOBJ]
    gdi32.SelectObject.restype = HGDIOBJ
    gdi32.BitBlt.argtypes = [HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
                             HDC, ctypes.c_int, ctypes.c_int, ctypes.c_uint]
    gdi32.BitBlt.restype = ctypes.c_bool

    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [
            ("biSize", ctypes.c_uint32), ("biWidth", ctypes.c_long),
            ("biHeight", ctypes.c_long), ("biPlanes", ctypes.c_ushort),
            ("biBitCount", ctypes.c_ushort), ("biCompression", ctypes.c_uint32),
            ("biSizeImage", ctypes.c_uint32), ("biXPelsPerMeter", ctypes.c_long),
            ("biYPelsPerMeter", ctypes.c_long), ("biClrUsed", ctypes.c_uint32),
            ("biClrImportant", ctypes.c_uint32),
        ]
    class RGBQUAD(ctypes.Structure):
        _fields_ = [("rgbBlue", ctypes.c_ubyte), ("rgbGreen", ctypes.c_ubyte),
                    ("rgbRed", ctypes.c_ubyte), ("rgbReserved", ctypes.c_ubyte)]
    class BITMAPINFO(ctypes.Structure):
        _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", RGBQUAD * 1)]

    gdi32.GetDIBits.argtypes = [HDC, HBITMAP, ctypes.c_uint, ctypes.c_uint,
                                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint]
    gdi32.GetDIBits.restype = ctypes.c_int
    gdi32.DeleteObject.argtypes = [HGDIOBJ]
    gdi32.DeleteObject.restype = ctypes.c_bool
    gdi32.DeleteDC.argtypes = [HDC]
    gdi32.DeleteDC.restype = ctypes.c_bool

    src_dc = user32.GetWindowDC(hwnd)
    if not src_dc:
        raise RuntimeError(f"Không lấy được Window DC của {window_name}.")
    mem_dc = gdi32.CreateCompatibleDC(src_dc)
    bitmap = gdi32.CreateCompatibleBitmap(src_dc, width, height)
    old_obj = gdi32.SelectObject(mem_dc, bitmap)
    try:
        SRCCOPY = 0x00CC0020
        if not gdi32.BitBlt(mem_dc, 0, 0, width, height, src_dc, 0, 0, SRCCOPY):
            raise RuntimeError(f"BitBlt không capture được {window_name}.")

        bmi = BITMAPINFO()
        bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
        bmi.bmiHeader.biWidth = width
        bmi.bmiHeader.biHeight = -height
        bmi.bmiHeader.biPlanes = 1
        bmi.bmiHeader.biBitCount = 32
        bmi.bmiHeader.biCompression = 0
        buf = ctypes.create_string_buffer(width * height * 4)
        lines = gdi32.GetDIBits(mem_dc, bitmap, 0, height, buf, ctypes.byref(bmi), 0)
        if lines != height:
            raise RuntimeError(f"GetDIBits chỉ đọc được {lines}/{height} dòng ảnh {window_name}.")
        return Image.frombuffer("RGB", (width, height), buf, "raw", "BGRX", 0, 1).copy()
    finally:
        try:
            if old_obj:
                gdi32.SelectObject(mem_dc, old_obj)
        except Exception:
            pass
        if bitmap:
            gdi32.DeleteObject(bitmap)
        if mem_dc:
            gdi32.DeleteDC(mem_dc)
        user32.ReleaseDC(hwnd, src_dc)

def capture_real_chrome_body_from_urlbar(
    driver: webdriver.Chrome,
    crop_tabs_height: int = 0,
) -> Image.Image:
    """V24: chụp NGUYÊN cửa sổ Chrome automation bằng PrintWindow.

    Không ghép riêng URL bar với Selenium viewport nữa. Chỉ crop bỏ dải tab
    phía trên, vì vậy ảnh còn lại gồm thanh URL thật + toàn bộ webpage ChatGPT
    trong cùng một hệ pixel, không có seam/scale lệch giữa hai phần.
    """
    if os.name != "nt":
        raise RuntimeError("Chụp Chrome đầy đủ chỉ hỗ trợ Windows.")

    # Fast path: the HWND was resolved once when Chrome started.  Reusing it is
    # important when Chrome is minimized because even a harmless execute_script
    # used only to change document.title can make ChromeDriver restore the window.
    hwnd = getattr(driver, "_gpt_hwnd", None)
    old_title = None

    if not _win32_is_window(hwnd):
        marker = f"GPT_AUTOMATION_CAPTURE_{os.getpid()}_{time.time_ns()}"
        try:
            try:
                old_title = str(driver.execute_script("return document.title || '';"))
            except Exception:
                old_title = ""
            driver.execute_script("document.title = arguments[0];", marker)

            hwnd = None
            deadline = time.time() + 5
            while time.time() < deadline and hwnd is None:
                hwnd = _find_chrome_window_by_title_marker(marker)
                if hwnd is None:
                    time.sleep(0.1)
            if hwnd is not None:
                setattr(driver, "_gpt_hwnd", int(hwnd))
        finally:
            if old_title is not None:
                try:
                    driver.execute_script("document.title = arguments[0];", old_title)
                except Exception:
                    pass

    if hwnd is None:
        raise RuntimeError("Không tìm được HWND của cửa sổ Chrome automation.")

    full_window = _capture_hwnd_without_popping(driver, int(hwnd)).convert("RGB")

    width, height = full_window.size
    if width <= 10 or height <= 50:
        raise RuntimeError(f"Ảnh Chrome không hợp lệ: {width}x{height}")

    if crop_tabs_height > 0:
        tab_strip_height = int(crop_tabs_height)
        crop_info = {
            "method": "manual",
            "dpi": _get_window_dpi(hwnd),
            "expected": tab_strip_height,
            "detected": tab_strip_height,
            "edge_score": 0.0,
        }
        extra_crop = 0
    else:
        tab_strip_height, crop_info = auto_detect_chrome_tab_strip_height(
            full_window,
            hwnd=hwnd,
        )
        extra_crop = get_auto_extra_top_crop(int(crop_info.get("dpi") or 96))

    detected_crop = max(0, min(int(tab_strip_height), height - 30))
    final_crop_top = max(0, min(detected_crop + extra_crop, height - 30))
    body = full_window.crop((0, final_crop_top, width, height)).convert("RGB")
    return body


def capture_real_chrome_url_bar(
    driver: webdriver.Chrome,
    target_width: int,
    crop_tabs_height: int = 0,
) -> Image.Image:
    """Capture thanh URL THẬT của Chrome automation bằng Win32 PrintWindow.

    V23 không còn tự vẽ dòng ``URL: https://...``. Thay vào đó:
    - gắn marker tạm vào document.title để tìm đúng HWND Chrome automation;
    - PrintWindow capture cửa sổ thật kể cả đang nằm sau VS Code/Excel;
    - cắt bỏ dải tab phía trên;
    - chỉ giữ thanh address/URL thật với back/reload/incognito/icon.

    Marker nằm ở tab title nhưng dải tab bị crop bỏ nên không xuất hiện trong ảnh cuối.
    """
    if os.name != "nt":
        raise RuntimeError("Thanh URL Chrome thật chỉ hỗ trợ Windows.")

    hwnd = getattr(driver, "_gpt_hwnd", None)
    old_title = None

    if not _win32_is_window(hwnd):
        marker = f"GPT_AUTOMATION_CAPTURE_{os.getpid()}_{time.time_ns()}"
        try:
            try:
                old_title = str(driver.execute_script("return document.title || '';"))
            except Exception:
                old_title = ""
            driver.execute_script("document.title = arguments[0];", marker)

            hwnd = None
            deadline = time.time() + 5
            while time.time() < deadline and hwnd is None:
                hwnd = _find_chrome_window_by_title_marker(marker)
                if hwnd is None:
                    time.sleep(0.1)
            if hwnd is not None:
                setattr(driver, "_gpt_hwnd", int(hwnd))
        finally:
            if old_title is not None:
                try:
                    driver.execute_script("document.title = arguments[0];", old_title)
                except Exception:
                    pass

    if hwnd is None:
        raise RuntimeError("Không tìm được HWND của cửa sổ Chrome automation.")

    full_window = _capture_hwnd_without_popping(driver, int(hwnd))

    width, height = full_window.size

    if crop_tabs_height > 0:
        tab_strip_height = int(crop_tabs_height)
    else:
        # Chrome/Windows 11 thông thường ~32-38 px ở cửa sổ 1600x900.
        tab_strip_height = round(height * 0.038)
        tab_strip_height = max(30, min(tab_strip_height, 48))

    url_bar_height = CHROME_URL_BAR_HEIGHT
    top = max(0, min(tab_strip_height, height - 1))
    bottom = min(height, top + url_bar_height)
    if bottom - top < 20:
        raise RuntimeError(
            f"Không crop được thanh URL Chrome: top={top}, bottom={bottom}, height={height}"
        )

    chrome_bar = full_window.crop((0, top, width, bottom)).convert("RGB")

    # Đồng bộ chiều rộng với viewport WebDriver để ghép tự nhiên.
    target_width = max(1, int(target_width))
    if chrome_bar.width != target_width:
        new_height = max(1, round(chrome_bar.height * target_width / chrome_bar.width))
        chrome_bar = chrome_bar.resize(
            (target_width, new_height),
            Image.Resampling.LANCZOS,
        )

    return chrome_bar



def draw_taskbar_clock_box(
    taskbar: Image.Image,
    clock_box_width: int = 0,
    clock_box_height: int = 0,
    margin_right: int = 3,
    margin_bottom: int = 3,
    line_width: int = 5,
    clock_rect: tuple[int, int, int, int] | None = None,
) -> Image.Image:
    """Khoanh đỏ vùng clock/date ở góc phải của taskbar đã capture."""
    output = taskbar.convert("RGB")
    w, h = output.size
    if w <= 0 or h <= 0:
        return output

    mr = max(0, margin_right)
    mb = max(0, margin_bottom)
    lw = max(1, line_width)

    if clock_rect is not None:
        # Clock rect thật từ Win32 child HWND. Thêm padding nhỏ để khung dễ nhìn.
        cx1, cy1, cx2, cy2 = clock_rect
        pad_x = max(3, round(w * 0.002))
        pad_y = 2
        x1 = max(0, int(cx1) - pad_x)
        y1 = max(0, int(cy1) - pad_y)
        x2 = min(w - 1, int(cx2) + pad_x)
        y2 = min(h - 1, int(cy2) + pad_y)
    else:
        # Fallback hình học chỉ khi Windows 11 không expose child clock HWND.
        width = clock_box_width if clock_box_width > 0 else max(120, round(w * 0.075))
        height = clock_box_height if clock_box_height > 0 else h
        width = min(width, w)
        height = min(height, h)
        x2 = max(0, w - mr - 1)
        y2 = max(0, h - mb - 1)
        x1 = max(0, x2 - width)
        y1 = max(0, y2 - height + 1)

    draw = ImageDraw.Draw(output)
    draw.rectangle((x1, y1, x2, y2), outline=(255, 0, 0), width=lw)
    return output


def trim_chrome_bottom_frame(
    chrome_image: Image.Image,
    max_trim_rows: int = 16,
) -> tuple[Image.Image, int]:
    """Tự cắt viền/frame tối ở đáy ảnh PrintWindow trước khi ghép taskbar.

    Trên Chrome maximized, PrintWindow đôi khi giữ lại một dải đen 4-10px
    ở mép dưới cửa sổ. Nếu ghép taskbar ngay sau dải này sẽ nhìn như có
    khoảng hở. V27 chỉ cắt các hàng cuối ảnh có độ sáng rất thấp và khá đồng
    nhất, tối đa `max_trim_rows`, nên không tạo seam giữa Chrome và taskbar.
    """
    image = chrome_image.convert("RGB")
    width, height = image.size
    if height <= 20 or width <= 20:
        return image, 0

    x1 = max(0, round(width * 0.05))
    x2 = min(width, round(width * 0.95))
    step = max(1, (x2 - x1) // 500)
    pixels = image.load()

    def row_stats(y: int) -> tuple[float, float]:
        vals = []
        for x in range(x1, x2, step):
            r, g, b = pixels[x, y]
            vals.append((int(r) + int(g) + int(b)) / 3.0)
        if not vals:
            return 255.0, 999.0
        mean = sum(vals) / len(vals)
        variance = sum((v - mean) ** 2 for v in vals) / len(vals)
        return mean, variance ** 0.5

    trim = 0
    for offset in range(1, min(max_trim_rows, height - 1) + 1):
        y = height - offset
        mean, std = row_stats(y)
        # Chrome frame thường rất tối (~20-50) và ít biến thiên theo hàng.
        if mean < 85 and std < 55:
            trim = offset
        else:
            break

    # Chỉ trim nếu có tối thiểu 2 hàng liên tiếp; tránh ăn nhầm 1px nội dung.
    if trim >= 2:
        return image.crop((0, 0, width, height - trim)).convert("RGB"), trim
    return image, 0


def compose_full_chrome_and_taskbar(
    chrome_image: Image.Image,
    taskbar_image: Image.Image,
) -> Image.Image:
    """V23: ghép nguyên Chrome (URL bar + page) với taskbar thật.

    Hai phần được ép cùng chiều rộng trước khi ghép nên không còn white margin,
    lệch tâm hoặc thay đổi scale giữa address bar và nội dung ChatGPT.
    """
    chrome = chrome_image.convert("RGB")
    taskbar = taskbar_image.convert("RGB")

    chrome, trimmed_bottom = trim_chrome_bottom_frame(chrome)

    target_width = chrome.width
    if taskbar.width != target_width:
        # Taskbar chỉ cao vài chục pixel; resize theo chiều rộng cho khớp chính xác
        # cửa sổ Chrome maximized. Giữ tỉ lệ chiều cao để trông tự nhiên.
        new_height = max(1, round(taskbar.height * target_width / taskbar.width))
        taskbar = taskbar.resize(
            (target_width, new_height),
            Image.Resampling.LANCZOS,
        )

    canvas = Image.new(
        "RGB",
        (target_width, chrome.height + taskbar.height),
        "white",
    )
    canvas.paste(chrome, (0, 0))
    canvas.paste(taskbar, (0, chrome.height))
    return canvas



def save_fullscreen_screenshot(
    driver: webdriver.Chrome,
    search_index: int,
    prompt_index: int,
    check_index: int,
    prompt: str,
    found: bool,
    match_count: int,
    draw_clock_box: bool,
    clock_box_width: int,
    clock_box_height: int,
    clock_margin_right: int,
    clock_margin_bottom: int,
    clock_line_width: int,
    crop_tabs_height: int,
) -> Path:
    """V24 NATURAL BACKGROUND SCREENSHOT + AUTO CROP DPI.

    1) PrintWindow chụp nguyên cửa sổ Chrome automation.
    2) Crop riêng dải tab phía trên; URL bar + ChatGPT vẫn là MỘT ảnh liền.
    3) Lấy RECT taskbar động bằng Win32/SHAppBarMessage.
    4) Chỉ chụp taskbar thật nếu taskbar đang hiển thị và vùng clock/system tray hợp lệ.
    5) Nếu taskbar bị che/ẩn/chụp lỗi: lưu ảnh Chrome nguyên bản, không ghép taskbar, không khoanh giờ.

    Không hard-code độ phân giải, taskbar height hay crop 60px cuối màn hình.
    """
    PROMPT_IMAGE_DIR.mkdir(parents=True, exist_ok=True)
    prompt_folder = (PROMPT_IMAGE_DIR / build_prompt_folder_name(prompt_index, prompt)).resolve()
    prompt_folder.mkdir(parents=True, exist_ok=True)

    chrome_image = capture_real_chrome_body_from_urlbar(
        driver,
        crop_tabs_height=crop_tabs_height,
    )


    # Taskbar evidence is optional. Only use the real taskbar when it is
    # currently visible and capturable. If it is covered/hidden/unavailable,
    # save the Chrome evidence alone (no synthetic time strip, no red clock box).
    taskbar_image = None
    clock_rect = None
    try:
        taskbar_image, clock_rect = capture_windows_taskbar_with_clock()
        taskbar_image = taskbar_image.convert("RGB")
    except Exception as taskbar_error:
        print(f"  -> Cảnh báo: không chụp được taskbar Windows: {taskbar_error}")
        try:
            emit_ui_event(
                "stage",
                search_index=search_index,
                stage="taskbar_capture_warning",
                message=f"Không chụp được taskbar Windows: {taskbar_error}",
            )
        except Exception:
            pass

    if taskbar_image is not None:
        # Đồng bộ chiều rộng trước khi vẽ clock; scale cả Win32 clock rect theo ảnh.
        if taskbar_image.width != chrome_image.width:
            old_w, old_h = taskbar_image.size
            new_height = max(1, round(old_h * chrome_image.width / old_w))
            sx = chrome_image.width / old_w
            sy = new_height / old_h
            taskbar_image = taskbar_image.resize(
                (chrome_image.width, new_height),
                Image.Resampling.LANCZOS,
            )
            if clock_rect is not None:
                x1, y1, x2, y2 = clock_rect
                clock_rect = (
                    round(x1 * sx), round(y1 * sy),
                    round(x2 * sx), round(y2 * sy),
                )

        if draw_clock_box:
            taskbar_image = draw_taskbar_clock_box(
                taskbar_image,
                clock_box_width=clock_box_width,
                clock_box_height=clock_box_height,
                margin_right=clock_margin_right,
                margin_bottom=clock_margin_bottom,
                line_width=clock_line_width,
                clock_rect=clock_rect,
            )

        screenshot = compose_full_chrome_and_taskbar(
            chrome_image,
            taskbar_image,
        )
    else:
        screenshot = chrome_image.convert("RGB")


    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    status = "found" if found else "not_found"
    filename = (
        f"check_{check_index:02d}_search_{search_index:03d}_{status}_{match_count}_{timestamp}.png"
    )
    path = (prompt_folder / filename).resolve()
    screenshot.save(path, format="PNG")

    if not path.exists():
        raise RuntimeError("Không lưu được ảnh Chrome liền khối + taskbar.")
    return path


def discard_screenshot_after_successful_upload(image_path: Path | None) -> bool:
    """Compatibility hook: always retain the original PNG as an offline backup.

    False tells existing upload callers to retain screenshot_path in the result
    and checkpoint. Nothing in the prompt directory is deleted after upload.
    """
    return False



def upload_image_to_imgbb(
    image_path: Path,
    api_keys: ImgBBApiKeyPool | str,
    timeout_seconds: int,
    link_type: str,
    max_attempts: int = 4,
) -> str:
    """Upload to ImgBB with retry and ordered API-key failover.

    Hard quota behavior:
    - ImgBB HTTP 400 + "Rate limit reached" marks only the current key exhausted.
    - If another key exists, upload immediately continues with the next key.
    - If every configured key is exhausted, raise ImgBBAllKeysRateLimitedError;
      callers must stop the whole Tool SEO run.
    """
    if not image_path.exists():
        raise FileNotFoundError(f"Không tìm thấy ảnh để upload: {image_path}")

    pool = api_keys if isinstance(api_keys, ImgBBApiKeyPool) else ImgBBApiKeyPool([api_keys])
    max_attempts = max(1, int(max_attempts))
    retry_delays = [2, 5, 10, 15]
    read_timeout = max(10, min(int(timeout_seconds), 45))
    request_timeout = (12, read_timeout)

    # One outer cycle per API key. Hard-rate-limited keys are never retried.
    while True:
        key_index, api_key = pool.current()
        key_number = key_index + 1
        last_error = "Lỗi ImgBB không xác định"

        for attempt in range(1, max_attempts + 1):
            try:
                print(
                    f"  -> Upload ImgBB key {key_number}/{pool.total()} "
                    f"lần {attempt}/{max_attempts}: {image_path.name}"
                )
                with image_path.open("rb") as image_file:
                    response = requests.post(
                        IMGBB_UPLOAD_URL,
                        params={"key": api_key},
                        files={"image": (image_path.name, image_file, "image/png")},
                        timeout=request_timeout,
                        headers={
                            "User-Agent": "Mozilla/5.0 GPT-SEO-Automation/1.3",
                            "Connection": "close",
                        },
                    )

                status_code = int(response.status_code)
                try:
                    payload = response.json()
                    body_message = _imgbb_error_message(payload)
                except ValueError:
                    payload = None
                    body_message = (response.text or "").replace("\n", " ").strip()[:300]

                if _is_imgbb_hard_rate_limit(status_code, body_message):
                    print(
                        f"  -> ImgBB API key #{key_number} đã Rate limit (HTTP 400). "
                        "Key này sẽ không được dùng lại trong lần chạy hiện tại."
                    )
                    next_key = pool.mark_rate_limited(key_index)
                    if next_key is None:
                        raise ImgBBAllKeysRateLimitedError(
                            f"ImgBB trả 400: Rate limit reached. "
                            f"Tất cả {pool.total()} API key đã hết giới hạn; dừng Tool SEO."
                        )
                    next_index, _ = next_key
                    print(
                        f"  -> Chuyển sang ImgBB API key #{next_index + 1}/{pool.total()} "
                        f"(còn {pool.active_count()} key khả dụng)."
                    )
                    break  # outer while => retry same image with the next key

                if payload is None:
                    last_error = (
                        f"ImgBB trả về dữ liệu không phải JSON (HTTP {status_code})"
                        + (f": {body_message}" if body_message else ".")
                    )
                    if status_code >= 500 and attempt < max_attempts:
                        delay = retry_delays[min(attempt - 1, len(retry_delays) - 1)]
                        print(f"  -> {last_error} Retry sau {delay}s...")
                        time.sleep(delay)
                        continue
                    raise RuntimeError(last_error)

                if status_code == 200 and payload.get("success"):
                    data = payload.get("data") or {}
                    if link_type == "direct":
                        image_url = data.get("url") or data.get("display_url")
                    else:
                        image_url = data.get("url_viewer") or data.get("url")
                    if not image_url:
                        raise RuntimeError(
                            "ImgBB upload thành công nhưng response không có URL ảnh."
                        )
                    print(
                        f"  -> Upload ImgBB thành công bằng key #{key_number} "
                        f"ở lần {attempt}/{max_attempts}."
                    )
                    return str(image_url)

                error_message = _imgbb_error_message(payload)
                last_error = (
                    f"Upload ImgBB thất bại (HTTP {status_code}): "
                    f"{error_message or payload}"
                )

                # Keep existing transient retry behavior for HTTP 429/5xx.
                if (status_code == 429 or status_code >= 500) and attempt < max_attempts:
                    retry_after = response.headers.get("Retry-After", "").strip()
                    if retry_after.isdigit():
                        delay = min(30, max(1, int(retry_after)))
                    else:
                        delay = retry_delays[min(attempt - 1, len(retry_delays) - 1)]
                    print(f"  -> {last_error} Retry sau {delay}s...")
                    time.sleep(delay)
                    continue

                raise RuntimeError(last_error)

            except ImgBBAllKeysRateLimitedError:
                raise
            except (requests.Timeout, requests.ConnectionError) as error:
                last_error = f"Lỗi kết nối ImgBB: {type(error).__name__}: {error}"
                if attempt < max_attempts:
                    delay = retry_delays[min(attempt - 1, len(retry_delays) - 1)]
                    print(f"  -> {last_error} Retry sau {delay}s...")
                    time.sleep(delay)
                    continue
                raise RuntimeError(last_error) from error

        else:
            raise RuntimeError(last_error)

        # We only reach here after the current key hit the hard rate limit.
        continue


def create_excel_workbook(output_path: Path, prompts: list[str], *, save_initial: bool = True) -> tuple[Workbook, object]:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Kết quả"

    reference_header = (
        f"Link nguồn (theo {len(REFERENCE_LINK_DOMAINS)} website)"
        if REFERENCE_LINK_DOMAINS
        else "Link nguồn (tất cả website)"
    )
    sheet.append([
        "Prompt", "URL ảnh", "Trạng thái lần check", reference_header,
        "GPT - Từ khóa bắt được", "GPT - Số lần từng keyword",
    ])
    for prompt in prompts:
        sheet.append([prompt, "", "", "", "", ""])

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:F{len(prompts) + 1}"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sheet.column_dimensions[get_column_letter(1)].width = 70
    sheet.column_dimensions[get_column_letter(2)].width = 65
    sheet.column_dimensions[get_column_letter(3)].width = 42
    sheet.column_dimensions[get_column_letter(4)].width = 80
    sheet.column_dimensions["E"].width = 48
    sheet.column_dimensions["F"].width = 48
    sheet.row_dimensions[1].height = 24

    for row in range(2, len(prompts) + 2):
        sheet.cell(row=row, column=1).alignment = Alignment(vertical="top", wrap_text=True)
        sheet.cell(row=row, column=2).alignment = Alignment(vertical="top", wrap_text=True)
        sheet.cell(row=row, column=3).alignment = Alignment(vertical="top", wrap_text=True)
        sheet.cell(row=row, column=4).alignment = Alignment(vertical="top", wrap_text=True)
        sheet.cell(row=row, column=5).alignment = Alignment(vertical="top", wrap_text=True)
        sheet.cell(row=row, column=6).alignment = Alignment(vertical="top", wrap_text=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    if save_initial:
        save_workbook(workbook, output_path)
    return workbook, sheet


def update_prompt_result_in_excel(
    workbook: Workbook,
    sheet,
    output_path: Path,
    prompt_index: int,
    prompt_results: list[SearchResult],
) -> None:
    """Ghi tất cả URL và trạng thái check của một prompt vào cùng một dòng."""
    row = prompt_index + 1
    ordered = sorted(prompt_results, key=lambda r: r.check_index)

    url_lines = []
    status_lines = []
    reference_lines = []
    for result in ordered:
        if result.image_url:
            url_value = result.image_url
        elif result.screenshot_path and Path(result.screenshot_path).is_file():
            try:
                relative_image = Path(result.screenshot_path).resolve().relative_to(RUN_OUTPUT_DIR.resolve())
                url_value = f"Không có link; ảnh lưu cục bộ: {relative_image.as_posix()}"
            except (OSError, ValueError):
                url_value = f"Không có link; ảnh lưu cục bộ: {Path(result.screenshot_path).name}"
        else:
            url_value = "Không có URL"
        url_lines.append(f"{result.check_index}. {url_value}")

        status_value = result.status or "Lỗi"
        if result.error:
            # Nếu GPT đã check xong nhưng riêng Lightshot lỗi, vẫn giữ kết quả
            # Xuất hiện/Không xuất hiện và ghi thêm lỗi upload để không làm sai KPI.
            error_preview = result.error.replace("\n", " ").strip()[:220]
            if status_value in {"Xuất hiện", "Không xuất hiện"}:
                status_value = f"{status_value} | {error_preview}"
            elif status_value in {"Lỗi", "Yêu cầu đăng nhập"}:
                status_value = f"{status_value} - {error_preview}"
            elif "Lightshot" in error_preview:
                status_value = f"{status_value} | {error_preview}"
        status_lines.append(f"{result.check_index}. {status_value}")

        if result.reference_links:
            links_text = "\n   ".join(result.reference_links)
            reference_lines.append(f"{result.check_index}. {links_text}")
        else:
            reference_lines.append(f"{result.check_index}. Không có link")

    sheet.cell(row=row, column=2).value = "\n\n".join(url_lines)
    sheet.cell(row=row, column=3).value = "\n\n".join(status_lines)
    sheet.cell(row=row, column=4).value = "\n\n".join(reference_lines)

    # Mỗi lần check có một mục; không gộp nhầm keyword của các lần check.
    keyword_lines: list[str] = []
    count_lines: list[str] = []
    for result in ordered:
        matched = list(result.matched_keywords)
        if matched:
            keyword_lines.append(f"{result.check_index}. " + ", ".join(matched))
            # Số lần xuất hiện lấy từ chính matcher của GPT, không đếm lại
            # trong prompt hay sidebar (tránh false positive).
            counts = getattr(result, "keyword_counts", None) or {}
            items = [f"{keyword}: {int(counts.get(keyword, 0))}" for keyword in matched]
            count_lines.append(f"{result.check_index}. " + "; ".join(items))
        else:
            fallback = "Không có" if result.status == "Không xuất hiện" else "Chưa xác định"
            keyword_lines.append(f"{result.check_index}. {fallback}")
            count_lines.append(f"{result.check_index}. {fallback}")

    sheet.cell(row=row, column=5).value = "\n\n".join(keyword_lines)[:32767]
    sheet.cell(row=row, column=6).value = "\n\n".join(count_lines)[:32767]
    for col in (1, 2, 3, 4, 5, 6):
        sheet.cell(row=row, column=col).alignment = Alignment(vertical="top", wrap_text=True)

    # Tính cả số link nguồn để cell không bị cắt quá nhiều khi một check có nhiều citation.
    source_line_count = sum(max(1, len(item.reference_links)) for item in ordered)
    display_units = max(len(ordered) * 2, source_line_count + len(ordered))
    sheet.row_dimensions[row].height = min(409, max(36, 18 * max(1, display_units)))
    save_workbook(workbook, output_path)


def create_overview_image(results: list[SearchResult], output_path: Path) -> Path | None:
    # All screenshots are retained. The optional error overview still includes
    # only screenshots whose upload did not yield a URL.
    items = [result for result in results if result.screenshot_path and not result.image_url]
    if not items:
        return None

    output_path.parent.mkdir(parents=True, exist_ok=True)

    columns = 2 if len(items) > 1 else 1
    rows = math.ceil(len(items) / columns)
    tile_width = 760
    tile_height = 470
    label_height = 42
    margin = 16

    canvas_width = columns * tile_width + (columns + 1) * margin
    canvas_height = rows * (tile_height + label_height) + (rows + 1) * margin
    canvas = Image.new("RGB", (canvas_width, canvas_height), "white")
    draw = ImageDraw.Draw(canvas)

    for position, result in enumerate(items):
        row = position // columns
        column = position % columns
        x = margin + column * (tile_width + margin)
        y = margin + row * (tile_height + label_height + margin)

        with Image.open(result.screenshot_path) as source:
            image = source.convert("RGB")
            image.thumbnail((tile_width, tile_height), Image.Resampling.LANCZOS)
            image = ImageOps.pad(
                image,
                (tile_width, tile_height),
                method=Image.Resampling.LANCZOS,
                color="white",
                centering=(0.5, 0.5),
            )
            canvas.paste(image, (x, y + label_height))

        status = result.status or ("Xuất hiện" if result.found else "Không xuất hiện")
        label = (
            f"Search {result.index:03d} — Prompt {result.prompt_index} — "
            f"Check {result.check_index} — {status} — {result.match_count} lượt match"
        )
        draw.rectangle(
            (x, y, x + tile_width, y + label_height),
            fill="white",
            outline="black",
        )
        draw.text((x + 12, y + 12), label, fill="black")
        draw.rectangle(
            (x, y + label_height, x + tile_width, y + label_height + tile_height),
            outline="black",
            width=2,
        )

    canvas.save(output_path, quality=95)
    return output_path.resolve()


def _chatgpt_page_looks_usable(driver: webdriver.Chrome) -> bool:
    """Trang chỉ được coi là usable khi ChatGPT domain + composer thật sự render."""
    try:
        current_url = str(driver.current_url or "").casefold()
        if "chatgpt.com" not in current_url:
            return False
        found, _ = _composer_text_quick(driver)
        return bool(found)
    except Exception:
        return False


def safe_navigate_to_chatgpt(
    driver: webdriver.Chrome,
    search_index: int,
    attempts: int = NAVIGATION_RETRIES,
) -> None:
    """
    Điều hướng tới ChatGPT có retry và không để lỗi urllib3 ReadTimeout làm crash.

    - page_load_strategy=eager: trả quyền điều khiển khi DOM interactive;
    - page load timeout 35s;
    - nếu timeout nhưng trang thực tế đã mở thì tiếp tục;
    - nếu ChromeDriver treo thật sau nhiều lần thì ném NavigationTimeoutError để
      main restart toàn bộ driver trên đúng Chrome user hiện tại.
    """
    last_error: BaseException | None = None

    for attempt in range(1, max(1, attempts) + 1):
        try:
            driver.set_page_load_timeout(NAVIGATION_TIMEOUT_SECONDS)
            if attempt > 1:
                print(f"  -> Thử tải lại ChatGPT: lần {attempt}/{attempts}...")
            driver.get(CHATGPT_URL)

            # Đợi DOM tối thiểu, không yêu cầu document.readyState=complete.
            WebDriverWait(driver, 12).until(
                lambda d: d.execute_script("return document.readyState")
                in ("interactive", "complete")
            )
            if detect_message_limit(driver):
                raise MessageLimitError("__MESSAGE_LIMIT__")
            return

        except (TimeoutException, ReadTimeoutError, TimeoutError, WebDriverException) as error:
            last_error = error
            print(
                f"  -> Lỗi tải ChatGPT lần {attempt}/{attempts}: "
                f"{type(error).__name__}: {str(error)[:180]}"
            )

            # Renderer có thể timeout dù URL đã chuyển sang ChatGPT. Không tiếp tục
            # chỉ vì current_url đúng: phải chờ composer render thật sự để tránh lỗi
            # submit ngay sau đó.
            try:
                driver.execute_script("window.stop();")
            except Exception:
                pass

            try:
                if detect_message_limit(driver):
                    raise MessageLimitError("__MESSAGE_LIMIT__")
                if _chatgpt_page_looks_usable(driver) or _wait_chatgpt_composer_ready(
                    driver, POST_NAV_READY_SECONDS
                ):
                    if detect_message_limit(driver):
                        raise MessageLimitError("__MESSAGE_LIMIT__")
                    print("  -> Trang ChatGPT đã mở và composer đã sẵn sàng, tiếp tục xử lý.")
                    return
            except Exception as recovery_error:
                if _is_message_limit_error(recovery_error) or detect_message_limit(driver):
                    raise MessageLimitError("__MESSAGE_LIMIT__") from recovery_error

            if attempt < attempts:
                time.sleep(2.0)

    raise NavigationTimeoutError(
        "__NAVIGATION_TIMEOUT__: Không tải được ChatGPT sau "
        f"{attempts} lần cho Search {search_index}. "
        f"Lỗi cuối: {type(last_error).__name__ if last_error else 'Unknown'}: "
        f"{last_error or ''}"
    )



def open_batch_tabs(
    driver: webdriver.Chrome,
    jobs_to_open: list[tuple[int, int, str]],
    start_index: int,
) -> list[SearchJob]:
    """Mở batch tab và retry riêng prompt/tab khi composer/submit tạm lỗi."""
    jobs: list[SearchJob] = []
    if not jobs_to_open:
        return jobs

    total_in_batch = len(jobs_to_open)
    expected_context = str(getattr(driver, "_gpt_incognito_context_id", "") or "").strip()

    for offset, (prompt_index, check_index, prompt) in enumerate(jobs_to_open):
        search_index = start_index + offset

        if offset == 0:
            handle = driver.current_window_handle
            driver.switch_to.window(handle)
            if expected_context:
                current_context = get_current_browser_context_id(driver)
                if current_context != expected_context:
                    raise RuntimeError(
                        "Tab đầu batch không thuộc Incognito context ban đầu. "
                        f"Expected={expected_context!r}, current={current_context!r}"
                    )
        else:
            handle = open_new_tab_background(driver)

        submitted = False
        last_submit_error: BaseException | None = None

        for submit_attempt in range(1, SUBMIT_RETRIES + 1):
            try:
                driver.switch_to.window(handle)
                if submit_attempt > 1:
                    print(
                        f"  -> Phục hồi Search {search_index}: thử gửi prompt "
                        f"lần {submit_attempt}/{SUBMIT_RETRIES}..."
                    )

                safe_navigate_to_chatgpt(driver, search_index)
                if detect_message_limit(driver):
                    raise MessageLimitError("__MESSAGE_LIMIT__")
                dismiss_cookie_banner(driver)
                find_prompt_box(driver)
                set_browser_zoom_125(driver)
                assistant_count_before = len(get_assistant_messages(driver))
                submit_prompt(driver, prompt, assistant_count_before)
                submitted = True
                break

            except RuntimeError as error:
                if _is_message_limit_error(error) or detect_message_limit(driver):
                    raise MessageLimitError("__MESSAGE_LIMIT__") from error
                last_submit_error = error
                if not isinstance(error, PromptSubmissionError):
                    raise

                print(
                    f"  -> Search {search_index}: chưa xác nhận được prompt "
                    f"(lần {submit_attempt}/{SUBMIT_RETRIES})."
                )
                try:
                    driver.execute_script("window.stop();")
                except Exception:
                    pass
                if submit_attempt < SUBMIT_RETRIES:
                    time.sleep(1.5)

            except (TimeoutException, ReadTimeoutError, TimeoutError, WebDriverException) as error:
                last_submit_error = error
                # Lỗi renderer/ChromeDriver cần để main restart driver nếu retry tab không đủ.
                if submit_attempt >= SUBMIT_RETRIES:
                    raise NavigationTimeoutError(
                        "__NAVIGATION_TIMEOUT__: renderer/ChromeDriver lỗi khi gửi "
                        f"Search {search_index}: {type(error).__name__}: {error}"
                    ) from error
                try:
                    driver.execute_script("window.stop();")
                except Exception:
                    pass
                time.sleep(1.5)

        if not submitted:
            raise NavigationTimeoutError(
                "__PROMPT_SUBMIT_FAILED__: Không gửi được prompt sau "
                f"{SUBMIT_RETRIES} lần cho Search {search_index}. "
                f"Lỗi cuối: {type(last_submit_error).__name__ if last_submit_error else 'Unknown'}: "
                f"{last_submit_error or ''}"
            )

        jobs.append(
            SearchJob(
                index=search_index,
                prompt_index=prompt_index,
                check_index=check_index,
                prompt=prompt,
                handle=handle,
                assistant_count_before=assistant_count_before,
            )
        )

        if expected_context:
            current_context = get_current_browser_context_id(driver)
            incognito_label = (
                "Incognito OK" if current_context == expected_context
                else "INCognito CONTEXT ERROR"
            )
        else:
            incognito_label = "Incognito Selenium/JS tab"

        print(
            f"Đã gửi Search {search_index}/{start_index + total_in_batch - 1} "
            f"| Prompt {prompt_index} | Check {check_index}"
        )

    return jobs

def process_job(
    driver: webdriver.Chrome,
    job: SearchJob,
    keywords: list[str],
    imgbb_api_key: ImgBBApiKeyPool,
    upload_timeout: int,
    link_type: str,
    draw_clock_box: bool,
    clock_box_width: int,
    clock_box_height: int,
    clock_margin_right: int,
    clock_margin_bottom: int,
    clock_line_width: int,
    crop_tabs_height: int,
) -> SearchResult:
    driver.switch_to.window(job.handle)

    screenshot_path: Path | None = None
    found = False
    match_count = 0
    matched_keywords: list[str] = []
    keyword_counts: dict[str, int] = {}
    reference_links: list[str] = []
    image_url = ""
    error_message = ""
    status = ""

    try:
        if detect_message_limit(driver):
            raise RuntimeError("__MESSAGE_LIMIT__")

        emit_ui_event(
            "stage",
            search_index=job.index,
            stage="waiting_answer",
            message="Đang chờ câu trả lời ChatGPT...",
        )
        answer_anchor, _answer_text = wait_for_new_answer(
            driver,
            job.prompt,
            search_index=job.index,
        )
        emit_ui_event(
            "stage",
            search_index=job.index,
            stage="answer_received",
            message="Đã nhận câu trả lời. Đang kiểm tra keyword...",
        )

        # Đóng popup login nếu nó xuất hiện ngay sau khi answer hoàn tất.
        dismiss_login_signup_modal(driver, log_when_closed=True)
        if is_login_signup_modal_visible(driver):
            raise RuntimeError("__LOGIN_REQUIRED__")

        # Ghi lại viewport ngay sau khi câu trả lời hoàn thành. Bước quét
        # nguồn có thể làm màn hình tự cuộn; chỉ phục hồi nếu không thấy keyword.
        _save_no_keyword_capture_viewport(driver)

        # Empty Website/domain means capture all citations (the UI says optional).
        reference_links = extract_reference_links_for_domains(
            driver, job.prompt, REFERENCE_LINK_DOMAINS
        )

        keyword_counts = highlight_keywords_exact(driver, job.prompt, keywords)
        matched_keywords = [
            keyword for keyword in keywords if keyword_counts.get(keyword, 0) > 0
        ]
        match_count = sum(keyword_counts.values())
        found = bool(matched_keywords)
        status = "Xuất hiện" if found else "Không xuất hiện"

        scroll_for_capture(driver, job.prompt, answer_anchor, match_count)

        # Popup có thể bật theo timer đúng lúc chuẩn bị chụp. Đóng lần cuối; nếu
        # layout thay đổi thì vẽ lại overlay để tọa độ luôn bám đúng keyword.
        popup_closed = dismiss_login_signup_modal(driver, log_when_closed=True)
        if popup_closed and match_count > 0:
            keyword_counts = highlight_keywords_exact(driver, job.prompt, keywords)
        if is_login_signup_modal_visible(driver):
            raise RuntimeError("__LOGIN_REQUIRED__")
        time.sleep(0.35)

        # SMART CAPTURE 75%: keep both prompt and keyword when possible.
        # If still impossible at 75%, screenshot focuses on the keyword.
        # The original Chrome 125% zoom + page scroll are restored BEFORE upload.
        try:
            capture_layout = prepare_smart_capture_75(
                driver, job.prompt, answer_anchor, match_count,
            )
            # Final settle before PrintWindow; weak machines may still be painting.
            _wait_for_capture_layout_stable(driver, min_wait=0.45, max_wait=2.0)
            if match_count <= 0:
                # Với "Không xuất hiện", chụp đúng viewport sau câu trả lời:
                # không cuộn xuống answer_anchor, không auto zoom.
                _restore_no_keyword_capture_viewport(driver)
                _wait_for_capture_layout_stable(driver, min_wait=0.35, max_wait=1.50)
            emit_ui_event(
                "stage",
                search_index=job.index,
                stage="screenshot",
                message=(
                    "Đang chụp ảnh bằng chứng "
                    f"({capture_layout.get('zoomPercent', ZOOM_PERCENT)}%, "
                    f"{capture_layout.get('mode', 'normal')})..."
                ),
            )
            if not DRAW_KEYWORD_BOX:
                driver.execute_script("""
                    const style=document.createElement('style');
                    style.id='toolseo-hide-keyword-box';
                    style.textContent='.keyword-red-overlay { visibility:hidden !important; } .keyword-red-box { outline:none !important; border-color:transparent !important; box-shadow:none !important; background:transparent !important; }';
                    document.head.appendChild(style);
                """)
            screenshot_path = save_fullscreen_screenshot(
                driver,
                job.index,
                job.prompt_index,
                job.check_index,
                job.prompt,
                found,
                match_count,
                draw_clock_box=draw_clock_box,
                clock_box_width=clock_box_width,
                clock_box_height=clock_box_height,
                clock_margin_right=clock_margin_right,
                clock_margin_bottom=clock_margin_bottom,
                clock_line_width=clock_line_width,
                crop_tabs_height=crop_tabs_height,
            )
        finally:
            # Also restore after screenshot failure, before upload or next prompt.
            _restore_temporary_capture_zoom(driver)
            _clear_no_keyword_capture_viewport(driver)
            # Leave the next action a stable restored page, even on slower CPUs.
            time.sleep(0.35)

        try:
            emit_ui_event(
                "stage",
                search_index=job.index,
                stage="uploading",
                message="Đang upload ảnh lên Lightshot...",
            )
            image_url = str(upload_image_to_imgbb(
                screenshot_path,
                imgbb_api_key,
                upload_timeout,
                link_type,
            ) or "").strip()
            if not image_url:
                raise RuntimeError("Lightshot không trả về URL ảnh hợp lệ.")
            if discard_screenshot_after_successful_upload(screenshot_path):
                screenshot_path = None
            emit_ui_event(
                "stage",
                search_index=job.index,
                stage="uploaded",
                message="Upload Lightshot thành công; đã giữ ảnh backup trên máy.",
            )
        except ImgBBAllKeysRateLimitedError:
            raise
        except Exception as upload_error:
            # Không biến một kết quả GPT hợp lệ thành "Lỗi" chỉ vì Lightshot lỗi.
            error_message = (
                f"Lỗi upload Lightshot: {type(upload_error).__name__}: {upload_error}"
            )
            print(
                f"Search {job.index} | {status} nhưng Lightshot lỗi: {error_message}"
            )

    except ImgBBAllKeysRateLimitedError:
        raise
    except Exception as error:
        # Tiếp tục search kế tiếp thay vì dừng toàn bộ batch.
        if _is_message_limit_error(error) or detect_message_limit(driver):
            status = "Giới hạn tin nhắn"
            error_message = "ChatGPT hiển thị thông báo giới hạn sử dụng/tin nhắn."
        elif str(error) == "__LOGIN_REQUIRED__":
            status = "Yêu cầu đăng nhập"
            error_message = "Popup Đăng nhập/Đăng ký xuất hiện và không thể tự đóng."
        else:
            status = "Lỗi"
            error_message = f"{type(error).__name__}: {error}"
        print(f"Search {job.index} | {status}: {error_message}")

        # Nếu lỗi xảy ra sau khi trang đã hiển thị, vẫn cố chụp ảnh làm bằng chứng.
        if screenshot_path is None:
            try:
                screenshot_path = save_fullscreen_screenshot(
                    driver,
                    job.index,
                    job.prompt_index,
                    job.check_index,
                    job.prompt,
                    False,
                    0,
                    draw_clock_box=draw_clock_box,
                    clock_box_width=clock_box_width,
                    clock_box_height=clock_box_height,
                    clock_margin_right=clock_margin_right,
                    clock_margin_bottom=clock_margin_bottom,
                    clock_line_width=clock_line_width,
                    crop_tabs_height=crop_tabs_height,
                )
                try:
                    image_url = str(upload_image_to_imgbb(
                        screenshot_path,
                        imgbb_api_key,
                        upload_timeout,
                        link_type,
                    ) or "").strip()
                    if not image_url:
                        raise RuntimeError("Lightshot không trả về URL ảnh hợp lệ.")
                    if discard_screenshot_after_successful_upload(screenshot_path):
                        screenshot_path = None
                except ImgBBAllKeysRateLimitedError:
                    raise
                except Exception as upload_error:
                    upload_message = (
                        f"Lỗi upload Lightshot: {type(upload_error).__name__}: {upload_error}"
                    )
                    error_message = (
                        f"{error_message} | {upload_message}"
                        if error_message
                        else upload_message
                    )
            except Exception as capture_error:
                capture_message = f"{type(capture_error).__name__}: {capture_error}"
                error_message = (
                    f"{error_message} | {capture_message}"
                    if error_message
                    else capture_message
                )

    return SearchResult(
        index=job.index,
        prompt_index=job.prompt_index,
        check_index=job.check_index,
        prompt=job.prompt,
        keywords=keywords,
        matched_keywords=matched_keywords,
        keyword_counts=keyword_counts,
        found=found,
        match_count=match_count,
        image_url=image_url,
        screenshot_path=screenshot_path,
        reference_links=reference_links,
        status=status,
        error=error_message,
    )


def close_batch_tabs(driver: webdriver.Chrome, jobs: list[SearchJob]) -> None:
    first_handle = jobs[0].handle

    for job in reversed(jobs[1:]):
        try:
            driver.switch_to.window(job.handle)
            driver.close()
        except WebDriverException:
            continue

    driver.switch_to.window(first_handle)


def shutdown_driver(driver: webdriver.Chrome | None) -> None:
    if driver is None:
        return

    try:
        stop_event = getattr(driver, "_gpt_window_guard_stop", None)
        if stop_event is not None:
            stop_event.set()
    except Exception:
        pass

    try:
        driver.quit()
    except WebDriverException:
        pass
    # Chrome user-data is now a persistent Tool SEO cache. Do NOT delete it here;
    # later driver restarts and future Tool SEO runs intentionally reuse it.


def open_and_process_single_job(
    driver: webdriver.Chrome,
    job_item: tuple[int, int, str],
    search_index: int,
    keywords: list[str],
    imgbb_api_key: ImgBBApiKeyPool,
    upload_timeout: int,
    link_type: str,
    draw_clock_box: bool,
    clock_box_width: int,
    clock_box_height: int,
    clock_margin_right: int,
    clock_margin_bottom: int,
    clock_line_width: int,
    crop_tabs_height: int,
) -> SearchResult:
    jobs = open_batch_tabs(driver, [job_item], search_index)
    try:
        result = process_job(
            driver,
            jobs[0],
            keywords,
            imgbb_api_key,
            upload_timeout,
            link_type,
            draw_clock_box=draw_clock_box,
            clock_box_width=clock_box_width,
            clock_box_height=clock_box_height,
            clock_margin_right=clock_margin_right,
            clock_margin_bottom=clock_margin_bottom,
            clock_line_width=clock_line_width,
            crop_tabs_height=crop_tabs_height,
        )
    finally:
        try:
            close_batch_tabs(driver, jobs)
        except WebDriverException as cleanup_error:
            # Preserve a finished result/limit signal even if its tab vanished.
            print(f"Không đóng được tab retry: {cleanup_error}")
    return result


def retry_message_limit_with_profiles(
    current_profile_index: int,
    chrome_profiles: list[ChromeProfile],
    chrome_user_data_dir: Path,
    job_item: tuple[int, int, str],
    search_index: int,
    keywords: list[str],
    imgbb_api_key: ImgBBApiKeyPool,
    upload_timeout: int,
    link_type: str,
    draw_clock_box: bool,
    clock_box_width: int,
    clock_box_height: int,
    clock_margin_right: int,
    clock_margin_bottom: int,
    clock_line_width: int,
    crop_tabs_height: int,
) -> tuple[SearchResult | None, webdriver.Chrome | None, int, bool]:
    """Phục hồi khi gặp giới hạn tin nhắn và tự chuyển Chrome user.

    Khi profile hiện tại đã hết lượt, bắt đầu từ user kế tiếp trong pool.
    Profile hết lượt hoặc chưa đăng nhập được bỏ qua; lỗi runtime khác được
    restart có giới hạn trước khi chuyển tiếp. Chỉ trả về khi có kết quả hợp lệ.
    """
    prompt_index, check_index, prompt = job_item
    last_result: SearchResult | None = None
    profile_index = current_profile_index

    if 0 < current_profile_index <= len(chrome_profiles):
        _reset_deadlines.setdefault(chrome_profiles[current_profile_index-1].directory,float("inf"))
    for profile_index in available_profiles(chrome_profiles, current_profile_index):
        profile = chrome_profiles[profile_index]
        print("\n" + "-" * 76)
        print(
            f"Thử xử lý lại Prompt {prompt_index} | Check {check_index} "
            f"bằng Chrome user: {profile.display_name} ({profile.directory})"
        )
        if profile.email:
            print(f"Chrome account: {profile.email}")

        emit_ui_event(
            "stage",
            search_index=search_index,
            stage="profile_switch",
            message=(
                f"Đang chuyển Chrome user {profile_index + 1}/{len(chrome_profiles)}: "
                f"{profile.display_name}..."
            ),
        )

        driver: webdriver.Chrome | None = None
        profile_failed = False
        profile_limited = False
        handed_off = False

        # Mở Chrome profile với retry riêng. Nếu profile này không dùng được,
        # bỏ qua sang profile kế tiếp thay vì kết thúc toàn bộ chương trình.
        for driver_attempt in range(1, PROFILE_SWITCH_DRIVER_RETRIES + 1):
            try:
                driver = create_driver(
                    chrome_user_data_dir,
                    profile,
                    search_index=search_index,
                )
                break
            except Exception as error:
                print(
                    f"Không mở được Chrome user {profile.display_name} "
                    f"lần {driver_attempt}/{PROFILE_SWITCH_DRIVER_RETRIES}: "
                    f"{type(error).__name__}: {error}"
                )
                emit_ui_event(
                    "stage",
                    search_index=search_index,
                    stage="profile_driver_error",
                    message=(
                        f"Chrome user {profile.display_name} mở lỗi "
                        f"({driver_attempt}/{PROFILE_SWITCH_DRIVER_RETRIES})."
                    ),
                )
                shutdown_driver(driver)
                driver = None
                if driver_attempt < PROFILE_SWITCH_DRIVER_RETRIES:
                    time.sleep(2.0)

        if driver is None:
            print(
                f"Bỏ qua Chrome user {profile.display_name} vì không khởi động được. "
                "Chuyển sang user tiếp theo."
            )
            continue

        try:
            retry_attempt = 1
            while retry_attempt <= 3:
                print(
                    f"Retry giới hạn tin nhắn {retry_attempt}/3 "
                    f"| Prompt {prompt_index} | Check {check_index} "
                    f"| User {profile_index + 1}/{len(chrome_profiles)}"
                )
                emit_ui_event(
                    "stage",
                    search_index=search_index,
                    stage="profile_retry",
                    message=(
                        f"User {profile.display_name}: thử lại {retry_attempt}/3..."
                    ),
                )

                try:
                    result = open_and_process_single_job(
                        driver,
                        job_item,
                        search_index,
                        keywords,
                        imgbb_api_key,
                        upload_timeout,
                        link_type,
                        draw_clock_box,
                        clock_box_width,
                        clock_box_height,
                        clock_margin_right,
                        clock_margin_bottom,
                        clock_line_width,
                        crop_tabs_height,
                    )
                except Exception as error:
                    if _is_message_limit_error(error) or detect_message_limit(driver):
                        profile_limited = True
                        print(
                            f"User {profile.display_name} đã hết lượt (MESSAGE_LIMIT). "
                            "Đóng phiên và chuyển ngay sang user tiếp theo."
                        )
                        break

                    # Lỗi runtime khác giới hạn: restart profile hiện tại tối đa
                    # theo PROFILE_SWITCH_DRIVER_RETRIES rồi mới bỏ qua.
                    print(
                        f"User {profile.display_name} lỗi khi chạy: "
                        f"{type(error).__name__}: {error}"
                    )
                    emit_ui_event(
                        "stage",
                        search_index=search_index,
                        stage="profile_runtime_error",
                        message=(
                            f"User {profile.display_name} gặp lỗi, đang khởi động lại Chrome..."
                        ),
                    )
                    shutdown_driver(driver)
                    driver = None

                    if retry_attempt >= 3:
                        profile_failed = True
                        break
                    recovered = False
                    for recover_attempt in range(1, PROFILE_SWITCH_DRIVER_RETRIES + 1):
                        try:
                            driver = create_driver(
                                chrome_user_data_dir,
                                profile,
                                search_index=search_index,
                            )
                            recovered = True
                            break
                        except Exception as restart_error:
                            print(
                                f"Restart user {profile.display_name} "
                                f"{recover_attempt}/{PROFILE_SWITCH_DRIVER_RETRIES} lỗi: "
                                f"{type(restart_error).__name__}: {restart_error}"
                            )
                            shutdown_driver(driver)
                            driver = None
                            if recover_attempt < PROFILE_SWITCH_DRIVER_RETRIES:
                                time.sleep(2.0)

                    if not recovered:
                        profile_failed = True
                        break

                    retry_attempt += 1
                    continue

                last_result = result

                if result.status == "Giới hạn tin nhắn":
                    profile_limited = True
                    print(
                        f"User {profile.display_name} đã hết lượt. "
                        "Không gửi lại prompt trên user này; chuyển sang user tiếp theo."
                    )
                    break

                if result.status == "Yêu cầu đăng nhập":
                    profile_failed = True
                    print(
                        f"User {profile.display_name} chưa đăng nhập ChatGPT. "
                        "Bỏ qua profile này và thử user tiếp theo."
                    )
                    break

                if result.status in {"Xuất hiện", "Không xuất hiện"}:
                    print(
                        f"Đã chuyển thành công sang user {profile.display_name}. "
                        "Tiếp tục các lần check tiếp theo."
                    )
                    emit_ui_event(
                        "stage",
                        search_index=search_index,
                        stage="profile_switch_success",
                        message=f"Chuyển user thành công: {profile.display_name}.",
                    )
                    handed_off = True
                    return result, driver, profile_index, False

                # Trạng thái lỗi khác không được coi là chuyển user thành công.
                print(
                    f"User {profile.display_name} chưa xử lý được search: "
                    f"{result.status or 'Không xác định'} | {result.error}"
                )
                retry_attempt += 1

        finally:
            if not handed_off:
                shutdown_driver(driver)
                driver = None

        if driver is not None:
            shutdown_driver(driver)
            driver = None

        if profile_limited:
            print(
                f"Đã xác nhận MESSAGE_LIMIT trên {profile.display_name}; "
                "đánh dấu user này hết lượt trong lần chạy hiện tại."
            )
        elif profile_failed:
            print(
                f"Chrome user {profile.display_name} không khả dụng/không ổn định. "
                "Bỏ qua và thử user tiếp theo."
            )
        else:
            print(
                f"Đã retry lỗi runtime trên {profile.display_name} nhưng không thành công. "
                "Bỏ qua và thử user tiếp theo."
            )


    print(
        "Đã thử hết toàn bộ Chrome user/profile đã chọn nhưng vẫn chưa xử lý được search hiện tại. "
        "Chương trình sẽ dừng tại đây."
    )
    return last_result, None, max(0, len(chrome_profiles) - 1), True


DRAW_KEYWORD_BOX = True

def main() -> int:
    global DRAW_KEYWORD_BOX
    global CHROME_START_OFFSCREEN, REFERENCE_LINK_DOMAINS
    global RUN_OUTPUT_DIR, INDIVIDUAL_IMAGE_DIR, PROMPT_IMAGE_DIR, OVERVIEW_DIR

    _reset_deadlines.clear()
    args = parse_arguments()
    DRAW_KEYWORD_BOX = not args.no_keyword_box
    # Win32 offscreen parking is not supported on Mac.
    CHROME_START_OFFSCREEN = os.name == "nt" and not bool(args.show_chrome)

    domains: list[str] = []
    if args.reference_domain_file is not None:
        domains.extend(load_reference_domains(args.reference_domain_file))
    for raw_domain in (args.reference_domain_value or []):
        value = str(raw_domain or "").strip()
        if value:
            domains.append(normalize_reference_domain(value))
    # Tương thích CLI cũ: nếu truyền --reference-domain thì nhập thêm vào pool.
    if str(args.reference_domain or "").strip():
        domains.append(normalize_reference_domain(args.reference_domain))
    REFERENCE_LINK_DOMAINS = list(dict.fromkeys(domain for domain in domains if domain))

    max_tabs = max(1, min(args.max_tabs, MAX_TABS_PER_BATCH))

    try:
        prompts = load_prompts(args.prompt_excel)

        keywords: list[str] = []
        if args.keyword_file is not None:
            keywords.extend(load_keywords(args.keyword_file))
        for raw_keyword in (args.keyword_value or []):
            keyword = str(raw_keyword or "").strip()
            if keyword:
                keywords.append(keyword)
        keywords = list(dict.fromkeys(keywords))
        if not keywords:
            raise ValueError("Chưa có keyword để kiểm tra.")

        imgbb_keys = []
        imgbb_api_key = None
        print("Upload ảnh: Lightshot")
        if REFERENCE_LINK_DOMAINS:
            print(
                f"Danh sách website lấy link nguồn: {len(REFERENCE_LINK_DOMAINS)} domain"
            )
            for domain in REFERENCE_LINK_DOMAINS:
                print(f"  - {domain}")

        chrome_user_data_dir = (
            args.chrome_user_data_dir.expanduser().resolve()
            if args.chrome_user_data_dir is not None
            else get_default_chrome_user_data_dir().resolve()
        )
        all_chrome_profiles = load_existing_chrome_profiles(chrome_user_data_dir)

        # UI may restrict the user-rotation pool. Only these profiles are ever
        # opened by the engine, including message-limit recovery.
        requested_pool = [
            str(value).strip() for value in (args.chrome_profile_pool or [])
            if str(value).strip()
        ]
        if requested_pool:
            # Giữ NGUYÊN thứ tự --chrome-profile-pool do UI gửi lên. Đây là
            # thứ tự người dùng đã tick (1, 2, 3...), vì vậy không được sắp lại.
            profile_lookup = {
                profile.directory.casefold(): profile
                for profile in all_chrome_profiles
            }
            chrome_profiles = []
            seen: set[str] = set()
            missing: list[str] = []
            for value in requested_pool:
                key = value.casefold()
                profile = profile_lookup.get(key)
                if profile is None:
                    missing.append(value)
                    continue
                if key in seen:
                    continue
                seen.add(key)
                chrome_profiles.append(profile)

            if missing:
                raise ValueError(
                    "Không tìm thấy Chrome profile đã chọn: " + ", ".join(missing)
                )
            if not chrome_profiles:
                raise ValueError("Danh sách Chrome user tham gia đang trống.")
        else:
            # Không truyền pool = mặc định toàn bộ user theo thứ tự Chrome.
            chrome_profiles = all_chrome_profiles

        if requested_pool:
            # UI gửi --chrome-profile-pool theo đúng thứ tự tick 1, 2, 3...
            # User số 1 luôn là user bắt đầu; không còn bước chọn User bắt đầu riêng.
            selected_chrome_profile = chrome_profiles[0]
        else:
            # Tương thích CLI/bản cũ: nếu không có pool thì vẫn có thể dùng
            # --chrome-profile; nếu không chỉ định thì chọn profile mặc định.
            selected_chrome_profile = choose_chrome_profile(
                chrome_profiles,
                requested_profile=args.chrome_profile,
            )
            start_index = next(
                (index for index, profile in enumerate(chrome_profiles)
                 if profile.directory == selected_chrome_profile.directory),
                0,
            )
            chrome_profiles = (
                chrome_profiles[start_index:] + chrome_profiles[:start_index]
            )
            selected_chrome_profile = chrome_profiles[0]
    except (FileNotFoundError, RuntimeError, ValueError) as error:
        print(f"Lỗi: {error}")
        return 2

    checks_per_prompt = max(1, args.checks_per_prompt)
    expanded_jobs: list[tuple[int, int, str]] = []
    for prompt_index, prompt in enumerate(prompts, start=1):
        for check_index in range(1, checks_per_prompt + 1):
            expanded_jobs.append((prompt_index, check_index, prompt))

    from .resume import RunState, successful
    config = {"prompts": prompts, "keywords": keywords,
              "checks_per_prompt": checks_per_prompt, "domains": REFERENCE_LINK_DOMAINS}
    try:
        if args.resume:
            state = RunState.load(args.resume, config, SearchResult)
            run_output_dir = state.directory
        else:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            run_output_dir = (OUTPUT_ROOT / f"GPT_Search_Result_{timestamp}").resolve()
            state = RunState(run_output_dir, config, f"GPT_Search_Result_{timestamp}.xlsx")
            state.save()
    except (OSError, ValueError, TypeError, KeyError) as error:
        print(f"Không thể Resume/khởi tạo lượt chạy: {error}")
        return 2

    RUN_OUTPUT_DIR = run_output_dir
    INDIVIDUAL_IMAGE_DIR = run_output_dir / "individual_images"
    PROMPT_IMAGE_DIR = run_output_dir / "images"
    OVERVIEW_DIR = run_output_dir
    excel_path = run_output_dir / state.excel_name
    overview_path = run_output_dir / "GPT_Search_Overview.png"
    results = state.results
    # JSON is authoritative: rebuild Excel even if the previous process died
    # during workbook.save(), preserving every committed check and its numbering.
    workbook, sheet = create_excel_workbook(excel_path, prompts, save_initial=False)
    workbook._gpt_resume_state = state
    for prompt_index in sorted({r.prompt_index for r in results}):
        update_prompt_result_in_excel(workbook, sheet, excel_path, prompt_index,
                                      [r for r in results if r.prompt_index == prompt_index])
    save_workbook(workbook, excel_path)
    completed_indices = {r.index for r in results if successful(r)}

    def record_result(result):
        results[:] = [r for r in results if r.index != result.index]
        results.append(result)
        results.sort(key=lambda r: r.index)
        state.save()

    driver: webdriver.Chrome | None = None

    # chrome_profiles giữ đúng thứ tự tick 1, 2, 3... từ UI. User số 1
    # luôn nằm ở index 0 và là user được chạy đầu tiên.
    current_profile_index = 0

    print("=" * 76)
    print("GPT KEYWORD CHECK TOOL")
    print("=" * 76)
    print(f"Số prompt: {len(prompts)}")
    print(f"Số lần check mỗi prompt: {checks_per_prompt}")
    print(f"Tổng số lần check: {len(expanded_jobs)}")
    print(f"Số tab mỗi batch: {max_tabs}")
    print(
        "Chrome automation: "
        + ("ẩn nền/off-screen" if CHROME_START_OFFSCREEN else "hiển thị trên màn hình")
    )
    print("Ảnh: Chrome + nội dung ChatGPT + taskbar Windows.")
    print(f"Thư mục kết quả: {RUN_OUTPUT_DIR.resolve()}")
    print(f"Chrome user số 1 / bắt đầu: {selected_chrome_profile.display_name} ({selected_chrome_profile.directory})")
    if selected_chrome_profile.email:
        print(f"Chrome account: {selected_chrome_profile.email}")
    print(f"User tham gia vòng chạy: {len(chrome_profiles)}")
    for participant_index, participant in enumerate(chrome_profiles, start=1):
        identity = participant.display_name
        if participant.email:
            identity += f" | {participant.email}"
        print(f"  {participant_index}. {identity} ({participant.directory})")
    print("Nếu gặp MESSAGE_LIMIT: bỏ user hiện tại và chuyển ngay sang user tiếp theo trong danh sách đã chọn.")
    print("Khi đã thử hết toàn bộ user Chrome đã chọn mà vẫn bị giới hạn tin nhắn, chương trình sẽ dừng.")
    emit_ui_event(
        "run_started",
        prompt_count=len(prompts),
        checks_per_prompt=checks_per_prompt,
        total_searches=len(expanded_jobs),
        max_tabs=max_tabs,
        output_dir=str(RUN_OUTPUT_DIR.resolve()),
    )

    try:
        for restored in results:
            if restored.index in completed_indices:
                emit_ui_event("search_completed", search_index=restored.index,
                              total_searches=len(expanded_jobs), prompt_index=restored.prompt_index,
                              check_index=restored.check_index, status=restored.status,
                              keywords=restored.matched_keywords, link=restored.image_url,
                              source_links=restored.reference_links, error=restored.error)
        print(f"Excel: {excel_path}")
        print(f"Resume: đã có {len(completed_indices)}/{len(expanded_jobs)} lượt thành công.")
        if len(completed_indices) < len(expanded_jobs):
            driver = create_driver(chrome_user_data_dir, chrome_profiles[current_profile_index])
        job_cursor = 0

        while job_cursor < len(expanded_jobs):
            if job_cursor + 1 in completed_indices:
                job_cursor += 1
                continue
            batch_end = job_cursor + 1
            while (batch_end < min(len(expanded_jobs), job_cursor + max_tabs)
                   and batch_end + 1 not in completed_indices):
                batch_end += 1
            batch_items = expanded_jobs[job_cursor:batch_end]
            first_search_index = job_cursor + 1

            print(
                f"\nBatch {first_search_index}-"
                f"{first_search_index + len(batch_items) - 1}"
            )

            # Mở batch với cơ chế phục hồi ChromeDriver. Lỗi navigation/localhost
            # timeout không làm chương trình crash ngay; driver sẽ được restart trên
            # đúng Chrome user hiện tại rồi thử lại batch từ đầu.
            jobs: list[SearchJob] | None = None
            batch_limit_recovered = False
            for driver_attempt in range(1, DRIVER_RESTART_RETRIES + 1):
                try:
                    jobs = open_batch_tabs(
                        driver,
                        batch_items,
                        first_search_index,
                    )
                    break
                except Exception as open_error:
                    if _is_message_limit_error(open_error) or detect_message_limit(driver):
                        print(
                            f"Batch {first_search_index}: phát hiện MESSAGE_LIMIT "
                            "ngay khi mở/gửi prompt. Bỏ batch chưa xử lý và chuyển user."
                        )
                        shutdown_driver(driver)
                        driver = None

                        # Requeue từ đầu batch trên user mới để không bỏ sót prompt.
                        # Những tab đã gửi trên user cũ sẽ bị đóng cùng driver cũ.
                        emit_ui_event(
                            "search_started",
                            search_index=first_search_index,
                            total_searches=len(expanded_jobs),
                            prompt_index=batch_items[0][0],
                            check_index=batch_items[0][1],
                        )
                        recovered_result, recovered_driver, recovered_profile_index, stop_all = retry_message_limit_with_profiles(
                            current_profile_index + 1,
                            chrome_profiles,
                            chrome_user_data_dir,
                            batch_items[0],
                            first_search_index,
                            keywords,
                            imgbb_api_key,
                            args.upload_timeout,
                            args.link_type,
                            not args.no_clock_box,
                            args.clock_box_width,
                            args.clock_box_height,
                            args.clock_margin_right,
                            args.clock_margin_bottom,
                            args.clock_line_width,
                            args.crop_tabs_height,
                        )

                        current_profile_index = recovered_profile_index
                        driver = recovered_driver

                        if recovered_result is not None:
                            record_result(recovered_result)
                            same_prompt_results = [
                                item for item in results
                                if item.prompt_index == recovered_result.prompt_index
                            ]
                            update_prompt_result_in_excel(
                                workbook,
                                sheet,
                                excel_path,
                                recovered_result.prompt_index,
                                same_prompt_results,
                            )
                            emit_ui_event(
                                "search_completed",
                                search_index=recovered_result.index,
                                total_searches=len(expanded_jobs),
                                prompt_index=recovered_result.prompt_index,
                                check_index=recovered_result.check_index,
                                status=recovered_result.status,
                                keywords=list(recovered_result.matched_keywords),
                                keyword_text=", ".join(recovered_result.matched_keywords),
                                link=recovered_result.image_url or "",
                                source_links=list(recovered_result.reference_links),
                                error=recovered_result.error or "",
                            )

                        if stop_all or driver is None:
                            save_workbook(workbook, excel_path)
                            print(
                                "Đã thử hết các Chrome user được chọn; "
                                "không còn user khả dụng để tiếp tục batch."
                            )
                            emit_ui_event(
                                "run_finished",
                                exit_code=1,
                                completed=len(results),
                                total_searches=len(expanded_jobs),
                                excel=str(excel_path),
                                output_dir=str(RUN_OUTPUT_DIR.resolve()),
                                message="Đã dừng do tất cả user đều hết lượt/không khả dụng.",
                            )
                            return 1

                        # Job đầu batch đã được xử lý trên user mới. Những job còn
                        # lại được mở lại ở vòng while tiếp theo trên cùng user đó.
                        job_cursor += 1
                        batch_limit_recovered = True
                        break

                    if not is_driver_navigation_timeout(open_error):
                        raise

                    print(
                        f"\nChromeDriver/navigation timeout khi mở Batch "
                        f"{first_search_index}-"
                        f"{first_search_index + len(batch_items) - 1}. "
                        f"Restart driver lần {driver_attempt}/{DRIVER_RESTART_RETRIES}."
                    )
                    print(f"Chi tiết: {type(open_error).__name__}: {open_error}")

                    shutdown_driver(driver)
                    driver = None

                    if driver_attempt >= DRIVER_RESTART_RETRIES:
                        raise NavigationTimeoutError(
                            "Đã restart ChromeDriver "
                            f"{DRIVER_RESTART_RETRIES} lần nhưng vẫn không tải được ChatGPT."
                        ) from open_error

                    time.sleep(2.0)
                    driver = create_driver(
                        chrome_user_data_dir,
                        chrome_profiles[current_profile_index],
                    )

            if batch_limit_recovered:
                continue

            if jobs is None:
                raise NavigationTimeoutError("Không tạo được jobs sau khi phục hồi ChromeDriver.")

            batch_restart_required = False
            try:
                for relative_index, job in enumerate(jobs):
                    print(
                        f"Đang xử lý Search {job.index}/{len(expanded_jobs)} "
                        f"| Prompt {job.prompt_index} | Check {job.check_index}..."
                    )
                    emit_ui_event(
                        "search_started",
                        search_index=job.index,
                        total_searches=len(expanded_jobs),
                        prompt_index=job.prompt_index,
                        check_index=job.check_index,
                    )
                    result = process_job(
                        driver,
                        job,
                        keywords,
                        imgbb_api_key,
                        args.upload_timeout,
                        args.link_type,
                        draw_clock_box=not args.no_clock_box,
                        clock_box_width=args.clock_box_width,
                        clock_box_height=args.clock_box_height,
                        clock_margin_right=args.clock_margin_right,
                        clock_margin_bottom=args.clock_margin_bottom,
                        clock_line_width=args.clock_line_width,
                        crop_tabs_height=args.crop_tabs_height,
                    )

                    if result.status == "Giới hạn tin nhắn":
                        print(
                            f"Search {job.index}: gặp MESSAGE_LIMIT trên user hiện tại. "
                            "Đóng phiên và chuyển ngay sang user tiếp theo đã chọn."
                        )

                        try:
                            close_batch_tabs(driver, jobs)
                        except Exception:
                            pass

                        shutdown_driver(driver)
                        driver = None

                        recovered_result, recovered_driver, recovered_profile_index, stop_all = retry_message_limit_with_profiles(
                            current_profile_index + 1,
                            chrome_profiles,
                            chrome_user_data_dir,
                            batch_items[relative_index],
                            job.index,
                            keywords,
                            imgbb_api_key,
                            args.upload_timeout,
                            args.link_type,
                            not args.no_clock_box,
                            args.clock_box_width,
                            args.clock_box_height,
                            args.clock_margin_right,
                            args.clock_margin_bottom,
                            args.clock_line_width,
                            args.crop_tabs_height,
                        )

                        current_profile_index = recovered_profile_index
                        driver = recovered_driver

                        if recovered_result is not None:
                            record_result(recovered_result)
                            same_prompt_results = [
                                item for item in results if item.prompt_index == recovered_result.prompt_index
                            ]
                            update_prompt_result_in_excel(
                                workbook,
                                sheet,
                                excel_path,
                                recovered_result.prompt_index,
                                same_prompt_results,
                            )
                            print(
                                f"Search {job.index}: {recovered_result.status} | "
                                f"Link: {recovered_result.image_url or 'KHÔNG LẤY ĐƯỢC'}"
                            )
                            emit_ui_event(
                                "search_completed",
                                search_index=recovered_result.index,
                                total_searches=len(expanded_jobs),
                                prompt_index=recovered_result.prompt_index,
                                check_index=recovered_result.check_index,
                                status=recovered_result.status,
                                keywords=[
                                    keyword for keyword in recovered_result.matched_keywords
                                ],
                                keyword_text=", ".join(recovered_result.matched_keywords),
                                link=recovered_result.image_url or "",
                                source_links=list(recovered_result.reference_links),
                                error=recovered_result.error or "",
                            )

                        if stop_all or driver is None:
                            save_workbook(workbook, excel_path)
                            print("\nDỪNG CHƯƠNG TRÌNH do đã thử hết toàn bộ user Chrome đã chọn nhưng vẫn gặp giới hạn tin nhắn.")
                            print(f"Excel: {excel_path}")
                            print(f"Thư mục kết quả: {RUN_OUTPUT_DIR.resolve()}")
                            if PROMPT_IMAGE_DIR.exists():
                                print(f"Ảnh theo từng prompt: {PROMPT_IMAGE_DIR.resolve()}")
                            emit_ui_event(
                                "run_finished",
                                exit_code=1,
                                completed=len(results),
                                total_searches=len(expanded_jobs),
                                excel=str(excel_path),
                                image_dir=str(PROMPT_IMAGE_DIR.resolve()),
                                output_dir=str(RUN_OUTPUT_DIR.resolve()),
                                message="Đã dừng do giới hạn tin nhắn.",
                            )
                            return 1

                        job_cursor += 1
                        batch_restart_required = True
                        break

                    record_result(result)
                    same_prompt_results = [
                        item for item in results if item.prompt_index == result.prompt_index
                    ]
                    update_prompt_result_in_excel(
                        workbook,
                        sheet,
                        excel_path,
                        result.prompt_index,
                        same_prompt_results,
                    )

                    print(
                        f"Search {job.index}: {result.status} | "
                        f"Link: {result.image_url or 'KHÔNG LẤY ĐƯỢC'}"
                    )
                    emit_ui_event(
                        "search_completed",
                        search_index=result.index,
                        total_searches=len(expanded_jobs),
                        prompt_index=result.prompt_index,
                        check_index=result.check_index,
                        status=result.status,
                        keywords=[keyword for keyword in result.matched_keywords],
                        keyword_text=", ".join(result.matched_keywords),
                        link=result.image_url or "",
                        source_links=list(result.reference_links),
                        error=result.error or "",
                    )
                    job_cursor += 1
            finally:
                if driver is not None and not batch_restart_required:
                    try:
                        close_batch_tabs(driver, jobs)
                    except Exception:
                        pass

            if batch_restart_required:
                continue

        rate_exit_code = 0
        rate_message = "Hoàn thành."
        if args.ensure_rate:
            from .rate_assurance import run_assurance
            rendered = {r.index: r for r in results}

            def persist_assurance():
                state.save()
                changed = [r for r in results if rendered.get(r.index) is not r]
                for pi in sorted({r.prompt_index for r in changed}):
                    update_prompt_result_in_excel(workbook, sheet, excel_path, pi,
                        [r for r in results if r.prompt_index == pi])
                if not changed:
                    save_workbook(workbook, excel_path)
                for r in changed:
                    rendered[r.index] = r
                    emit_ui_event('search_completed', search_index=r.index,
                        total_searches=len(expanded_jobs), prompt_index=r.prompt_index,
                        check_index=r.check_index, status=r.status, keywords=r.matched_keywords,
                        link=r.image_url or '', source_links=r.reference_links, error=r.error or '')

            def rate_progress(pi, found, total, entry, message):
                print(f"ĐẢM BẢO | Prompt {pi} | {found}/{total} = {found*100/total:.1f}% | "
                      f"mục tiêu {args.rate_target}% | vòng {entry['round']}/{args.rate_rounds} | {message}")
                emit_ui_event('assurance_progress', prompt_index=pi, found=found, checks=total,
                    target=args.rate_target, round=entry['round'], rounds=args.rate_rounds, message=message)

            def rate_attempt(index):
                nonlocal driver, current_profile_index
                if driver is None:
                    driver = create_driver(chrome_user_data_dir, chrome_profiles[current_profile_index])
                item = expanded_jobs[index - 1]
                result = None
                try:
                    result = open_and_process_single_job(driver, item, index, keywords,
                        imgbb_api_key, args.upload_timeout, args.link_type, not args.no_clock_box,
                        args.clock_box_width, args.clock_box_height, args.clock_margin_right,
                        args.clock_margin_bottom, args.clock_line_width, args.crop_tabs_height)
                except Exception as error:
                    if not (_is_message_limit_error(error) or detect_message_limit(driver)):
                        raise
                if result is None or result.status == 'Giới hạn tin nhắn':
                    shutdown_driver(driver)
                    driver = None
                    recovered, driver, current_profile_index, stop_all = retry_message_limit_with_profiles(
                        current_profile_index + 1, chrome_profiles, chrome_user_data_dir, item, index,
                        keywords, imgbb_api_key, args.upload_timeout, args.link_type,
                        not args.no_clock_box, args.clock_box_width, args.clock_box_height,
                        args.clock_margin_right, args.clock_margin_bottom, args.clock_line_width,
                        args.crop_tabs_height)
                    return recovered or result, stop_all or driver is None
                return result, False

            def rate_batch(indices):
                nonlocal driver, current_profile_index
                if max_tabs == 1:
                    for index in indices:
                        result, stop = rate_attempt(index)
                        yield result, stop
                        if stop:
                            return
                    return
                if driver is None:
                    driver = create_driver(chrome_user_data_dir, chrome_profiles[current_profile_index])
                batch_driver = driver
                jobs = []
                fallback = False
                try:
                    try:
                        jobs = open_batch_tabs(driver, [expanded_jobs[i-1] for i in indices], indices[0])
                        for job, index in zip(jobs, indices):
                            job.index = index
                    except Exception as error:
                        if not (_is_message_limit_error(error) or detect_message_limit(driver)):
                            raise
                        # All submitted but uncommitted tabs are abandoned. The
                        # first queued slot is recovered on the next user.
                        fallback = True
                    for offset, index in enumerate(indices):
                        if fallback and driver is not batch_driver:
                            result, stop = rate_attempt(index)
                        else:
                            result = None
                            if not fallback:
                                try:
                                    result = process_job(driver, jobs[offset], keywords, imgbb_api_key,
                                        args.upload_timeout, args.link_type, not args.no_clock_box,
                                        args.clock_box_width, args.clock_box_height, args.clock_margin_right,
                                        args.clock_margin_bottom, args.clock_line_width, args.crop_tabs_height)
                                except Exception as error:
                                    if not (_is_message_limit_error(error) or detect_message_limit(driver)):
                                        raise
                            stop = False
                            if result is None or result.status == 'Giới hạn tin nhắn':
                                shutdown_driver(driver)
                                driver = None
                                recovered, driver, current_profile_index, stop_all = retry_message_limit_with_profiles(
                                    current_profile_index + 1, chrome_profiles, chrome_user_data_dir,
                                    expanded_jobs[index-1], index, keywords, imgbb_api_key,
                                    args.upload_timeout, args.link_type, not args.no_clock_box,
                                    args.clock_box_width, args.clock_box_height, args.clock_margin_right,
                                    args.clock_margin_bottom, args.clock_line_width, args.crop_tabs_height)
                                result = recovered or result
                                stop = stop_all or driver is None
                                fallback = True
                        yield result, stop
                        if stop:
                            return
                finally:
                    if driver is batch_driver:
                        if jobs:
                            try:
                                close_batch_tabs(driver, jobs)
                                # close_batch_tabs keeps its first tab for reuse;
                                # navigate it away to stop any remaining response.
                                driver.get('about:blank')
                            except WebDriverException:
                                shutdown_driver(driver)
                                driver = None
                        else:
                            # open_batch_tabs may have raised after opening tabs.
                            shutdown_driver(driver)
                            driver = None


            reached, rate_stopped = run_assurance(state, args.rate_trigger, args.rate_target,
                args.rate_rounds, rate_attempt, persist_assurance, rate_progress,
                batch_attempt=rate_batch, batch_size=max_tabs)
            if rate_stopped:
                rate_exit_code = 1
                rate_message = 'Đã dừng kiểm tra lại do hết user/phiên không khả dụng; Resume để tiếp tục.'
            elif not reached:
                rate_exit_code = 3
                rate_message = 'Đã hết số vòng kiểm tra lại; còn prompt chưa đạt tỷ lệ mục tiêu.'
            else:
                rate_message = 'Hoàn thành; các prompt thuộc ngưỡng chạy lại đã đạt mục tiêu.'

        created_overview = create_overview_image(results, overview_path)
        save_workbook(workbook, excel_path)

        overview_url = ""
        if created_overview and args.upload_overview:
            try:
                overview_url = upload_image_to_imgbb(
                    created_overview,
                    imgbb_api_key,
                    args.upload_timeout,
                    args.link_type,
                )
            except ImgBBAllKeysRateLimitedError:
                raise
            except Exception as error:
                print(f"Không upload được ảnh overview: {type(error).__name__}: {error}")

        print("\nHOÀN THÀNH" if rate_exit_code == 0 else "\n" + rate_message)
        print(f"Excel: {excel_path}")
        if created_overview:
            print(f"Ảnh tổng hợp các ảnh upload lỗi: {created_overview}")
        if overview_url:
            print(f"Link Lightshot ảnh tổng: {overview_url}")
            try:
                overview_path.unlink(missing_ok=True)
            except OSError as cleanup_error:
                print(f"Cảnh báo: không xóa được ảnh tổng đã upload: {cleanup_error}")
        if PROMPT_IMAGE_DIR.exists():
            print(f"Ảnh theo từng prompt: {PROMPT_IMAGE_DIR.resolve()}")
        else:
            print("Ảnh theo từng prompt: Chưa có ảnh chụp được lưu.")
        print(f"Thư mục kết quả: {RUN_OUTPUT_DIR.resolve()}")
        emit_ui_event(
            "run_finished",
            exit_code=rate_exit_code,
            completed=len(results),
            total_searches=len(expanded_jobs),
            excel=str(excel_path),
            image_dir=str(PROMPT_IMAGE_DIR.resolve()),
            output_dir=str(RUN_OUTPUT_DIR.resolve()),
            message=rate_message,
        )
        return rate_exit_code

    except ImgBBAllKeysRateLimitedError as error:
        print("\n" + "=" * 76)
        print("DỪNG TOOL: IMGBB API KEY ĐÃ HẾT RATE LIMIT")
        print(str(error))
        print("=" * 76)
        try:
            save_workbook(workbook, excel_path)
        except Exception:
            pass
        emit_ui_event(
            "run_finished",
            exit_code=2,
            completed=len(results) if "results" in locals() else 0,
            total_searches=len(expanded_jobs) if "expanded_jobs" in locals() else 0,
            excel=str(excel_path) if "excel_path" in locals() else "",
            image_dir=str(PROMPT_IMAGE_DIR.resolve()) if "PROMPT_IMAGE_DIR" in globals() else "",
            output_dir=str(RUN_OUTPUT_DIR.resolve()) if "RUN_OUTPUT_DIR" in globals() else "",
            message="Đã dừng do giới hạn upload (legacy ImgBB quota handler).",
        )
        return 2

    except KeyboardInterrupt:
        print("\nĐã dừng bằng bàn phím. Excel đã lưu các dòng hoàn thành.")
        try:
            save_workbook(workbook, excel_path)
        except Exception:
            pass
        return 130

    except (TimeoutException, WebDriverException, RuntimeError, ValueError) as error:
        print(f"\nLỗi chính: {type(error).__name__}: {error}")
        try:
            save_workbook(workbook, excel_path)
        except Exception:
            pass
        return 1

    finally:
        shutdown_driver(driver)


from .overrides import install
install(sys.modules[__name__])

if __name__ == "__main__":
    raise SystemExit(main())
