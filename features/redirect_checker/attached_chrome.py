"""UI-only controller for an already-running, signed-in Chrome window on Windows.

No ChromeDriver, remote debugging, cookie reads/copies, or authentication bypass.
Never operate on a window that fails the Profile Path preflight.

LRT collection uses Chrome's configured keyboard shortcut for the ACTION popup
and plain-text Ctrl+A/Ctrl+C. If the extension doesn't expose a complete trace
via clipboard, fail closed rather than invent 301 evidence.
"""
from __future__ import annotations

import ctypes
import os
import re
import sys
import time
from dataclasses import dataclass
from urllib.parse import urlsplit, urlunsplit


class AttachedChromeError(RuntimeError):
    pass


@dataclass(frozen=True)
class TraceHop:
    url: str
    status: str
    redirect_to: str = ""


def windows_chrome() -> list[tuple[int, str]]:
    """Return top-level regular Chrome windows; HWND must be selected explicitly."""
    if sys.platform != 'win32':
        return []
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    windows: list[tuple[int, str]] = []
    enum_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    user32.EnumWindows.argtypes = (enum_type, wintypes.LPARAM)
    user32.EnumWindows.restype = wintypes.BOOL
    user32.IsWindowVisible.argtypes = (wintypes.HWND,)
    user32.IsWindowVisible.restype = wintypes.BOOL
    user32.GetWindowTextW.argtypes = (wintypes.HWND, wintypes.LPWSTR, ctypes.c_int)
    user32.GetWindowTextW.restype = ctypes.c_int
    user32.GetClassNameW.argtypes = (wintypes.HWND, wintypes.LPWSTR, ctypes.c_int)
    user32.GetClassNameW.restype = ctypes.c_int

    def callback(hwnd, _):
        if not user32.IsWindowVisible(hwnd):
            return True
        title = ctypes.create_unicode_buffer(1024)
        kind = ctypes.create_unicode_buffer(128)
        user32.GetWindowTextW(hwnd, title, len(title))
        user32.GetClassNameW(hwnd, kind, len(kind))
        if kind.value == 'Chrome_WidgetWin_1' and title.value.strip():
            windows.append((int(hwnd), title.value.strip()))
        return True

    user32.EnumWindows(enum_type(callback), 0)
    return windows


def normalize_hotkey(raw: str) -> tuple[str, ...]:
    aliases = {'control': 'ctrl', 'ctl': 'ctrl', 'option': 'alt', 'windows': 'win'}
    pieces = [aliases.get(x.strip().lower(), x.strip().lower()) for x in str(raw).split('+')]
    if str(raw).strip().lower() in {'click', 'toolbar', 'click-icon'}:
        return ('click',)
    if len(pieces) < 2 or len(set(pieces)) != len(pieces):
        raise ValueError('Phím tắt LRT phải dạng Ctrl+Shift+Y (đặt trong chrome://extensions/shortcuts).')
    if any(x not in {'ctrl', 'shift', 'alt', 'win'} for x in pieces[:-1]):
        raise ValueError('Phím tắt LRT không hợp lệ.')
    if len(pieces[-1]) != 1 or not re.fullmatch(r'[a-z0-9]', pieces[-1]):
        raise ValueError('Phím cuối phải là một ký tự a-z hoặc 0-9.')
    return tuple(pieces)


def _url_key(raw: str, *, scheme_required: bool = False) -> str:
    """URL identity ignoring fragment, preserving path/query and no lossy query decode.

    The LRT on-screen text may omit scheme; for *matching* only, permit that.
    This does not attest to HTTP vs HTTPS on the initial hop.
    """
    value = str(raw or '').strip().strip('<>\"\'')
    if not re.match(r'^https?://', value, re.I):
        if scheme_required:
            return ''
        value = 'https://' + value.lstrip('/')
    try:
        p = urlsplit(value)
        if not p.hostname:
            return ''
        host = p.hostname.lower()
        if p.port and p.port not in (80, 443):
            host += ':' + str(p.port)
        return urlunsplit(((p.scheme.lower() if scheme_required else 'https'), host,
                          p.path.rstrip('/') or '/', p.query, ''))
    except ValueError:
        return ''


def parse_lrt_popup_text(text: str) -> list[TraceHop]:
    """Conservatively recognize visible LRT hop headings in copied popup text.

    Hop heading structure sampled from LRT HTML:
      host/path\n...\n301\n301 redirect to:\nhttps://host/target
    and last hop:
      host/target\n...\n200
    Never parse HTTP header numbers, SEO scores, or content outside headings.
    """
    lines = [line.strip() for line in str(text or '').splitlines() if line.strip()]
    result: list[TraceHop] = []
    for idx in range(len(lines) - 2):
        candidate = lines[idx]
        if not _url_key(candidate):
            continue
        if lines[idx + 1] not in {'...', '…'}:
            continue
        status = lines[idx + 2]
        if not re.fullmatch(r'[1-5]\d{2}', status):
            continue
        target = ''
        if status.startswith('3'):
            # LRT puts explicit redirect target after a 'redirect to:' label.
            for pos in range(idx + 3, min(len(lines), idx + 8)):
                if 'redirect to:' in lines[pos].lower():
                    if pos + 1 < len(lines) and _url_key(lines[pos + 1]):
                        target = lines[pos + 1]
                    break
        result.append(TraceHop(candidate, status, target))
    # Don't quietly deduplicate hops: duplicate heading may indicate stale copy.
    return result


def validate_lrt_trace(old_url: str, hops: list[TraceHop], final_url: str) -> list[str]:
    """Fail closed on missing or inconsistent evidence."""
    errors = []
    if not hops:
        return ['Không đọc được Hop 1/HTTP status từ clipboard LRT.']
    if _url_key(hops[0].url) != _url_key(old_url):
        errors.append('Hop 1 của LRT không khớp URL cũ của STT hiện tại.')
    if not _url_key(final_url):
        errors.append('Không đọc được Final URL từ thanh địa chỉ Chrome.')
    if _url_key(hops[-1].url) != _url_key(final_url):
        errors.append('URL hop cuối LRT không trùng Final URL Chrome.')
    for i, hop in enumerate(hops[:-1]):
        if hop.status not in {'301', '302', '303', '307', '308'}:
            errors.append(f'Hop {i+1} không phải HTTP redirect nhưng còn hop tiếp theo.')
        if not hop.redirect_to:
            errors.append(f'LRT thiếu Redirect To của Hop {i+1}.')
        elif _url_key(hop.redirect_to) != _url_key(hops[i+1].url):
            errors.append(f'URL Redirect To ở Hop {i+1} không khớp Hop {i+2}.')
    return errors


@dataclass(frozen=True)
class AccessibleItem:
    """Visible UIA leaf/near-leaf record from the *LRT popup region*."""
    name: str
    x: int
    y: int
    width: int = 0
    height: int = 0


def _bare_url_name(raw: str) -> str:
    """Conservative URL extraction for a standalone accessibility heading/link."""
    value = str(raw or '').strip().strip('🔒🔓«»‹›\t ')
    if value.startswith(('https://', 'http://', 'www.')) and _url_key(value):
        return value
    # UIA may prefix a link with its role; never extract URL from arbitrary
    # explanatory text (SEO scores / previous redirect cards).
    for prefix in ('Link: ', 'link: ', 'URL: ', 'url: '):
        if value.startswith(prefix) and _url_key(value[len(prefix):]):
            return value[len(prefix):]
    return ''


def parse_lrt_accessibility_items(items: list[AccessibleItem]) -> list[TraceHop]:
    """Group visible LRT cards by their status badges and screen positions.

    Status badges are exact 3-digit UIA names, and each badge must have a URL
    heading above it within the preceding 125 screen pixels. A redirect target
    must be a distinct URL item *below* that status badge, before the next card.
    This is deliberately strict: unsupported layouts produce no verified trace.
    """
    items = sorted(items, key=lambda a: (a.y, a.x))
    badges = [node for node in items if re.fullmatch(r'[1-5]\d{2}', node.name.strip())]
    if not badges:
        return []
    result = []
    for idx, badge in enumerate(badges):
        previous_y = badges[idx - 1].y if idx else -10_000
        headings = [node for node in items if previous_y < node.y < badge.y
                    and badge.y - node.y < 125 and _bare_url_name(node.name)]
        if not headings:
            return []
        heading = max(headings, key=lambda n: n.y)
        source = _bare_url_name(heading.name)
        redirect_to = ''
        if badge.name.strip() in {'301','302','303','307','308'}:
            next_y = badges[idx + 1].y if idx + 1 < len(badges) else 10**9
            markers = [node for node in items
                       if badge.y - 25 <= node.y <= badge.y + 50
                       and 'redirect to:' in node.name.lower()]
            # An isolated following-card heading is *not* proof of Redirect To.
            # Require LRT's explicit redirect-to label before extracting link.
            if markers:
                marker_y = min(node.y for node in markers)
                candidates = [node for node in items
                              if marker_y <= node.y < min(next_y - 18, badge.y + 95)
                              and _bare_url_name(node.name)
                              and _url_key(_bare_url_name(node.name)) != _url_key(source)]
                if candidates:
                    redirect_to = _bare_url_name(min(candidates, key=lambda n: n.y).name)
        result.append(TraceHop(source, badge.name.strip(), redirect_to))
    return result


def source_chain(old_url: str, hops: list[TraceHop]) -> tuple[list[TraceHop], list[str]]:
    """An upstream Google/META hop may precede the actual source URL.

    Return the suffix starting exactly at the requested old URL; never search
    for a similar slug and never claim a successful result if missing/ambiguous.
    """
    matches = [i for i, hop in enumerate(hops) if _url_key(hop.url) == _url_key(old_url)]
    if len(matches) != 1:
        return hops, ['URL cũ không xuất hiện duy nhất trong các hop LRT.']
    return hops[matches[0]:], []


class ChromeUI:
    """Foreground keyboard-only client, one explicitly chosen existing Chrome HWND."""

    def __init__(self, hwnd: int, expected_profile_path: str, hotkey: str,
                 *, copy_wait: float = 0.65, navigate_wait: float = 3.5):
        if sys.platform != 'win32':
            raise AttachedChromeError('Chế độ Chrome MB đang mở chỉ hỗ trợ Windows.')
        import pyautogui
        import pyperclip
        self.pg = pyautogui
        self.clip = pyperclip
        self.hwnd = int(hwnd)
        self.expected_profile_path = os.path.normcase(os.path.normpath(expected_profile_path))
        self.hotkey = normalize_hotkey(hotkey)
        self.copy_wait = max(0.2, float(copy_wait))
        self.navigate_wait = max(1.0, float(navigate_wait))
        self.user32 = ctypes.windll.user32
        from ctypes import wintypes
        self.user32.ShowWindow.argtypes = (wintypes.HWND, ctypes.c_int)
        self.user32.SetForegroundWindow.argtypes = (wintypes.HWND,)
        self.user32.GetForegroundWindow.restype = wintypes.HWND
        self.pg.FAILSAFE = True
        self.pg.PAUSE = 0.14
        self.active_tab_count = 0
        self.temp_hwnd = 0
        self.original_hwnd = self.hwnd
        self.original_clipboard = None

    def _require_target(self):
        if self.hwnd not in {hwnd for hwnd, _ in windows_chrome()}:
            raise AttachedChromeError('Cửa sổ Chrome MB đã đóng hoặc không còn tìm thấy.')
        self.user32.ShowWindow(self.hwnd, 9)
        self.user32.SetForegroundWindow(self.hwnd)
        time.sleep(0.2)
        if self.user32.GetForegroundWindow() != self.hwnd:
            raise AttachedChromeError('Không lấy được quyền điều khiển cửa sổ Chrome MB. Hãy đặt Chrome ở phía trước.')

    def _copy_selected(self) -> str:
        marker = f'__TOOLSEO_COPY_{time.time_ns()}__'
        self.clip.copy(marker)
        self.pg.hotkey('ctrl', 'a')
        time.sleep(.15)
        self.pg.hotkey('ctrl', 'c')
        deadline = time.monotonic() + max(1.7, self.copy_wait)
        while time.monotonic() < deadline:
            value = self.clip.paste()
            if value != marker:
                return str(value)
            time.sleep(.10)
        return ''

    def _navigate(self, url: str):
        self._require_target()
        self.pg.hotkey('ctrl', 'l')
        self.clip.copy(url)
        self.pg.hotkey('ctrl', 'v')
        self.pg.press('enter')

    def _address(self) -> str:
        self._require_target()
        self.pg.hotkey('ctrl', 'l')
        value = self._copy_selected().strip()
        self.pg.press('esc')
        return value

    def verify_profile(self):
        self.original_clipboard = self.clip.paste()
        self._require_target()
        self.pg.hotkey('ctrl', 't')
        try:
            self._navigate('chrome://version/')
            time.sleep(1.3)
            text = self._copy_selected()
            # Page exposes Profile Path even when UI language differs.
            paths = re.findall(r'[A-Za-z]:\\[^\r\n\t]+?\\(?:Profile \d+|Default)(?=\s|$)', text, re.I)
            if not paths:
                raise AttachedChromeError('Không đọc được Profile Path trong chrome://version. Không thể xác minh Chrome MB.')
            actual = [os.path.normcase(os.path.normpath(path.strip())) for path in paths]
            if self.expected_profile_path not in actual:
                raise AttachedChromeError('Cửa sổ đang chọn không phải Chrome profile MB cần dùng. '\
                                         'Đã từ chối thao tác để tránh mở URL ở nhầm profile.')
        finally:
            self.pg.hotkey('ctrl', 'w')
        return True

    def _create_owned_window(self):
        """Never close/navigate the user's existing tabs: open one new Chrome window."""
        if self.temp_hwnd:
            return
        self._require_target()
        before = {hwnd for hwnd, _ in windows_chrome()}
        self.pg.hotkey('ctrl', 'n')
        found = []
        deadline = time.monotonic() + 6
        while time.monotonic() < deadline:
            found = [hwnd for hwnd, _ in windows_chrome() if hwnd not in before]
            if len(found) == 1:
                break
            time.sleep(.2)
        if len(found) != 1:
            raise AttachedChromeError('Chrome không mở được cửa sổ tạm riêng. Đã dừng để bảo vệ các tab của bạn.')
        self.temp_hwnd = found[0]
        self.hwnd = self.temp_hwnd
        self.active_tab_count = 1  # Chrome Ctrl+N creates one blank tab.
        self._require_target()

    def open_batch(self, urls: list[str]):
        if not urls:
            return
        self._create_owned_window()
        self._require_target()
        self.pg.hotkey('ctrl', '1')  # first tab in tool-owned window
        for i, url in enumerate(urls):
            if i:
                if i >= self.active_tab_count:
                    self.pg.hotkey('ctrl', 't')
                    self.active_tab_count += 1
                else:
                    self.pg.hotkey('ctrl', 'tab')
            self._navigate(url)
            time.sleep(.25)
        # Current foreground is last tab in group, ready for reverse LRT reads.
        time.sleep(self.navigate_wait)

    def _click_lrt_toolbar_icon(self):
        """Invoke the pinned LRT button by its accessibility name, not pixels.

        Never click the first icon or a hard-coded x/y: screen scaling and other
        installed extensions make those dangerous. Require an unambiguous match.
        """
        try:
            from pywinauto import Desktop
            window = Desktop(backend='uia').window(handle=self.hwnd)
            buttons = []
            for control in window.descendants():
                label = str(control.element_info.name or '').strip()
                kind = str(control.element_info.control_type or '')
                if 'link redirect trace' in label.lower() and kind in ('Button','SplitButton'):
                    buttons.append(control)
            if len(buttons) != 1:
                raise AttachedChromeError(
                    f'Không xác định được duy nhất biểu tượng LRT trên thanh Chrome ({len(buttons)} nút). '
                    'Hãy ghim LRT và bảo đảm Chrome MB đang ở phía trước.'
                )
            buttons[0].click_input()
        except AttachedChromeError:
            raise
        except Exception as exc:
            raise AttachedChromeError('Không bấm được biểu tượng LRT qua Windows UI Automation: '
                                      + str(exc)) from exc

    def _read_accessibility_popup(self) -> list[TraceHop]:
        """Read only visible UIA records located near the toolbar popup.

        It is NOT a guaranteed parser for all LRT versions or Windows setups.
        Missing/ambiguous cards fail closed and require human verification.
        """
        try:
            from pywinauto import Desktop
            desktop = Desktop(backend='uia')
            win = desktop.window(handle=self.hwnd)
            rect = win.rectangle()
            # Popup under pinned toolbar action, top-right of Chrome window.
            left = max(rect.left, rect.right - 900)
            top = rect.top + 55
            right = rect.right - 8
            bottom = min(rect.bottom, rect.top + 830)
            found = []
            candidates = [win]
            # Chrome popup may be represented by its own top-level widget.
            for child in desktop.windows():
                try:
                    box = child.rectangle()
                    kind = child.element_info.class_name or ''
                    if ('Chrome_WidgetWin' in kind and child.handle != self.hwnd
                            and box.left > left and box.top < bottom
                            and box.right <= rect.right + 35):
                        candidates.append(child)
                except Exception:
                    continue
            for root in candidates:
                for item in root.descendants():
                    try:
                        box = item.rectangle()
                        if (box.width() <= 0 or box.height() <= 0 or
                                box.left < left or box.right > right or
                                box.top < top or box.top > bottom):
                            continue
                        name = str(item.element_info.name or '').strip()
                        if name and len(name) < 1800:
                            found.append(AccessibleItem(name, box.left, box.top,
                                                        box.width(), box.height()))
                    except Exception:
                        continue
            # Require the visible LRT popup heading, not merely its toolbar
            # button. Never use a page's own URL/status-like accessibility text.
            if not any('link redirect trace' in n.name.lower() and n.y > rect.top + 60
                       for n in found):
                return []
            # Remove duplicates from parent/child controls with identical
            # label and bounding rectangle.
            found = list({(n.name,n.x,n.y,n.width,n.height): n for n in found}.values())
            return parse_lrt_accessibility_items(found)
        except Exception:
            return []

    def read_tab(self, url: str) -> tuple[str, list[TraceHop], list[str]]:
        self._require_target()
        self.pg.press('esc')
        if self.hotkey == ('click',):
            self._click_lrt_toolbar_icon()
        else:
            self.pg.hotkey(*self.hotkey)
        time.sleep(self.copy_wait)
        # First read through accessibility tree: popup content need not support
        # Ctrl+A/Ctrl+C, which in many LRT builds only selects the webpage.
        hops = self._read_accessibility_popup()
        if not hops:
            copied = self._copy_selected()
            hops = parse_lrt_popup_text(copied)
        self.pg.press('esc')
        time.sleep(.18)
        address = self._address()
        hops, source_errors = source_chain(url, hops)
        warnings = source_errors + validate_lrt_trace(url, hops, address)
        return address, hops, list(dict.fromkeys(warnings))

    def previous_tab(self):
        self._require_target()
        self.pg.hotkey('ctrl', 'shift', 'tab')
        time.sleep(.12)

    def close_batch(self):
        # Tabs are re-used in our dedicated temporary Chrome window. The main
        # Chrome MB window and its tabs are never closed or replaced.
        pass

    def finish(self):
        if self.temp_hwnd:
            try:
                self.hwnd = self.temp_hwnd
                self._require_target()
                self.pg.hotkey('alt', 'f4')
            finally:
                self.temp_hwnd = 0
                self.hwnd = self.original_hwnd
        self.restore_clipboard()

    def restore_clipboard(self):
        if self.original_clipboard is not None:
            try:
                self.clip.copy(self.original_clipboard)
            except Exception:
                pass
