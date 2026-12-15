"""Tải ảnh có điều tiết tốc độ, chấp hành Retry-After và cache bền vững.

Không dùng proxy, tài khoản xoay vòng hay kỹ thuật vượt hạn mức dịch vụ.
"""
from __future__ import annotations

import email.utils
import hashlib
import io
import os
import tempfile
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse

import requests
from PIL import Image
from requests.adapters import HTTPAdapter

MAX_IMAGE_BYTES = 20 * 1024 * 1024
CACHE_AGE_DAYS = 30


class StopRequested(RuntimeError):
    pass


class RateLimitReceived(RuntimeError):
    def __init__(self, url: str, wait_seconds: float, strikes: int):
        self.url = url
        self.wait_seconds = wait_seconds
        self.strikes = strikes
        super().__init__(
            f"HTTP 429/503 (rate limit): {url}; chờ tối thiểu "
            f"{wait_seconds:.0f}s; lần giới hạn liên tiếp {strikes}"
        )


class RateLimitPaused(RuntimeError):
    pass


class AccessDenied(RuntimeError):
    pass


def parse_retry_after(raw: str | None) -> float | None:
    if not raw:
        return None
    try:
        return max(0.0, float(raw.strip()))
    except (ValueError, AttributeError):
        pass
    try:
        dt = email.utils.parsedate_to_datetime(raw)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return max(0.0, (dt - datetime.now(timezone.utc)).total_seconds())
    except (ValueError, TypeError, OverflowError):
        return None


def host_group(url: str) -> str:
    host = (urlparse(url).hostname or "").lower()
    if host == "ibb.co" or host.endswith(".ibb.co"):
        return "ibb"
    if host in {"prnt.sc", "www.prnt.sc", "img.lightshot.app", "image.prntscr.com"}:
        return "prnt"
    return host


class RequestGovernor:
    """Điều tiết tập trung giữa các thread theo từng nhà cung cấp ảnh."""
    def __init__(self, min_interval: float = 1.0, should_stop=None):
        self.min_interval = max(0.0, float(min_interval))
        self.should_stop = should_stop or (lambda: False)
        self._lock = threading.Lock()
        self._next_request = {}
        self._cooldown_until = {}
        self._strikes = {}
        self._transient_image_failures = {}
        self._paused_reason = ""

    def pause(self, reason: str):
        with self._lock:
            self._paused_reason = str(reason)

    def _check_pause(self):
        with self._lock:
            reason = self._paused_reason
        if reason:
            raise RateLimitPaused(reason)

    def sleep(self, delay: float):
        until = time.monotonic() + max(0.0, float(delay))
        while True:
            self._check_pause()
            if self.should_stop():
                raise StopRequested("Đã nhận yêu cầu dừng; lưu kết quả các job đã hoàn tất.")
            remaining = until - time.monotonic()
            if remaining <= 0:
                return
            time.sleep(min(0.4, remaining))

    def before_request(self, url: str):
        group = host_group(url)
        while True:
            self._check_pause()
            with self._lock:
                now = time.monotonic()
                ready = max(now, self._next_request.get(group, now),
                            self._cooldown_until.get(group, now))
                self._next_request[group] = ready + self.min_interval
            self.sleep(ready - now)
            self._check_pause()
            with self._lock:
                new_cooldown = self._cooldown_until.get(group, 0.0)
            if time.monotonic() >= new_cooldown:
                return
            # Có 429 mới trong lúc chờ: đặt lại lượt sau cooldown mới,
            # tránh mọi thread bắn đồng loạt ngay khi hết thời gian giới hạn.


    def rate_limited(self, url: str, retry_after: float | None) -> tuple[float, int]:
        group = host_group(url)
        with self._lock:
            strikes = self._strikes.get(group, 0) + 1
            self._strikes[group] = strikes
            # Khi máy chủ không gửi Retry-After, dùng cooldown tăng dần.
            delay = max(0.0, float(retry_after)) if retry_after is not None else min(300.0, 30.0 * (2 ** (strikes - 1)))
            self._cooldown_until[group] = max(self._cooldown_until.get(group, 0.0), time.monotonic() + delay)
            return delay, strikes

    def successful_request(self, url: str):
        group = host_group(url)
        with self._lock:
            self._strikes.pop(group, None)

    def image_success(self, url: str):
        group = host_group(url)
        with self._lock:
            self._transient_image_failures.pop(group, None)

    def image_transient_failure(self, url: str, threshold: int = 4):
        """Tạm dừng khi nhiều ảnh liên tục lỗi mạng, tránh spam 1000 lượt.

        Chỉ áp dụng với lỗi sau retry như timeout/kết nối/5xx; không áp dụng 404.
        """
        group = host_group(url)
        with self._lock:
            count = self._transient_image_failures.get(group, 0) + 1
            self._transient_image_failures[group] = count
            if count >= threshold:
                self._paused_reason = (
                    f"{count} ảnh liên tiếp lỗi mạng/máy chủ tại {group}; "
                    "tạm dừng để kiểm tra kết nối và tiếp tục qua Resume."
                )
                raise RateLimitPaused(self._paused_reason)


class PacedSession(requests.Session):
    def __init__(self, governor: RequestGovernor, headers: dict):
        super().__init__()
        self.governor = governor
        self.headers.update(headers)
        # Retry chỉ xử lý tại tầng download_image_bytes để không nhân số request.
        adapter = HTTPAdapter(max_retries=0, pool_connections=2, pool_maxsize=2)
        self.mount("http://", adapter)
        self.mount("https://", adapter)

    def request(self, method, url, **kwargs):
        self.governor.before_request(url)
        response = super().request(method, url, **kwargs)
        status = response.status_code
        if status == 429 or (status == 503 and response.headers.get("Retry-After")):
            seconds, strikes = self.governor.rate_limited(url, parse_retry_after(response.headers.get("Retry-After")))
            response.close()
            raise RateLimitReceived(url, seconds, strikes)
        if status in (401, 403):
            response.close()
            raise AccessDenied(f"HTTP {status} từ {url}. Máy chủ từ chối truy cập; không tự động thử vượt chặn.")
        if status < 400:
            self.governor.successful_request(url)
        return response


def verified_image(raw: bytes) -> bool:
    try:
        with Image.open(io.BytesIO(raw)) as picture:
            picture.verify()
        return True
    except Exception:
        return False


class ImageDiskCache:
    """Cache ảnh tạm, giới hạn dung lượng; chỉ xóa tệp do module tạo.

    Được giữ lại nếu công việc bị lỗi / tạm dừng để Resume; xóa khi tất cả
    DOCX đã hoàn tất và người dùng bật tùy chọn tự dọn.
    """
    def __init__(self, folder: str | Path, max_age_days: int = CACHE_AGE_DAYS,
                 max_cache_mb: int = 1024):
        self.folder = Path(folder)
        self.max_age_seconds = max(0, max_age_days) * 86400
        self.max_bytes = max(1, int(max_cache_mb)) * 1024 * 1024
        self._lock = threading.RLock()
        self._size_estimate: int | None = None

    def _prune_by_size(self):
        """Giữ giới hạn dung lượng; tệp lâu không sử dụng được xóa trước."""
        files = []
        total = 0
        for path in self.folder.glob("*.img"):
            try:
                stat = path.stat()
            except OSError:
                continue
            total += stat.st_size
            files.append((stat.st_mtime, path, stat.st_size))
        self._size_estimate = total
        if total <= self.max_bytes:
            return
        for _, path, size in sorted(files):
            try:
                path.unlink()
                total -= size
            except OSError:
                pass
            if total <= self.max_bytes:
                break
        self._size_estimate = total

    def clear(self) -> tuple[int, int]:
        """Chỉ dọn ảnh .img và file ghi tạm của module; bảo vệ dữ liệu khác."""
        count, total = 0, 0
        with self._lock:
            if not self.folder.is_dir():
                return (0, 0)
            for pattern in ("*.img", ".faq_*.tmp"):
                for path in self.folder.glob(pattern):
                    if not path.is_file() or path.is_symlink():
                        continue
                    try:
                        size = path.stat().st_size
                        path.unlink()
                        count += 1
                        total += size
                    except OSError:
                        continue
            try:
                self.folder.rmdir()  # chỉ xóa thư mục nếu không có dữ liệu khác
            except OSError:
                pass
            self._size_estimate = 0
        return count, total

    def path_for(self, page_url: str) -> Path:
        digest = hashlib.sha256(page_url.encode("utf-8")).hexdigest()
        return self.folder / f"{digest}.img"

    def get(self, page_url: str) -> bytes | None:
        path = self.path_for(page_url)
        try:
            stat = path.stat()
            if stat.st_size > MAX_IMAGE_BYTES or stat.st_size == 0:
                return None
            if time.time() - stat.st_mtime > self.max_age_seconds:
                return None
            raw = path.read_bytes()
            if verified_image(raw):
                return raw
        except OSError:
            return None
        # Dữ liệu cache hỏng: tải lại từ nguồn (không xóa file Word gốc).
        try:
            path.unlink(missing_ok=True)
        except OSError:
            pass
        return None

    def put(self, page_url: str, raw: bytes):
        if not raw or len(raw) > MAX_IMAGE_BYTES or not verified_image(raw):
            raise ValueError("Không ghi cache vì dữ liệu không phải ảnh hợp lệ")
        with self._lock:
            self.folder.mkdir(parents=True, exist_ok=True)
            target = self.path_for(page_url)
            if self._size_estimate is None:
                self._size_estimate = sum(p.stat().st_size for p in self.folder.glob("*.img") if p.is_file())
            try:
                old_size = target.stat().st_size
            except OSError:
                old_size = 0
            temp_path = None
            try:
                with tempfile.NamedTemporaryFile(dir=self.folder, prefix=".faq_", suffix=".tmp", delete=False) as temp:
                    temp.write(raw)
                    temp_path = Path(temp.name)
                os.replace(temp_path, target)
                self._size_estimate += len(raw) - old_size
                if self._size_estimate > self.max_bytes:
                    self._prune_by_size()
            finally:
                if temp_path is not None:
                    temp_path.unlink(missing_ok=True)


def read_image_limited(session: requests.Session, url: str, referer: str) -> bytes:
    with session.get(url, timeout=(10, 50), stream=True, headers={"Referer": referer}) as response:
        response.raise_for_status()
        mime = response.headers.get("Content-Type", "").lower()
        if mime and "image" not in mime:
            raise RuntimeError(f"Máy chủ trả về {mime} thay vì ảnh")
        try:
            expected_size = int(response.headers.get("Content-Length", "0"))
        except (TypeError, ValueError):
            expected_size = 0
        if expected_size > MAX_IMAGE_BYTES:
            raise RuntimeError("Ảnh vượt giới hạn dung lượng 20 MB")
        body = bytearray()
        for chunk in response.iter_content(chunk_size=64 * 1024):
            if chunk:
                body.extend(chunk)
                if len(body) > MAX_IMAGE_BYTES:
                    raise RuntimeError("Ảnh vượt giới hạn dung lượng 20 MB")
        raw = bytes(body)
    if not verified_image(raw):
        raise RuntimeError("Nội dung tải về không phải ảnh hợp lệ")
    return raw
