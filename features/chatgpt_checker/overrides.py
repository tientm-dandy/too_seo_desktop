"""Robust Lightshot uploader override for Tool SEO.

The old implementation iterated Selenium WebElements while Lightshot was
re-rendering its upload page. That could invalidate an <a> element between
find_elements(), get_attribute() and is_displayed(), raising
StaleElementReferenceException even when the image had already uploaded.

This implementation reads href/value/text snapshots through JavaScript and
returns plain Python strings. It reacquires the file input when it becomes
stale and checks whether upload completed before retrying the file selection.
"""
from __future__ import annotations

import re
import time
from pathlib import Path
from urllib.parse import urlparse, urlunparse

from selenium.common.exceptions import (
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


_LIGHTSHOT_HOSTS = {
    "prnt.sc",
    "www.prnt.sc",
    "prntscr.com",
    "www.prntscr.com",
}
_LIGHTSHOT_TEXT_RE = re.compile(
    r"https?://(?:www\.)?(?:prnt\.sc|prntscr\.com)/[A-Za-z0-9_-]+",
    re.IGNORECASE,
)


def install(engine) -> None:
    """Replace the engine's legacy ImgBB-named upload hook with Lightshot."""
    active: dict[str, object] = {}
    original_process_job = engine.process_job

    def process(driver, *args, **kwargs):
        # process_job is the point where the active Selenium driver is known.
        active["driver"] = driver
        return original_process_job(driver, *args, **kwargs)

    engine.process_job = process

    def snapshot_page(driver) -> dict:
        """Return primitive DOM data only; never return Selenium WebElements."""
        payload = driver.execute_script(
            """
            return {
              hrefs: Array.from(document.querySelectorAll('a[href]'))
                .map(a => String(a.href || a.getAttribute('href') || '')),
              values: Array.from(document.querySelectorAll('input,textarea'))
                .map(el => String(el.value || '')),
              text: document.body ? String(document.body.innerText || '') : '',
              currentUrl: String(location.href || '')
            };
            """
        )
        return payload if isinstance(payload, dict) else {}

    def valid_lightshot_url(raw: str) -> str:
        value = str(raw or "").strip().strip("\"'<>(),; ")
        if not value:
            return ""
        try:
            parsed = urlparse(value)
            host = (parsed.hostname or "").lower().rstrip(".")
            path = (parsed.path or "").strip("/")
            if parsed.scheme.lower() not in {"http", "https"}:
                return ""
            if host not in _LIGHTSHOT_HOSTS or not path:
                return ""
            # Uploaded screenshot IDs are path tokens, not image assets/files.
            token = path.rsplit("/", 1)[-1]
            if not token or "." in token or token.lower() in {
                "gallery", "login", "upload", "privacy", "terms"
            }:
                return ""
            return urlunparse((parsed.scheme.lower(), parsed.netloc.lower(), parsed.path, "", "", ""))
        except Exception:
            return ""

    def extract_lightshot_urls(payload: dict) -> list[str]:
        candidates: list[str] = []
        candidates.extend(str(x or "") for x in payload.get("hrefs", []) or [])
        candidates.extend(str(x or "") for x in payload.get("values", []) or [])
        candidates.append(str(payload.get("currentUrl") or ""))
        body_text = str(payload.get("text") or "")
        candidates.extend(_LIGHTSHOT_TEXT_RE.findall(body_text))

        found: list[str] = []
        seen: set[str] = set()
        for candidate in candidates:
            url = valid_lightshot_url(candidate)
            if url and url not in seen:
                seen.add(url)
                found.append(url)
        return found

    def safe_snapshot(driver) -> dict:
        try:
            return snapshot_page(driver)
        except StaleElementReferenceException:
            # The next poll will read the new DOM tree.
            return {}

    def upload(
        path,
        api_keys=None,
        timeout_seconds=90,
        link_type=None,
        max_attempts=1,
    ) -> str:
        del api_keys, link_type, max_attempts  # Kept for engine API compatibility.

        image_path = Path(path).expanduser().resolve()
        if not image_path.is_file():
            raise FileNotFoundError(f"Không tìm thấy ảnh để upload Lightshot: {image_path}")

        driver = active.get("driver")
        if driver is None:
            raise RuntimeError("Không có phiên Chrome đang hoạt động để upload Lightshot.")

        original_tab = driver.current_window_handle
        upload_tab = None
        timeout = max(30, min(int(timeout_seconds or 90), 180))

        try:
            driver.switch_to.new_window("tab")
            upload_tab = driver.current_window_handle
            driver.get("https://prnt.sc/")

            # Wait for the uploader UI before taking the baseline link snapshot.
            WebDriverWait(driver, 30, poll_frequency=0.4).until(
                lambda d: d.execute_script(
                    "return !!document.querySelector('input[type=file]');"
                )
            )
            before_payload = safe_snapshot(driver)
            previous_urls = set(extract_lightshot_urls(before_payload))

            # Lightshot can re-render the input while the upload UI initializes.
            # Reacquire it on stale references, but first check whether the first
            # send_keys already triggered a successful upload to avoid duplicates.
            sent = False
            last_stale_error = None
            for attempt in range(3):
                try:
                    file_input = WebDriverWait(driver, 20, poll_frequency=0.35).until(
                        lambda d: d.find_element(By.CSS_SELECTOR, "input[type='file']")
                    )
                    file_input.send_keys(str(image_path))
                    sent = True
                    break
                except StaleElementReferenceException as error:
                    last_stale_error = error
                    current_urls = extract_lightshot_urls(safe_snapshot(driver))
                    new_urls = [url for url in current_urls if url not in previous_urls]
                    if new_urls:
                        return new_urls[0]
                    if attempt < 2:
                        time.sleep(0.5 * (attempt + 1))

            if not sent:
                if last_stale_error is not None:
                    raise RuntimeError(
                        "Lightshot liên tục thay DOM khiến ô chọn file bị stale; "
                        "đã thử lấy lại input 3 lần."
                    ) from last_stale_error
                raise RuntimeError("Không thể gửi ảnh vào ô upload của Lightshot.")

            def uploaded(current_driver):
                try:
                    current_payload = snapshot_page(current_driver)
                except StaleElementReferenceException:
                    return False
                current_urls = extract_lightshot_urls(current_payload)
                for url in current_urls:
                    if url not in previous_urls:
                        return url
                return False

            try:
                return WebDriverWait(
                    driver,
                    timeout,
                    poll_frequency=0.5,
                    ignored_exceptions=(StaleElementReferenceException,),
                ).until(uploaded)
            except TimeoutException as error:
                final_payload = safe_snapshot(driver)
                page_title = ""
                try:
                    page_title = str(driver.title or "")
                except WebDriverException:
                    pass
                body_preview = re.sub(
                    r"\s+", " ", str(final_payload.get("text") or "")
                )[:240]
                raise RuntimeError(
                    "Lightshot không trả về URL ảnh sau khi gửi file "
                    f"(timeout {timeout}s; title={page_title!r}; "
                    f"page={final_payload.get('currentUrl', '')!r}; "
                    f"text={body_preview!r})."
                ) from error

        finally:
            # Cleanup must not hide the original upload exception.
            try:
                handles = list(driver.window_handles)
                if upload_tab and upload_tab in handles:
                    driver.switch_to.window(upload_tab)
                    driver.close()
            except WebDriverException:
                pass
            try:
                if original_tab in list(driver.window_handles):
                    driver.switch_to.window(original_tab)
            except WebDriverException:
                pass

    engine.upload_image_to_imgbb = upload
