"""Dedicated persistent Selenium Chrome AI profiles, deliberately NOT user's normal Chrome data.

Each AI user owns a *user-data-dir* (Chrome profile root). One WebDriver is allowed to
hold that directory at a time. We do not clone, copy credentials, or use incognito.
"""
from __future__ import annotations

import contextlib
import os
import re
from dataclasses import dataclass
from pathlib import Path

MAX_USERS = 10


@dataclass(frozen=True)
class AIProfile:
    number: int
    path: Path

    @property
    def name(self) -> str:
        return f"AI User {self.number:02d}"


def default_profile_root() -> Path:
    local = os.environ.get("LOCALAPPDATA", "").strip()
    return (Path(local) if local else Path.home() / "AppData" / "Local") / "ToolSEO" / "AI_Profiles"


def get_profile(root: Path, number: int) -> AIProfile:
    if not (1 <= number <= MAX_USERS):
        raise ValueError("AI User phải từ 1 tới 10")
    return AIProfile(number, Path(root).expanduser().resolve() / f"User_{number:02d}")


def parse_profiles(raw: str) -> list[int]:
    numbers = [int(value.strip()) for value in raw.split(",") if value.strip()]
    if not numbers or len(set(numbers)) != len(numbers) or any(not 1 <= n <= MAX_USERS for n in numbers):
        raise ValueError("Chọn 1–10 AI User, không được trùng")
    return numbers


@contextlib.contextmanager
def profile_lock(profile: AIProfile):
    """Cross-process OS lock. Lock is released after a process crashes.

    This only protects Tool SEO invocations; Chrome itself owns its SingletonLock.
    """
    profile.path.mkdir(parents=True, exist_ok=True)
    lock_path = profile.path.parent / (profile.path.name + ".toolseo-lock")
    with lock_path.open("a+b") as file:
        file.seek(0)
        if os.fstat(file.fileno()).st_size == 0:
            file.write(b"0")
            file.flush()
        file.seek(0)
        if os.name == "nt":
            import msvcrt
            try:
                msvcrt.locking(file.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as error:
                raise RuntimeError(f"{profile.name} đang được một tiến trình khác sử dụng") from error
            try:
                yield
            finally:
                file.seek(0)
                msvcrt.locking(file.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            try:
                fcntl.flock(file, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError as error:
                raise RuntimeError(f"{profile.name} đang được một tiến trình khác sử dụng") from error
            try:
                yield
            finally:
                fcntl.flock(file, fcntl.LOCK_UN)


def make_driver(profile: AIProfile, *, headless: bool = False, preserve_automation_indicator: bool = False):
    """One visible browser, one persistent profile. ChromeDriver managed by Selenium."""
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options

    if headless:
        raise ValueError("Login/capture yêu cầu cửa sổ Chrome thật; headless bị tắt")
    profile.path.mkdir(parents=True, exist_ok=True)
    opts = Options()
    opts.page_load_strategy = "eager"
    opts.add_experimental_option("detach", True)
    opts.add_argument(f"--user-data-dir={profile.path}")
    opts.add_argument("--profile-directory=Default")
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-background-timer-throttling")
    opts.add_argument("--disable-backgrounding-occluded-windows")
    opts.add_argument("--no-first-run")
    # Suppress ChromeDriver's automation-control infobar at browser startup.
    # This does NOT affect the selected profile, manual login, or WebDriver APIs.
    if not preserve_automation_indicator:
        opts.add_experimental_option("excludeSwitches", ["enable-logging", "enable-automation"])
    try:
        driver = webdriver.Chrome(options=opts)
    except Exception as error:
        raise RuntimeError(
            f"Không thể mở {profile.name} tại {profile.path}. "
            "Hãy đóng các cửa sổ Chrome đang dùng AI User này rồi thử lại. "
            f"Lỗi gốc: {type(error).__name__}: {error}"
        ) from error
    try:
        # ChromeDriver's userDataDir points to user-data-dir, NOT the nested Default.
        actual = (driver.capabilities.get("chrome") or {}).get("userDataDir")
        if actual and os.path.normcase(os.path.abspath(actual)) != os.path.normcase(os.path.abspath(profile.path)):
            raise RuntimeError(f"Chrome mở sai profile: {actual} khác {profile.path}")
        # Bound the HTTP command itself too: script/page limits do not cover
        # an unresponsive ChromeDriver during switch/close.
        driver.command_executor._client_config.timeout = 75
        driver.set_page_load_timeout(60)
        driver.set_script_timeout(15)
        return driver
    except Exception:
        driver.quit()
        raise


def group_jobs_round_robin(jobs: list, profile_numbers: list[int], batch_size: int):
    """Legacy round-robin helper (not used by Gemini/Grok run_checks)."""
    if not 1 <= batch_size <= 10:
        raise ValueError("Số tab phải từ 1 tới 10")
    if not profile_numbers:
        raise ValueError("Chưa chọn AI User")
    return [(profile_numbers[(i // batch_size) % len(profile_numbers)], jobs[i:i+batch_size])
            for i in range(0, len(jobs), batch_size)]


def provider_batches(jobs, profile_numbers, batch_size):
    """Legacy provider-batch helper; active scheduler uses quota-triggered failover."""
    if not 1 <= batch_size <= 10 or not profile_numbers:
        raise ValueError('Chọn 1–10 tab và ít nhất một AI User')
    batch_index = 0
    for provider in ('gemini', 'grok'):
        selected = [job for job in jobs if job.provider == provider]
        for offset in range(0, len(selected), batch_size):
            yield profile_numbers[batch_index % len(profile_numbers)], selected[offset:offset+batch_size]
            batch_index += 1
