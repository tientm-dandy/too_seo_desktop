from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
from datetime import datetime, timezone
from pathlib import Path

CACHE_SCHEMA_VERSION = 2
READY_MARKER_NAME = ".tool_seo_cache_ready.json"


def chrome_profile_cache_root() -> Path:
    """Persistent cache root, independent from the installed application folder."""
    local_app_data = os.getenv("LOCALAPPDATA", "").strip()
    if local_app_data:
        base = Path(local_app_data)
    else:
        base = Path.home() / "AppData" / "Local"
    return base / "Tool SEO" / "ChromeProfiles"


def _source_key(source_user_data_dir: Path) -> str:
    try:
        normalized = str(source_user_data_dir.expanduser().resolve())
    except OSError:
        normalized = str(source_user_data_dir.expanduser().absolute())
    # Chrome paths on Windows are case-insensitive.
    return hashlib.sha1(normalized.casefold().encode("utf-8")).hexdigest()[:12]


def _safe_component(value: str) -> str:
    value = re.sub(r'[^A-Za-z0-9._ -]+', "_", str(value).strip())
    value = value.strip(" .") or "Default"
    return value[:80]


def profile_cache_dir(source_user_data_dir: Path, profile_directory: str) -> Path:
    """Return the persistent user-data-dir dedicated to one source Chrome profile."""
    return (
        chrome_profile_cache_root()
        / _source_key(source_user_data_dir)
        / _safe_component(profile_directory)
    )


def ready_marker_path(cache_dir: Path) -> Path:
    return cache_dir / READY_MARKER_NAME


def is_profile_cache_ready(
    source_user_data_dir: Path,
    profile_directory: str,
) -> bool:
    cache_dir = profile_cache_dir(source_user_data_dir, profile_directory)
    marker = ready_marker_path(cache_dir)
    profile_dir = cache_dir / profile_directory
    if not marker.is_file() or not profile_dir.is_dir():
        return False
    try:
        data = json.loads(marker.read_text(encoding="utf-8"))
    except Exception:
        return False
    return (
        int(data.get("schema", 0) or 0) == CACHE_SCHEMA_VERSION
        and str(data.get("profile_directory", "")) == profile_directory
        and str(data.get("source_key", "")) == _source_key(source_user_data_dir)
    )


def mark_profile_cache_ready(
    cache_dir: Path,
    source_user_data_dir: Path,
    profile_directory: str,
    display_name: str = "",
) -> None:
    payload = {
        "schema": CACHE_SCHEMA_VERSION,
        "source_key": _source_key(source_user_data_dir),
        "source_user_data_dir": str(source_user_data_dir),
        "profile_directory": profile_directory,
        "display_name": display_name,
        "created_at": datetime.now(timezone.utc).isoformat(),
    }
    ready_marker_path(cache_dir).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def invalidate_profile_cache(
    source_user_data_dir: Path,
    profile_directory: str,
) -> tuple[bool, Path]:
    """Delete only Tool SEO's cache for one profile; never touch real Chrome data."""
    cache_dir = profile_cache_dir(source_user_data_dir, profile_directory)
    existed = cache_dir.exists()
    if existed:
        shutil.rmtree(cache_dir)
    return existed, cache_dir


def clear_all_chrome_profile_cache() -> tuple[bool, Path]:
    """Delete all persistent Chrome profile caches created by Tool SEO."""
    root = chrome_profile_cache_root()
    existed = root.exists()
    if existed:
        shutil.rmtree(root)
    return existed, root


def directory_size_bytes(path: Path) -> int:
    total = 0
    if not path.exists():
        return 0
    for root, _dirs, files in os.walk(path):
        root_path = Path(root)
        for name in files:
            try:
                total += (root_path / name).stat().st_size
            except OSError:
                pass
    return total


def format_size(size_bytes: int) -> str:
    size = float(max(0, size_bytes))
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if size < 1024.0 or unit == "TB":
            if unit == "B":
                return f"{int(size)} {unit}"
            return f"{size:.1f} {unit}"
        size /= 1024.0
    return f"{size:.1f} TB"


def cleanup_chrome_runtime_artifacts(cache_dir: Path) -> None:
    """Remove stale per-run lock files that may survive an abnormal Chrome exit."""
    for name in (
        "SingletonCookie",
        "SingletonLock",
        "SingletonSocket",
        "DevToolsActivePort",
        "lockfile",
    ):
        path = cache_dir / name
        try:
            if path.is_dir() and not path.is_symlink():
                shutil.rmtree(path, ignore_errors=True)
            else:
                path.unlink(missing_ok=True)
        except OSError:
            # If another Chrome really owns the cache, WebDriver will report it.
            pass
