"""Install a frozen Windows one-file app into a persistent per-user location.

The sender shares dist/ToolSEO.exe. On first GUI launch, the EXE is copied to
%LOCALAPPDATA%/Programs/ToolSEO so the Desktop shortcut does not point at an
email attachment, removable USB drive, or temporary download directory.

Do NOT call this from worker modes or --self-test. This module never changes
other programs or user data and never requires administrator rights.
"""
from __future__ import annotations

import hashlib
import os
import shutil
import sys
import uuid
from pathlib import Path


def _install_directory() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA", "").strip()
    if not local_app_data:
        local_app_data = str(Path.home() / "AppData" / "Local")
    return Path(local_app_data) / "Programs" / "ToolSEO"


def _digest_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def install_portable_gui_executable() -> Path | None:
    """Return stable EXE target or None in source mode/non-Windows.

    Uses a versioned-by-content filename to permit an upgrade even while an
    earlier installed EXE is running. An interrupted copy never replaces a
    valid executable. Old versions are retained rather than deleting files
    that another process may be using.
    """
    if sys.platform != "win32" or not getattr(sys, "frozen", False):
        return None
    source = Path(sys.executable).resolve()
    if not source.is_file() or source.suffix.lower() != ".exe":
        raise FileNotFoundError(f"Không tìm thấy EXE đang chạy: {source}")

    install_dir = _install_directory()
    # Nothing to copy when the EXE is already inside its stable install dir.
    if source.parent == install_dir:
        return source

    checksum = _digest_file(source)
    dest = install_dir / f"ToolSEO_{checksum[:12]}.exe"
    install_dir.mkdir(parents=True, exist_ok=True)
    if dest.is_file() and _digest_file(dest) == checksum:
        return dest

    tmp = install_dir / f".toolseo-{uuid.uuid4().hex}.tmp"
    try:
        shutil.copy2(source, tmp)
        if _digest_file(tmp) != checksum:
            raise IOError("Bản sao ToolSEO EXE bị sai checksum, từ chối cài đặt.")
        os.replace(tmp, dest)
    finally:
        tmp.unlink(missing_ok=True)
    return dest
