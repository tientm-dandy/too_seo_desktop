"""Windows-account-isolated Chrome profiles for Link Redirect Trace.

Never change ACLs or copy another Windows account's Chrome files.  A writable,
readable profile under the *current* account's LocalAppData is the fallback.
"""
from __future__ import annotations

import json
import os
import tempfile
from pathlib import Path


class ProfileAccessError(RuntimeError):
    """The selected automation profile cannot safely be used."""


def personal_profile() -> Path:
    """A stable Chrome user-data-dir unique to the signed-in Windows account."""
    appdata = os.environ.get("LOCALAPPDATA")
    base = Path(appdata) if appdata else Path.home() / "AppData" / "Local"
    return base / "Tool_SEO" / "LRT_Automation_Profile"


def is_legacy_profile(path: str | Path) -> bool:
    """Old, machine-wide C:\\ profile (unsafe to auto-reuse across Windows users)."""
    import ntpath
    return ntpath.normcase(ntpath.normpath(str(path))) == ntpath.normcase(r"C:\LRT_Automation_Profile")


def _probe_directory(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    # A real creation/read/delete probe, not just Path.exists() (which may
    # return false or raise on protected Windows directories).
    with tempfile.TemporaryFile(dir=folder) as temp:
        temp.write(b"lrt-profile-access-test")
        temp.flush()
        temp.seek(0)
        if temp.read() != b"lrt-profile-access-test":
            raise OSError(f"Không đọc lại được thư mục profile: {folder}")


def probe_profile(profile: Path, extension_id: str, *, profile_name: str = "Default",
                  create: bool = True) -> None:
    """Check current account can use Chrome data and read installed LRT files.

    Avoid altering Chrome preferences, extension files or existing locks.
    Only a transient writeable probe file is created by this function.
    """
    profile = Path(profile).expanduser()
    try:
        if not create and not (profile / profile_name).is_dir():
            raise OSError(f"Profile Chrome thường không tồn tại: {profile / profile_name}")
        _probe_directory(profile)
        default = profile / profile_name
        _probe_directory(default)
        for filename in (profile / "Local State", default / "Preferences"):
            if filename.is_file():
                with filename.open("rb") as stream:
                    stream.read(1)
        extensions = default / "Extensions"
        if extensions.is_dir():
            # Enumerate the parent first: on Windows, an inaccessible child
            # may otherwise appear absent when queried via Path.is_dir().
            with os.scandir(extensions) as items:
                has_lrt = any(item.name.lower() == extension_id.lower() for item in items)
            if has_lrt:
                root = extensions / extension_id
                with os.scandir(root) as versions:
                    for version in versions:
                        if not version.is_dir():
                            continue
                        manifest = Path(version.path) / "manifest.json"
                        if manifest.is_file():
                            with manifest.open("r", encoding="utf-8") as stream:
                                json.load(stream)
    except (OSError, ValueError, UnicodeError, TypeError) as exc:
        raise ProfileAccessError(f"Không thể truy cập Chrome profile {profile}: {exc}") from exc


def _identity(path: Path) -> str:
    return os.path.normcase(os.path.abspath(str(path)))


def select_profile(preferred: Path, extension_id: str, *, exclude=()) -> tuple[Path, str]:
    """Use preferred if accessible; otherwise select a per-user isolated profile.

    When the preferred profile failed Chrome startup, pass it via ``exclude``;
    the next candidate then gets a separate Chrome user-data-dir.  The search
    is bounded to prevent creating unlimited profiles when Windows is broken.
    """
    preferred = Path(preferred).expanduser()
    base = personal_profile()
    forbidden = {_identity(Path(item)) for item in exclude}
    seen = set()
    issues = []
    candidates = [preferred, base] + [base.with_name(f"{base.name}_{i}") for i in range(2, 12)]
    for candidate in candidates:
        key = _identity(candidate)
        if key in seen or key in forbidden:
            continue
        seen.add(key)
        try:
            probe_profile(candidate, extension_id)
            return candidate, "; ".join(issues)
        except ProfileAccessError as exc:
            issues.append(str(exc))
    raise ProfileAccessError(
        "Không tạo/đọc được Chrome profile riêng cho tài khoản Windows hiện tại. "
        "Hãy kiểm tra quyền ghi thư mục LOCALAPPDATA. " + "; ".join(issues)
    )
