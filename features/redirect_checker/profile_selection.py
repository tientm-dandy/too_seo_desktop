"""Stable, explicit selectors for normal Chrome users and ten LRT worker profiles.

A Chrome *user-data-dir* belongs to ONE Chrome browser process.  Chrome's
regular Default/Profile N entries share the same root; we therefore reject
selecting two regular users in the same run (not safe for independent workers).
"""
from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass
from pathlib import Path

from .profile_manager import personal_profile

MANAGED_IDS = tuple(f"managed:{i:02d}" for i in range(1, 11))
REGULAR_RE = re.compile(r"^(?:Default|Profile [1-9][0-9]*)$")


@dataclass(frozen=True)
class ChromeProfileChoice:
    key: str
    label: str
    data_dir: Path
    profile_name: str = "Default"
    is_regular: bool = False


def regular_chrome_root() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    return (Path(base) if base else Path.home() / "AppData" / "Local") / "Google" / "Chrome" / "User Data"


def regular_profile_names() -> list[str]:
    """Discover Chrome's local profile *directories*, not its accounts or passwords."""
    root = regular_chrome_root()
    names = set()
    if (root / "Default").is_dir():
        names.add("Default")
    try:
        state = json.loads((root / "Local State").read_text(encoding="utf-8"))
        cache = state.get("profile", {}).get("info_cache", {})
        names.update(n for n in cache if isinstance(n, str) and REGULAR_RE.fullmatch(n)
                     and (root / n).is_dir())
    except (OSError, ValueError, TypeError, AttributeError, UnicodeError):
        pass
    try:
        names.update(p.name for p in root.iterdir()
                     if p.is_dir() and REGULAR_RE.fullmatch(p.name))
    except OSError:
        pass
    return sorted(names, key=lambda name: (name != "Default", int(name.split()[-1]) if name != "Default" else 0))


def _regular_display_names() -> dict[str, str]:
    try:
        state = json.loads((regular_chrome_root() / "Local State").read_text(encoding="utf-8"))
        cache = state.get("profile", {}).get("info_cache", {})
        if isinstance(cache, dict):
            return {key: str(meta.get("name", "")).strip()
                    for key, meta in cache.items() if isinstance(meta, dict)}
    except (OSError, ValueError, TypeError, AttributeError, UnicodeError):
        pass
    return {}


def profile_choices(primary_profile: Path | None = None) -> list[ChromeProfileChoice]:
    first = Path(primary_profile) if primary_profile is not None else personal_profile()
    display_names = _regular_display_names()
    options = [ChromeProfileChoice(
        key=f"regular:{name}",
        label=(f"Chrome thường – {name}" +
               (f" ({display_names[name]})" if display_names.get(name) and display_names[name] != name else "")),
        data_dir=regular_chrome_root(), profile_name=name, is_regular=True,
    ) for name in regular_profile_names()]
    for i in range(1, 11):
        data_dir = (first if i == 1 else
                    personal_profile().parent / "LRT_Parallel_Profiles" / f"Chrome_{i:02d}")
        suffix = " (LRT chính)" if i == 1 else " (LRT riêng)"
        options.append(ChromeProfileChoice(
            key=f"managed:{i:02d}", label=f"Chrome {i:02d}{suffix}", data_dir=data_dir
        ))
    return options


def select_profile_choices(keys: list[str] | tuple[str, ...],
                           primary_profile: Path | None = None) -> list[ChromeProfileChoice]:
    """Validate exact user selection and prevent shared Chrome roots / duplicates."""
    if not 1 <= len(keys) <= 10:
        raise ValueError("Phải chọn từ 1 đến 10 Chrome profile.")
    if len(set(keys)) != len(keys):
        raise ValueError("Không được chọn trùng Chrome profile.")
    options = {option.key: option for option in profile_choices(primary_profile)}
    invalid = [k for k in keys if k not in options]
    if invalid:
        raise ValueError("Không tìm thấy Chrome profile đã chọn: " + ", ".join(invalid))
    result = [options[k] for k in keys]
    roots: set[str] = set()
    for choice in result:
        identity = os.path.normcase(os.path.abspath(str(choice.data_dir))).lower()
        if identity in roots:
            raise ValueError(
                "Hai profile Chrome dùng chung thư mục User Data, không thể chạy "
                "song song độc lập. Chỉ chọn tối đa 1 Chrome thường; "
                "các profile LRT riêng có thể chọn đồng thời."
            )
        roots.add(identity)
    return result
