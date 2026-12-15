from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class ChromeProfileInfo:
    directory: str
    display_name: str
    email: str = ""

    @property
    def label(self) -> str:
        identity = self.display_name or self.directory
        if self.email:
            identity += f" | {self.email}"
        return f"{identity} ({self.directory})"


def _sort_key(name: str) -> tuple[int, int, str]:
    if name == "Default":
        return 0, 0, name
    match = re.fullmatch(r"Profile\s+(\d+)", name)
    if match:
        return 1, int(match.group(1)), name
    return 2, 0, name.casefold()


def load_profiles(user_data_dir: Path) -> list[ChromeProfileInfo]:
    if not user_data_dir.exists():
        return []

    info_cache: dict = {}
    local_state = user_data_dir / "Local State"
    if local_state.exists():
        try:
            raw = json.loads(local_state.read_text(encoding="utf-8"))
            info_cache = ((raw.get("profile") or {}).get("info_cache") or {})
        except Exception:
            info_cache = {}

    names: set[str] = set()
    if isinstance(info_cache, dict):
        names.update(str(name) for name in info_cache)

    try:
        for child in user_data_dir.iterdir():
            if child.is_dir() and (child.name == "Default" or re.fullmatch(r"Profile\s+\d+", child.name)):
                names.add(child.name)
    except OSError:
        return []

    result: list[ChromeProfileInfo] = []
    for directory in sorted(names, key=_sort_key):
        if not (user_data_dir / directory).exists():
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
        result.append(ChromeProfileInfo(directory, display_name or directory, email))
    return result
