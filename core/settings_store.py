from __future__ import annotations

import json
import os

from PySide6.QtCore import QSettings

from .app_paths import APP_NAME, ORG_NAME


_KEYRING_SERVICE = "GPTKeywordChecker/ImgBB"
_KEYRING_USERNAME = "default"  # legacy single-key slot
_KEYRING_KEYS_USERNAME = "key_list_v1"


class SettingsStore:
    """Persistent non-sensitive UI settings + optional Windows credential storage for API keys."""

    def __init__(self) -> None:
        self.qsettings = QSettings(ORG_NAME, APP_NAME)

    def value(self, key: str, default=None):
        return self.qsettings.value(key, default)

    def set_value(self, key: str, value) -> None:
        self.qsettings.setValue(key, value)

    @staticmethod
    def keyring_available() -> bool:
        try:
            import keyring  # noqa: F401
            return True
        except Exception:
            return False

    @staticmethod
    def _clean_keys(values) -> list[str]:
        keys: list[str] = []
        seen: set[str] = set()
        for value in values or []:
            key = str(value or "").strip()
            if not key or key in seen:
                continue
            seen.add(key)
            keys.append(key)
        return keys

    def load_imgbb_keys(self) -> list[str]:
        """Load an ordered ImgBB API-key list.

        Priority:
        1) IMGBB_API_KEYS_JSON (JSON array) for worker/developer overrides.
        2) IMGBB_API_KEY legacy single env var.
        3) Windows Credential Manager JSON key-list entry.
        4) Legacy single keyring entry.
        """
        env_json = os.getenv("IMGBB_API_KEYS_JSON", "").strip()
        if env_json:
            try:
                parsed = json.loads(env_json)
                if isinstance(parsed, list):
                    keys = self._clean_keys(parsed)
                    if keys:
                        return keys
            except Exception:
                pass

        env_key = os.getenv("IMGBB_API_KEY", "").strip()
        if env_key:
            return [env_key]

        if not self.keyring_available():
            return []

        try:
            import keyring

            raw = (keyring.get_password(_KEYRING_SERVICE, _KEYRING_KEYS_USERNAME) or "").strip()
            if raw:
                try:
                    parsed = json.loads(raw)
                    if isinstance(parsed, list):
                        keys = self._clean_keys(parsed)
                        if keys:
                            return keys
                except Exception:
                    pass

            legacy = (keyring.get_password(_KEYRING_SERVICE, _KEYRING_USERNAME) or "").strip()
            return [legacy] if legacy else []
        except Exception:
            return []

    def load_imgbb_key(self) -> str:
        """Backward-compatible helper returning the first configured key."""
        keys = self.load_imgbb_keys()
        return keys[0] if keys else ""

    def save_imgbb_keys(self, values: list[str]) -> tuple[bool, str]:
        keys = self._clean_keys(values)
        if not keys:
            return False, "Chưa có ImgBB API key để lưu."
        if not self.keyring_available():
            return False, "Máy chưa có package keyring để lưu API key an toàn."
        try:
            import keyring

            keyring.set_password(
                _KEYRING_SERVICE,
                _KEYRING_KEYS_USERNAME,
                json.dumps(keys, ensure_ascii=False),
            )
            # Keep the legacy slot in sync with key #1 so older builds still work.
            keyring.set_password(_KEYRING_SERVICE, _KEYRING_USERNAME, keys[0])
            return True, f"Đã lưu {len(keys)} ImgBB API key vào Windows Credential Manager."
        except Exception as error:
            return False, f"Không lưu được API key: {error}"

    def save_imgbb_key(self, value: str) -> tuple[bool, str]:
        """Backward-compatible single-key save."""
        return self.save_imgbb_keys([value])

    def delete_imgbb_key(self) -> None:
        if not self.keyring_available():
            return
        try:
            import keyring
            for username in (_KEYRING_KEYS_USERNAME, _KEYRING_USERNAME):
                try:
                    keyring.delete_password(_KEYRING_SERVICE, username)
                except Exception:
                    pass
        except Exception:
            pass
