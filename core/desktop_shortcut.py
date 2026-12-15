"""Non-destructive, best-effort Desktop launcher for ToolSEO's GUI.

Called only from the GUI entry point. Worker and self-test modes must not create
shortcuts. Windows uses a regular .lnk with the bundled icon; macOS links to the
real .app bundle (or provides a .command launcher when running from source).
No existing regular Desktop file is overwritten.
"""
from __future__ import annotations

import os
import shlex
import sys
from pathlib import Path


DISPLAY_NAME = 'Tool SEO v18.4.6'
MAC_APP_SHORTCUT_NAME = 'Tool SEO.app'


def _desktop_dir() -> Path | None:
    """Return the user's actual Desktop without creating a fake one."""
    if sys.platform == 'win32':
        try:
            import ctypes
            from ctypes import wintypes

            # FOLDERID_Desktop (works with OneDrive Desktop redirection).
            import uuid

            class GUID(ctypes.Structure):
                _fields_ = [
                    ('Data1', wintypes.DWORD), ('Data2', wintypes.WORD),
                    ('Data3', wintypes.WORD), ('Data4', ctypes.c_ubyte * 8),
                ]

            value = uuid.UUID('B4BFCC3A-DB2C-424C-B029-7FE99A87C641')
            guid = GUID.from_buffer_copy(value.bytes_le)
            path_ptr = ctypes.c_wchar_p()
            hresult = ctypes.windll.shell32.SHGetKnownFolderPath(
                ctypes.byref(guid), 0, None, ctypes.byref(path_ptr)
            )
            if hresult == 0 and path_ptr.value:
                try:
                    return Path(path_ptr.value)
                finally:
                    ctypes.windll.ole32.CoTaskMemFree(path_ptr)
        except (OSError, AttributeError, TypeError, ValueError):
            pass
    # macOS: standard Desktop; do not create it when iCloud/permissions differ.
    path = Path.home() / 'Desktop'
    return path if path.is_dir() else None


def _mac_app_path() -> Path | None:
    """Find the actual containing .app bundle when launched as a bundled Mac app."""
    if not getattr(sys, 'frozen', False):
        return None
    for parent in Path(sys.executable).absolute().parents:
        if parent.suffix.lower() == '.app' and parent.is_dir():
            return parent
    return None


def _create_windows_shortcut(desktop: Path, target_override: Path | None = None) -> Path:
    from core.app_paths import project_root, resource_path

    from win32com.client import Dispatch

    name = DISPLAY_NAME + '.lnk'
    path = desktop / name
    target = (target_override if target_override is not None else
              (Path(sys.executable).resolve() if getattr(sys, 'frozen', False)
               else project_root() / 'RUN_TOOL_SEO_WINDOWS.bat'))
    if not target.is_file():
        raise FileNotFoundError('Không tìm thấy file chạy ToolSEO: ' + str(target))

    shell = Dispatch('WScript.Shell')
    shortcut = shell.CreateShortcut(str(path))
    if path.exists():
        # Preserve unrelated shortcuts; repair/update those created for ToolSEO.
        existing_target = str(shortcut.TargetPath or '').strip()
        if existing_target:
            old = Path(existing_target)
            if old.is_file() and old.resolve() == target.resolve():
                return path
            is_ours = ('toolseo' in old.name.lower().replace(' ', '') or
                       'run_tool_seo_windows.bat' == old.name.lower())
            if old.is_file() and not is_ours:
                return path

    icon_path = resource_path('assets/cat_icon.ico')
    shortcut.TargetPath = str(target)
    shortcut.WorkingDirectory = str(target.parent)
    shortcut.Description = 'Mở ToolSEO v18.4.6'
    # PyInstaller onefile extracts bundled icon assets into a temporary folder.
    # Desktop icons must point to the permanent EXE's embedded .ico instead.
    shortcut.IconLocation = (str(target) if getattr(sys, 'frozen', False)
                             else str(icon_path if icon_path.is_file() else target)) + (',0' if getattr(sys, 'frozen', False) else '')
    shortcut.Save()
    return path


def _create_macos_shortcut(desktop: Path) -> Path:
    mac_app = _mac_app_path()
    if mac_app is not None:
        dest = desktop / MAC_APP_SHORTCUT_NAME
        if dest.is_symlink():
            if dest.resolve() == mac_app.resolve():
                return dest
            # Repair an obsolete link left by an earlier app location.
            dest.unlink()
        elif dest.exists():
            # Never replace a user-owned app or file on the Desktop.
            return dest
        if mac_app.resolve() == dest.resolve():
            return dest
        dest.symlink_to(mac_app, target_is_directory=True)
        return dest

    # Source run: create an executable .command that uses this Python venv,
    # without relying on System Python or hardcoded Windows paths.
    root = Path(__file__).resolve().parents[1]
    script = root / 'app.py'
    if not script.is_file():
        raise FileNotFoundError(str(script))
    dest = desktop / (DISPLAY_NAME + '.command')
    marker = '# Generated by ToolSEO Desktop shortcut helper; safe to refresh.'
    body = (f'#!/bin/zsh\n{marker}\n'
            f'cd {shlex.quote(str(root))} || exit 1\n'
            f'exec {shlex.quote(str(Path(sys.executable).resolve()))} '
            f'{shlex.quote(str(script))} "$@"\n')
    if dest.exists():
        # Do not overwrite any unrelated user-owned .command launcher.
        try:
            if marker not in dest.read_text(encoding='utf-8'):
                return dest
            if dest.read_text(encoding='utf-8') == body:
                return dest
        except (OSError, UnicodeError):
            return dest
    dest.write_text(body, encoding='utf-8')
    dest.chmod(dest.stat().st_mode | 0o111)
    return dest


def ensure_desktop_shortcut(target_override: Path | None = None) -> Path | None:
    """Ensure a clickable Desktop icon; raise for the caller to log, not to crash.

    Does not run in subprocess workers; caller must invoke from GUI only.
    Returns the shortcut path, or None on unsupported systems/no Desktop.
    """
    desktop = _desktop_dir()
    if desktop is None:
        return None
    if sys.platform == 'win32':
        return _create_windows_shortcut(desktop, target_override)
    if sys.platform == 'darwin':
        return _create_macos_shortcut(desktop)
    return None
