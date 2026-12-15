"""Offline tests for first-run Desktop icon creation; no real Desktop writes."""
from __future__ import annotations

import importlib
import os
import sys
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import patch

from core import desktop_shortcut as ds


class MacShortcutTests(unittest.TestCase):
    def test_bundle_creates_clickable_desktop_alias_and_is_idempotent(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            desktop = base / 'Desktop'
            desktop.mkdir()
            app = base / 'Applications' / 'Tool SEO.app'
            (app / 'Contents' / 'MacOS').mkdir(parents=True)
            with patch.object(ds, '_mac_app_path', return_value=app):
                result = ds._create_macos_shortcut(desktop)
                self.assertTrue(result.is_symlink())
                self.assertEqual(result.resolve(), app.resolve())
                result2 = ds._create_macos_shortcut(desktop)
                self.assertEqual(result2, result)

    def test_bundle_repairs_broken_alias_and_preserves_real_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            desktop = base / 'Desktop'
            desktop.mkdir()
            app = base / 'Applications' / 'Tool SEO.app'
            (app / 'Contents').mkdir(parents=True)
            link = desktop / 'Tool SEO.app'
            link.symlink_to(base / 'old.app')
            with patch.object(ds, '_mac_app_path', return_value=app):
                self.assertEqual(ds._create_macos_shortcut(desktop).resolve(), app.resolve())
                link.unlink()
                link.mkdir()
                ds._create_macos_shortcut(desktop)
                self.assertTrue(link.is_dir())
                self.assertFalse(link.is_symlink())

    def test_source_launcher_uses_current_python_and_does_not_clobber_own_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            desktop = base / 'Desktop'
            desktop.mkdir()
            launcher = desktop / (ds.DISPLAY_NAME + '.command')
            with patch.object(ds, '_mac_app_path', return_value=None):
                with patch.object(ds.sys, 'executable', sys.executable):
                    # Source root of core/desktop_shortcut.py, not our fake tmp.
                    result = ds._create_macos_shortcut(desktop)
            self.assertEqual(result, launcher)
            content = launcher.read_text(encoding='utf-8')
            self.assertIn('exec ', content)
            self.assertIn('app.py', content)
            self.assertTrue(os.access(launcher, os.X_OK))
            # A file with an existing unrelated launcher is never overwritten.
            launcher.write_text('user file', encoding='utf-8')
            with patch.object(ds, '_mac_app_path', return_value=None):
                ds._create_macos_shortcut(desktop)
            self.assertEqual(launcher.read_text(encoding='utf-8'), 'user file')

    def test_worker_modes_do_not_install_shortcuts(self):
        text = (Path(__file__).resolve().parents[1] / 'app.py').read_text(encoding='utf-8')
        self.assertEqual(text.count('ensure_desktop_shortcut(target_override=stable_exe)'), 0)
        self.assertIn('    raise SystemExit(run_ui())', text)


class WindowsShortcutTests(unittest.TestCase):
    def test_windows_shortcut_has_target_and_icon_and_preserves_valid_shortcut(self):
        with tempfile.TemporaryDirectory() as tmp:
            home = Path(tmp)
            desktop = home / 'Desktop'
            desktop.mkdir()
            target = home / 'RUN_TOOL_SEO_WINDOWS.bat'
            target.write_text('@echo off\n', encoding='utf-8')
            icon = home / 'cat_icon.ico'
            icon.write_bytes(b'fake-ico')

            class FakeShortcut:
                TargetPath = ''
                WorkingDirectory = ''
                IconLocation = ''
                Description = ''
                def __init__(self, path):
                    self.path = Path(path)
                    self.saved = 0
                def Save(self):
                    self.saved += 1
                    self.path.write_bytes(b'MOCK-LNK')
            shortcuts = {}
            class FakeShell:
                def CreateShortcut(self, path):
                    return shortcuts.setdefault(path, FakeShortcut(path))
            module = types.ModuleType('win32com')
            client = types.ModuleType('win32com.client')
            client.Dispatch = lambda _: FakeShell()
            module.client = client
            with patch.dict(sys.modules, {'win32com': module, 'win32com.client': client}):
                with patch('core.app_paths.project_root', return_value=home):
                    with patch('core.app_paths.resource_path', return_value=icon):
                        with patch.object(ds.sys, 'frozen', False, create=True):
                            result = ds._create_windows_shortcut(desktop)
                            sc = shortcuts[str(result)]
                            self.assertEqual(sc.TargetPath, str(target))
                            self.assertEqual(sc.IconLocation, str(icon))
                            self.assertEqual(sc.saved, 1)
                            ds._create_windows_shortcut(desktop)
                            self.assertEqual(sc.saved, 1, 'Must not overwrite a valid shortcut')


if __name__ == '__main__':
    unittest.main()
