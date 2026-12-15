"""Offline coverage for the one-EXE Windows distribution and desktop shortcut.

No Windows runtime or Microsoft Word is required to run these tests.
"""
from __future__ import annotations

import hashlib
import tempfile
import types
import unittest
from pathlib import Path
from unittest.mock import patch
import sys

from core import portable_install as portable
from core import desktop_shortcut as shortcuts


class OnefileDistributionTests(unittest.TestCase):
    def test_portable_installs_sha_named_exe_and_is_idempotent(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / 'Downloads' / 'ToolSEO.exe'
            source.parent.mkdir()
            source.write_bytes(b'WINDOWS EXE TEST CONTENT')
            installed_dir = root / 'LocalAppData' / 'Programs' / 'ToolSEO'
            with patch.object(portable.sys, 'platform', 'win32'):
                with patch.object(portable.sys, 'frozen', True, create=True):
                    with patch.object(portable.sys, 'executable', str(source)):
                        with patch.object(portable, '_install_directory', return_value=installed_dir):
                            first = portable.install_portable_gui_executable()
                            second = portable.install_portable_gui_executable()
            self.assertEqual(first, second)
            self.assertEqual(first.parent, installed_dir)
            self.assertEqual(first.name, f'ToolSEO_{hashlib.sha256(source.read_bytes()).hexdigest()[:12]}.exe')
            self.assertEqual(first.read_bytes(), source.read_bytes())
            self.assertEqual(len(list(installed_dir.glob('*.exe'))), 1)
            self.assertEqual(len(list(installed_dir.glob('*.tmp'))), 0)

    def test_running_installed_exe_does_not_copy_again(self):
        with tempfile.TemporaryDirectory() as tmp:
            installed_dir = Path(tmp) / 'Programs' / 'ToolSEO'
            installed_dir.mkdir(parents=True)
            exe = installed_dir / 'ToolSEO_abc123def456.exe'
            exe.write_bytes(b'ok')
            with patch.object(portable.sys, 'platform', 'win32'):
                with patch.object(portable.sys, 'frozen', True, create=True):
                    with patch.object(portable.sys, 'executable', str(exe)):
                        with patch.object(portable, '_install_directory', return_value=installed_dir):
                            with patch.object(portable.shutil, 'copy2', side_effect=AssertionError('should not copy')):
                                self.assertEqual(portable.install_portable_gui_executable(), exe)

    def test_source_mode_does_not_install(self):
        with patch.object(portable.sys, 'frozen', False, create=True):
            self.assertIsNone(portable.install_portable_gui_executable())

    def test_windows_shortcut_targets_stable_exe_and_embedded_icon(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            desktop = base / 'Desktop'
            desktop.mkdir()
            transient = base / 'Downloads' / 'ToolSEO.exe'
            transient.parent.mkdir()
            transient.write_bytes(b'download')
            stable = base / 'Programs' / 'ToolSEO' / 'ToolSEO_123456789abc.exe'
            stable.parent.mkdir(parents=True)
            stable.write_bytes(b'installed')
            fake_shortcuts = {}

            class FakeShortcut:
                TargetPath = ''
                WorkingDirectory = ''
                IconLocation = ''
                Description = ''
                saved = 0
                def __init__(self, path):
                    self.path = Path(path)
                def Save(self):
                    self.saved += 1
                    self.path.write_text('LNK', encoding='utf-8')
            class FakeShell:
                def CreateShortcut(self, path):
                    return fake_shortcuts.setdefault(path, FakeShortcut(path))
            win32com = types.ModuleType('win32com')
            client = types.ModuleType('win32com.client')
            client.Dispatch = lambda _: FakeShell()
            win32com.client = client
            with patch.dict(sys.modules, {'win32com': win32com, 'win32com.client': client}):
                with patch.object(shortcuts.sys, 'frozen', True, create=True):
                    with patch.object(shortcuts.sys, 'executable', str(transient)):
                        path = shortcuts._create_windows_shortcut(desktop, stable)
                        sc = fake_shortcuts[str(path)]
                        self.assertEqual(sc.TargetPath, str(stable))
                        self.assertEqual(sc.WorkingDirectory, str(stable.parent))
                        self.assertEqual(sc.IconLocation, f'{stable},0')
                        self.assertEqual(sc.saved, 1)
                        shortcuts._create_windows_shortcut(desktop, stable)
                        self.assertEqual(sc.saved, 1)

    def test_optional_portable_bat_keeps_onefile_bundle_without_silent_install(self):
        root = Path(__file__).resolve().parents[1]
        bat = (root / 'BUILD_WINDOWS_PORTABLE_ONEFILE.bat').read_text(encoding='utf-8')
        spec = (root / 'ToolSEO_Windows_ONEFILE.spec').read_text(encoding='utf-8')
        self.assertIn('ToolSEO_Windows_ONEFILE.spec', bat)
        self.assertIn(r'dist\ToolSEO.exe', bat)
        self.assertIn('verify_frozen.py', bat)
        self.assertNotIn('INSTALL_WINDOWS_APP.ps1', bat)
        self.assertIn("name='ToolSEO'", spec)
        self.assertIn('a.binaries,', spec)
        self.assertNotIn('COLLECT(', spec)

if __name__ == '__main__':
    unittest.main()
