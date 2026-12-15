"""Source-level checks for the user-consented v1.4-style Windows setup.

Runtime Inno/PyInstaller tests must be done on Windows, not here.
"""
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class WindowsInstallerContract(unittest.TestCase):
    def test_installer_has_optional_desktop_shortcut_and_start_menu(self):
        iss = (ROOT / 'installer' / 'ToolSEO_v18_4_6.iss').read_text(encoding='utf-8')
        self.assertIn('[Tasks]', iss)
        self.assertIn('Name: "desktopicon"', iss)
        self.assertIn('Flags: checkedonce', iss)
        self.assertIn('Tasks: desktopicon', iss)
        self.assertIn('{autodesktop}', iss)
        self.assertIn('{group}', iss)
        self.assertIn('PrivilegesRequired=lowest', iss)
        self.assertIn('DefaultDirName={localappdata}\\Programs\\ToolSEO', iss)
        self.assertIn('Source: "..\\dist\\ToolSEO\\*"', iss)
        self.assertIn('OutputBaseFilename={#MySetupName}', iss)

    def test_build_produces_installer_after_worker_verification(self):
        bat = (ROOT / 'BUILD_WINDOWS_APP.bat').read_text(encoding='utf-8')
        self.assertIn('ToolSEO_Windows_INSTALLER.spec', bat)
        self.assertIn('tools\\verify_frozen.py', bat)
        self.assertIn('installer\\ToolSEO_v18_4_6.iss', bat)
        self.assertIn('release\\ToolSEO_v18.4.6_Setup.exe', bat)
        self.assertLess(bat.index('tools\\verify_frozen.py'), bat.index('installer\\ToolSEO_v18_4_6.iss'))
        self.assertNotIn('INSTALL_WINDOWS_APP.ps1', bat)

    def test_frozen_app_uses_onedir_and_existing_worker_modules(self):
        spec = (ROOT / 'ToolSEO_Windows_INSTALLER.spec').read_text(encoding='utf-8')
        self.assertIn('exclude_binaries=True', spec)
        self.assertIn('coll = COLLECT(', spec)
        self.assertIn("name='ToolSEO'", spec)
        for dep in ('features.doc_pdf_converter.engine', 'features.faq_docx_generator.engine',
                    'features.gemini_grok_checker.engine', 'features.redirect_checker.engine',
                    'engine.gpt_checker_v33'):
            self.assertIn(dep, spec)

    def test_running_gui_does_not_automatically_create_desktop_icon(self):
        app = (ROOT / 'app.py').read_text(encoding='utf-8')
        self.assertNotIn('ensure_desktop_shortcut(', app)
        self.assertNotIn('install_portable_gui_executable(', app)
        self.assertIn('return app.exec()', app)


if __name__ == '__main__':
    unittest.main()
