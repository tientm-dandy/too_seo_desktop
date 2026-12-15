import contextlib
import io
import os
from pathlib import Path
import subprocess
import sys
import unittest
from unittest.mock import patch


class RemovedGrokTests(unittest.TestCase):
    def test_registry_keeps_all_other_features_in_original_order(self):
        os.environ['QT_QPA_PLATFORM'] = 'offscreen'
        from PySide6.QtWidgets import QApplication
        application = QApplication.instance() or QApplication([])
        import app
        with patch('PySide6.QtWidgets.QApplication') as app_factory, patch('ui.main_window.MainWindow') as window:
            app_factory.return_value.exec.return_value = 0
            self.assertEqual(app.run_ui(), 0)
        registry = window.call_args.args[0]
        self.assertEqual([item.feature_id for item in registry.all()], [
            'chatgpt_checker', 'faq_docx_generator', 'slug_url_mapping',
            'redirect_checker', 'gemini_checker', 'doc_pdf_converter', 'perplexity_checker', 'lightshot_downloader'])

    def test_grok_worker_is_rejected_before_any_browser(self):
        root = Path(__file__).resolve().parents[1]
        result = subprocess.run([sys.executable, str(root / 'app.py'), '--grok-worker', '--help'],
                                capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 2)

    def test_shared_worker_defaults_to_gemini_and_rejects_grok(self):
        from features.gemini_grok_checker import engine
        self.assertEqual(engine.make_parser().parse_args([]).providers, 'gemini')
        with patch.object(engine, 'run_checks') as run, contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(engine.main(['--providers', 'grok', '--input', 'a', '--output', 'b']), 2)
            run.assert_not_called()

    def test_build_specs_do_not_bundle_removed_module(self):
        root = Path(__file__).resolve().parents[1]
        self.assertFalse((root / 'features/grok_checker').exists())
        for spec in root.glob('*.spec'):
            text = spec.read_text(encoding='utf-8')
            self.assertNotIn("'features.grok_checker.page'", text)
            self.assertIn("excludes=['features.grok_checker', 'features.keyword_checker']", text)


if __name__ == '__main__':
    unittest.main()
