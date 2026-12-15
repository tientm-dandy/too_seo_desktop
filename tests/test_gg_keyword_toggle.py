import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch
from features.gemini_grok_checker import engine

class KeywordToggleTests(unittest.TestCase):
    def tearDown(self):
        engine.configure_runtime()

    def test_default_and_cli(self):
        self.assertTrue(engine.RuntimeOptions().keyword_box)
        self.assertFalse(engine.make_parser().parse_args([]).no_keyword_box)
        self.assertTrue(engine.make_parser().parse_args(['--no-keyword-box']).no_keyword_box)

    def test_capture_counts_with_drawing_on_and_off(self):
        for enabled in (True, False):
            with self.subTest(enabled=enabled), tempfile.TemporaryDirectory() as d:
                engine.configure_runtime(keyword_box=enabled)
                driver=Mock()
                driver.execute_script.return_value={'valid':True,'count':2}
                root=object()
                with patch.object(engine.smart_capture,'chrome_hwnd',side_effect=RuntimeError('mock')), patch.object(engine.smart_capture,'prepare',side_effect=RuntimeError('stop before screenshot')):
                    with self.assertRaisesRegex(RuntimeError,'stop before screenshot'):
                        engine.capture(driver,root,('MB',),Path(d)/'test.png')
                driver.execute_script.assert_any_call('window.__ggHighlight?.dispose();')
                driver.execute_script.assert_any_call(engine.HIGHLIGHT_JS,root,['MB'],True)
                if not enabled:
                    driver.execute_script.assert_any_call("if(window.__ggHighlight)window.__ggHighlight.layer.style.opacity='0';")

if __name__=='__main__':
    unittest.main()

