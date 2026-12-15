import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from PIL import Image
from features.chatgpt_checker import engine as e
from features.chatgpt_checker.resume import RunState, save_workbook
from features.chatgpt_checker.log_parser import parse_image_dir


class BackupTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.stack = contextlib.ExitStack()
        self.addCleanup(self.stack.close)
        self.stack.enter_context(patch.object(e, 'PROMPT_IMAGE_DIR', self.root / 'images'))
        self.stack.enter_context(patch.object(e, 'RUN_OUTPUT_DIR', self.root))
        self.stack.enter_context(patch.object(e, 'capture_real_chrome_body_from_urlbar',
                                             side_effect=lambda *a, **k: Image.new('RGB', (200, 120), 'white')))
        self.stack.enter_context(patch.object(e, 'capture_windows_taskbar_with_clock', side_effect=RuntimeError('test')))
        self.stack.enter_context(contextlib.redirect_stdout(io.StringIO()))

    def capture(self, prompt_index=1, check_index=1):
        return e.save_fullscreen_screenshot(Mock(), check_index, prompt_index, check_index,
            'Nội dung: prompt / thử?', True, 1, draw_clock_box=False,
            clock_box_width=0, clock_box_height=0, clock_margin_right=0,
            clock_margin_bottom=0, clock_line_width=1, crop_tabs_height=0)

    def process(self, *, upload_error=False, answer_error=False):
        settings = {
            'detect_message_limit': {'return_value': False},
            'wait_for_new_answer': {'side_effect': RuntimeError('answer failed')} if answer_error else {'return_value': (None, 'brand')},
            'dismiss_login_signup_modal': {'return_value': False},
            'is_login_signup_modal_visible': {'return_value': False},
            '_save_no_keyword_capture_viewport': {},
            'extract_reference_links_for_domains': {'return_value': ['https://example.com/source']},
            'highlight_keywords_exact': {'return_value': {'brand': 1}},
            'scroll_for_capture': {}, 'prepare_smart_capture_75': {'return_value': {}},
            '_wait_for_capture_layout_stable': {}, '_restore_temporary_capture_zoom': {},
            '_clear_no_keyword_capture_viewport': {},
            'upload_image_to_imgbb': {'side_effect': RuntimeError('upload failed')} if upload_error else {'return_value': 'https://prnt.sc/test-backup'},
        }
        with contextlib.ExitStack() as stack:
            for name, kwargs in settings.items():
                stack.enter_context(patch.object(e, name, **kwargs))
            stack.enter_context(patch.object(e.time, 'sleep'))
            return e.process_job(Mock(), e.SearchJob(1, 1, 1, 'Prompt', 'tab', 0),
                                 ['brand'], None, 60, 'viewer', False, 0, 0, 0, 0, 1, 0)

    def test_one_folder_per_prompt_and_no_overwrite(self):
        first = self.capture(1, 1)
        repeat = self.capture(1, 1)
        other_check = self.capture(1, 2)
        other_prompt = self.capture(2, 1)
        self.assertEqual(first.parent, other_check.parent)
        self.assertNotEqual(first.parent, other_prompt.parent)
        self.assertNotEqual(first, repeat)
        self.assertEqual(len(list((self.root / 'images').rglob('*.png'))), 4)
        with Image.open(first) as im:
            im.verify()

    def test_successful_upload_keeps_png_and_checkpoint_path(self):
        result = self.process()
        self.assertEqual(result.image_url, 'https://prnt.sc/test-backup')
        self.assertTrue(result.screenshot_path.is_file())
        state = RunState(self.root, dict(prompts=['Prompt'], keywords=['brand'], domains=[], checks_per_prompt=1),
                         'result.xlsx', [result])
        state.save()
        workbook, _ = e.create_excel_workbook(self.root / 'result.xlsx', ['Prompt'], save_initial=False)
        workbook._gpt_resume_state = state
        save_workbook(workbook, self.root / 'result.xlsx')
        for source in (self.root, self.root / 'result.xlsx'):
            saved = RunState.load(source).results[0]
            self.assertEqual(saved.screenshot_path, result.screenshot_path)
            self.assertTrue(saved.screenshot_path.is_file())
        self.assertIsNone(e.create_overview_image([result], self.root / 'overview.png'))

    def test_failed_upload_still_keeps_png(self):
        result = self.process(upload_error=True)
        self.assertTrue(result.screenshot_path.is_file())
        self.assertFalse(result.image_url)
        self.assertTrue(result.error)

    def test_error_evidence_kept_after_successful_upload(self):
        result = self.process(answer_error=True)
        self.assertEqual(result.status, 'Lỗi')
        self.assertTrue(result.image_url)
        self.assertTrue(result.screenshot_path.is_file())

    def test_compatibility_cleanup_never_deletes_backup(self):
        picture = self.capture()
        self.assertFalse(e.discard_screenshot_after_successful_upload(picture))
        self.assertTrue(picture.is_file())
        self.assertTrue(picture.parent.is_dir())

    def test_backup_log_resolves_folder(self):
        path = str(self.root / 'images')
        self.assertEqual(parse_image_dir('Ảnh theo từng prompt: ' + path), path)


if __name__ == '__main__':
    unittest.main()
