import contextlib
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from openpyxl import load_workbook
from features.chatgpt_checker import engine as e
from features.chatgpt_checker.resume import RunState, save_workbook, successful


class ResumeTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1])
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.config = dict(prompts=['P1', 'P2'], keywords=['brand'], domains=[], checks_per_prompt=2)

    def result(self, index, status='Xuất hiện', error=''):
        pi, ci = divmod(index - 1, 2)
        return e.SearchResult(index, pi + 1, ci + 1, self.config['prompts'][pi],
                              ['brand'], ['brand'], True, 2, 'https://prnt.sc/test',
                              None, ['https://example.com'], status, error, {'brand': 2})

    def run_engine(self, folder=None, process=None, opening=None, recovery=None):
        argv = ['tool', 'unused.xlsx', '--keyword-value', 'brand', '--checks-per-prompt', '2',
                '--chrome-profile-pool', 'Default', '--max-tabs', '3',
                '--chrome-user-data-dir', str(self.root)]
        if folder:
            argv += ['--resume', str(folder)]
        seen = []
        def open_batch(driver, items, start):
            return [e.SearchJob(start + offset, pi, ci, prompt, 'tab', 0)
                    for offset, (pi, ci, prompt) in enumerate(items)]
        def process_job(driver, job, *args, **kwargs):
            seen.append(job.index)
            return process(job.index) if process else self.result(job.index)
        with contextlib.ExitStack() as stack:
            for name, kwargs in {
                'load_prompts': dict(return_value=self.config['prompts']),
                'load_existing_chrome_profiles': dict(return_value=[e.ChromeProfile('Default', 'User')]),
                'create_driver': dict(return_value=object()),
                'shutdown_driver': {}, 'close_batch_tabs': {}, 'emit_ui_event': {},
                'create_overview_image': dict(return_value=None),
                'open_batch_tabs': dict(side_effect=opening or open_batch),
                'process_job': dict(side_effect=process_job),
                'retry_message_limit_with_profiles': dict(return_value=recovery),
            }.items():
                stack.enter_context(patch.object(e, name, **kwargs))
            stack.enter_context(patch.object(e, 'OUTPUT_ROOT', self.root))
            stack.enter_context(patch('sys.argv', argv))
            stack.enter_context(contextlib.redirect_stdout(io.StringIO()))
            code = e.main()
        return code, seen

    def test_stop_mid_batch_resume_and_excel_no_duplicates(self):
        def process(index):
            if index == 2:
                raise KeyboardInterrupt()
            return self.result(index)
        self.assertEqual(self.run_engine(process=process), (130, [1, 2]))
        folder = next(self.root.glob('GPT*'))
        self.assertEqual(self.run_engine(folder), (0, [2, 3, 4]))
        state = RunState.load(folder)
        self.assertEqual([r.index for r in state.results], [1, 2, 3, 4])
        wb = load_workbook(folder / state.excel_name)
        self.assertEqual(wb.active['B2'].value.count('https://prnt.sc/test'), 2)
        self.assertIn('brand: 2', wb.active['F2'].value)
        wb.close()
        self.assertEqual(self.run_engine(folder), (0, []))

    def test_sparse_errors_retried_with_original_indices(self):
        state = RunState(self.root, self.config, 'results.xlsx',
                         [self.result(1), self.result(2, 'Lỗi'), self.result(3)])
        state.save()
        self.assertEqual(self.run_engine(self.root), (0, [2, 4]))
        self.assertEqual(len(RunState.load(self.root).results), 4)

    def test_upload_error_is_pending(self):
        state = RunState(self.root, self.config, 'results.xlsx',
                         [self.result(1, error='Lightshot upload failed')])
        state.save()
        self.assertEqual(self.run_engine(self.root), (0, [1, 2, 3, 4]))

    def test_limit_stop_remains_pending(self):
        code, _ = self.run_engine(process=lambda i: self.result(i, 'Giới hạn tin nhắn'),
                                  recovery=(self.result(1, 'Giới hạn tin nhắn'), None, 0, True))
        self.assertEqual(code, 1)
        self.assertEqual(self.run_engine(next(self.root.glob('GPT*'))), (0, [1, 2, 3, 4]))

    def test_open_batch_limit_recovery_is_committed(self):
        def opening(*args):
            raise e.MessageLimitError('__MESSAGE_LIMIT__')
        code, _ = self.run_engine(opening=opening, recovery=(self.result(1), None, 0, True))
        self.assertEqual(code, 1)
        self.assertEqual(self.run_engine(next(self.root.glob('GPT*'))), (0, [2, 3, 4]))

    def test_config_mismatch_and_corruption_rejected_without_changes(self):
        state = RunState(self.root, self.config, 'results.xlsx', [self.result(1)])
        state.save()
        before = (self.root / 'resume.json').read_bytes()
        with self.assertRaises(ValueError):
            RunState.load(self.root, dict(self.config, keywords=['other']))
        self.assertEqual((self.root / 'resume.json').read_bytes(), before)
        (self.root / 'resume.json').write_text('{broken', encoding='utf-8')
        with self.assertRaises(ValueError):
            RunState.load(self.root)

    def test_failed_atomic_replace_preserves_checkpoint(self):
        state = RunState(self.root, self.config, 'results.xlsx', [self.result(1)])
        state.save()
        state.results.append(self.result(2))
        with patch('features.chatgpt_checker.resume.os.replace', side_effect=OSError('disk error')):
            with self.assertRaises(OSError):
                state.save()
        self.assertEqual([r.index for r in RunState.load(self.root).results], [1])

    def test_missing_excel_rebuilt(self):
        state = RunState(self.root, self.config, 'results.xlsx', [self.result(i) for i in range(1, 5)])
        state.save()
        self.assertEqual(self.run_engine(self.root), (0, []))
        self.assertTrue((self.root / 'results.xlsx').is_file())

    def test_limit_mid_batch_keeps_finished_and_requeues_remaining(self):
        def process(index):
            return self.result(index, 'Giới hạn tin nhắn' if index == 2 else 'Xuất hiện')
        code, seen = self.run_engine(process=process, recovery=(self.result(2), object(), 0, False))
        self.assertEqual((code, seen), (0, [1, 2, 3, 4]))
        state = RunState.load(next(self.root.glob('GPT*')))
        self.assertEqual([r.index for r in state.results], [1, 2, 3, 4])
        self.assertTrue(all(r.status == 'Xuất hiện' for r in state.results))

    def test_limit_during_batch_open_requeues_unprocessed_items(self):
        calls = []
        def opening(driver, items, start):
            calls.append(start)
            if len(calls) == 1:
                raise e.MessageLimitError('__MESSAGE_LIMIT__')
            return [e.SearchJob(start + offset, pi, ci, prompt, 'tab', 0)
                    for offset, (pi, ci, prompt) in enumerate(items)]
        code, seen = self.run_engine(opening=opening, recovery=(self.result(1), object(), 0, False))
        self.assertEqual((code, seen), (0, [2, 3, 4]))
        self.assertEqual(calls, [1, 2])
        self.assertEqual([r.index for r in RunState.load(next(self.root.glob('GPT*'))).results], [1, 2, 3, 4])

    def test_excel_only_moved_and_renamed_resumes_without_json(self):
        def process(index):
            if index == 2:
                raise KeyboardInterrupt()
            return self.result(index)
        self.assertEqual(self.run_engine(process=process)[0], 130)
        folder = next(self.root.glob('GPT*'))
        original = next(folder.glob('*.xlsx'))
        destination = self.root / 'copied.xlsx'
        destination.write_bytes(original.read_bytes())
        self.assertFalse((self.root / 'resume.json').exists())
        self.assertEqual(self.run_engine(destination), (0, [2, 3, 4]))
        restored = RunState.load(destination)
        self.assertEqual(restored.excel_name, 'copied.xlsx')
        self.assertEqual([r.index for r in restored.results], [1, 2, 3, 4])

    def test_old_excel_uses_only_its_matching_sidecar(self):
        state = RunState(self.root, self.config, 'results.xlsx', [self.result(1)])
        state.save()
        e.create_excel_workbook(self.root / 'results.xlsx', self.config['prompts'])
        self.assertEqual([r.index for r in RunState.load(self.root / 'results.xlsx').results], [1])
        e.create_excel_workbook(self.root / 'unrelated.xlsx', self.config['prompts'])
        with self.assertRaises(ValueError):
            RunState.load(self.root / 'unrelated.xlsx')

    def test_excel_mismatch_rejected_without_overwriting(self):
        self.run_engine()
        folder = next(self.root.glob('GPT*'))
        excel = next(folder.glob('*.xlsx'))
        before = excel.read_bytes()
        self.config['prompts'] = ['changed', 'P2']
        self.assertEqual(self.run_engine(excel), (2, []))
        self.assertEqual(excel.read_bytes(), before)

    def test_embedded_large_unicode_payload_survives_excel_cell_limit(self):
        result = self.result(1)
        result.reference_links = ['https://example.com/' + 'đường-dẫn-' * 10000]
        state = RunState(self.root, self.config, 'results.xlsx', [result])
        book, _ = e.create_excel_workbook(self.root / 'results.xlsx', self.config['prompts'], save_initial=False)
        book._gpt_resume_state = state
        save_workbook(book, self.root / 'results.xlsx')
        self.assertEqual(RunState.load(self.root / 'results.xlsx').results[0].reference_links, result.reference_links)

    def test_atomic_excel_failure_preserves_previous_excel(self):
        path = self.root / 'results.xlsx'
        book, _ = e.create_excel_workbook(path, self.config['prompts'])
        before = path.read_bytes()
        with patch('features.chatgpt_checker.resume.os.replace', side_effect=OSError('locked Excel')):
            with self.assertRaises(OSError):
                save_workbook(book, path)
        self.assertEqual(path.read_bytes(), before)

    def test_invalid_image_link_is_pending(self):
        result = self.result(1)
        result.image_url = 'not a URL'
        self.assertFalse(successful(result))


class ResumeUiTests(unittest.TestCase):
    def test_resume_excel_picker_waits_for_start_and_passes_file(self):
        os.environ['QT_QPA_PLATFORM'] = 'offscreen'
        from PySide6.QtWidgets import QApplication
        from features.chatgpt_checker.page import ChatGPTCheckerPage
        app = QApplication.instance() or QApplication([])
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1]) as tmp:
            with patch.object(ChatGPTCheckerPage, '_load_settings'), patch.object(ChatGPTCheckerPage, 'refresh_profiles'):
                page = ChatGPTCheckerPage()
            selected = str(Path(tmp) / 'results.xlsx')
            page.workspace_picker.setText(tmp)
            page.keyword_list_editor.set_values(['brand'])
            with patch('features.chatgpt_checker.page.QFileDialog.getOpenFileName', return_value=(selected, 'Excel (*.xlsx)')), \
                 patch.object(page.runner, 'start') as start, \
                 patch.object(page, '_validate', return_value=(True, '')), \
                 patch.object(page, '_save_settings'), patch.object(page, '_estimate_prompt_count', return_value=2), \
                 patch.object(page, '_prepare_realtime_files'):
                page.resume_picker.button.click()
                start.assert_not_called()
                page.start_button.click()
                args = start.call_args.args[1]
                self.assertEqual(args[args.index('--resume') + 1], str(Path(selected).resolve()))
                self.assertFalse(page.resume_picker.isEnabled())
                page._set_configuration_locked(False)
                page.resume_picker.setText('')
                page.start_button.click()
                self.assertNotIn('--resume', start.call_args.args[1])
            self.assertFalse(hasattr(page, 'resume_button'))
            page.close()
            page.deleteLater()
            app.processEvents()


if __name__ == '__main__':
    unittest.main()
