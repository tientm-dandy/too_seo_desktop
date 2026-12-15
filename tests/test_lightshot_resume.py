import io
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest.mock import patch
from PIL import Image
from openpyxl import Workbook
from features.lightshot_downloader import engine as e
from features.lightshot_downloader.resume import CHECKPOINT, folder_lock


class ResumeTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name);self.excel=self.root/'input.xlsx'
        book=Workbook();s=book.active;s.append(['Prompt','URL ảnh'])
        for i in range(3):s.append([f'P{i}',f'https://prnt.sc/{i}'])
        book.save(self.excel);book.close()
        stream=io.BytesIO();Image.new('RGB',(4,4),'blue').save(stream,'PNG');self.png=stream.getvalue()
        self.events=patch.object(e,'emit').start();self.addCleanup(patch.stopall)

    def initial(self,fail=False,stop=False):
        calls=[]
        def download(session,url):
            calls.append(url)
            if len(calls)==2 and stop:raise KeyboardInterrupt()
            if len(calls)==2 and fail:raise ValueError('temporary image error')
            return self.png,'.png'
        with patch.object(e,'download',side_effect=download):
            if stop:
                with self.assertRaises(KeyboardInterrupt):e.run(self.excel,self.root/'output')
            else:e.run(self.excel,self.root/'output')
        return next((self.root/'output').glob('Anh_*'))

    def test_resume_after_interrupt_skips_completed_image(self):
        folder=self.initial(stop=True)
        with patch.object(e,'download',return_value=(self.png,'.png')) as download:
            self.assertEqual(e.run(None,None,resume=folder),0)
        self.assertEqual([c.args[1] for c in download.call_args_list],['https://prnt.sc/1','https://prnt.sc/2'])
        self.assertEqual(len(list(folder.rglob('*.png'))),3)
        self.assertEqual(len(list((self.root/'output').glob('Anh_*'))),1)

    def test_retry_only_errors_preserves_success_and_attempt_history(self):
        folder=self.initial(fail=True)
        state=json.loads((folder/CHECKPOINT).read_text(encoding='utf-8'))
        original=(folder/state['records'][0]['file']).stat().st_mtime_ns
        with patch.object(e,'download',return_value=(self.png,'.png')) as download:
            self.assertEqual(e.run(None,None,resume=folder,retry_failed=True),0)
        self.assertEqual(download.call_count,1)
        self.assertEqual(download.call_args.args[1],'https://prnt.sc/1')
        self.assertEqual((folder/state['records'][0]['file']).stat().st_mtime_ns,original)
        state=json.loads((folder/CHECKPOINT).read_text(encoding='utf-8'))
        self.assertEqual([h['status'] for h in state['records'][1]['history']],['Lỗi','Đã tải'])

    def test_retry_only_errors_leaves_pending_untouched(self):
        with patch.object(e,'download',side_effect=e.DownloadPaused('429')):
            e.run(self.excel,self.root/'output')
        folder=next((self.root/'output').glob('Anh_*'))
        with patch.object(e,'download',return_value=(self.png,'.png')) as download:
            e.run(None,None,resume=folder,retry_failed=True)
        self.assertEqual(download.call_count,1)
        self.assertEqual(self.events.call_args.kwargs['pending'],2)

    def test_corrupt_or_missing_success_image_is_repaired(self):
        folder=self.initial()
        state=json.loads((folder/CHECKPOINT).read_text(encoding='utf-8'))
        (folder/state['records'][0]['file']).write_bytes(b'corrupt')
        (folder/state['records'][1]['file']).unlink()
        with patch.object(e,'download',return_value=(self.png,'.png')) as download:
            e.run(None,None,resume=folder)
        self.assertEqual(download.call_count,2)

    def test_moved_folder_and_missing_original_excel_can_resume(self):
        folder=self.initial(fail=True)
        moved=self.root/'moved';shutil.move(str(folder),moved);self.excel.unlink()
        with patch.object(e,'download',return_value=(self.png,'.png')) as download:
            self.assertEqual(e.run(None,None,resume=moved),0)
        self.assertEqual(download.call_count,1)

    def test_valid_file_committed_before_checkpoint_is_not_downloaded_twice(self):
        folder=self.initial()
        state=json.loads((folder/CHECKPOINT).read_text(encoding='utf-8'))
        state['records'][1]['status']='Đang tải'
        (folder/CHECKPOINT).write_text(json.dumps(state),encoding='utf-8')
        with patch.object(e,'download') as download:e.run(None,None,resume=folder)
        download.assert_not_called()

    def test_legacy_csv_import_skips_existing_files(self):
        folder=self.initial(fail=True);(folder/CHECKPOINT).unlink()
        with patch.object(e,'download',return_value=(self.png,'.png')) as download:
            self.assertEqual(e.run(self.excel,None,resume=folder),0)
        self.assertEqual(download.call_count,1)
        self.assertTrue((folder/CHECKPOINT).is_file())

    def test_legacy_wrong_excel_rejected_without_download(self):
        folder=self.initial();(folder/CHECKPOINT).unlink()
        book=Workbook();book.active.append(['Prompt','URL ảnh']);book.active.append(['Wrong','https://prnt.sc/x'])
        book.save(self.excel);book.close()
        with patch.object(e,'download') as download,self.assertRaisesRegex(ValueError,'không khớp'):
            e.run(self.excel,None,resume=folder)
        download.assert_not_called()

    def test_checkpoint_path_traversal_rejected(self):
        folder=self.initial();state=json.loads((folder/CHECKPOINT).read_text(encoding='utf-8'))
        state['records'][0]['file']='../outside.png'
        (folder/CHECKPOINT).write_text(json.dumps(state),encoding='utf-8')
        with self.assertRaises(ValueError):e.run(None,None,resume=folder)

    def test_same_folder_cannot_run_concurrently(self):
        folder=self.initial()
        with folder_lock(folder),self.assertRaisesRegex(ValueError,'tiến trình'):
            e.run(None,None,resume=folder)

    def test_resume_ui_does_not_require_excel(self):
        from PySide6.QtWidgets import QApplication
        from features.lightshot_downloader.page import LightshotDownloaderPage
        app=QApplication.instance() or QApplication([])
        folder=self.initial(fail=True);page=LightshotDownloaderPage()
        page.excel_edit.clear();page.resume_edit.setText(str(folder))
        with patch.object(page.settings,'set_value'),patch.object(page.runner,'start') as launch:
            page._start_resume(True)
        args=launch.call_args.args[1]
        self.assertIn('--resume',args);self.assertIn('--retry-failed',args)
        self.assertNotIn('--excel',args)
        self.assertFalse(page.resume_button.isEnabled())
        page._on_finished(0);page.close()


if __name__=='__main__':unittest.main()
