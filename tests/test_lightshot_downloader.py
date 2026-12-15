import contextlib
import io
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from openpyxl import Workbook
from PIL import Image
from features.lightshot_downloader import engine as e


class DownloadTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)
        stream=io.BytesIO();Image.new('RGB',(12,8),'blue').save(stream,'PNG');self.png=stream.getvalue()

    def excel(self,rows):
        book=Workbook();sheet=book.active;sheet.title='Kết quả'
        sheet.append(['Prompt','URL ảnh','Link nguồn'])
        for row in rows:sheet.append(row)
        hidden=book.create_sheet('_ChatGPT_Resume');hidden.sheet_state='hidden'
        hidden.append(['Prompt','URL ảnh']);hidden.append(['ignore','https://prnt.sc/ignore'])
        path=self.root/'input.xlsx';book.save(path);book.close();return path

    def test_extracts_only_image_column_and_preserves_check_numbers(self):
        path=self.excel([['Prompt A','1. https://prnt.sc/a\n\n3. https://prnt.sc/b','https://wrong.example'],
                         ['Prompt B','Không có URL','']])
        tasks=e.read_tasks(path)
        self.assertEqual([(t['check'],t['url']) for t in tasks],[(1,'https://prnt.sc/a'),(3,'https://prnt.sc/b'),(0,'')])

    def test_hyperlinks_and_formula_are_read_without_evaluation(self):
        path=self.excel([['A','=HYPERLINK("https://prnt.sc/a","Ảnh")','']])
        self.assertEqual(e.read_tasks(path)[0]['url'],'https://prnt.sc/a')

    def test_missing_headers_fail_clearly(self):
        path=self.excel([])
        with self.assertRaisesRegex(ValueError,'không có prompt'):e.read_tasks(path)
        book=Workbook();book.active.append(['Other']);book.save(path);book.close()
        with self.assertRaisesRegex(ValueError,'hai cột'):e.read_tasks(path)

    def test_names_are_windows_safe_and_keep_vietnamese(self):
        self.assertEqual(e.safe_name('Câu hỏi / MB?'),'Câu hỏi _ MB_')
        self.assertEqual(e.safe_name('CON'),'_CON')
        self.assertNotIn('/',e.safe_name('../../test'))
        self.assertLessEqual(len(e.safe_name('a'*200)),60)

    def test_lightshot_page_resolves_image_and_validates_bytes(self):
        page=b'<html><img id="screenshot-image" src="https://img.lightshot.app/a.png"></html>'
        with patch.object(e,'fetch',side_effect=[(page,'text/html','https://prnt.sc/a'),(self.png,'image/png','x')]) as fetch:
            raw,ext=e.download(Mock(),'https://prnt.sc/a')
        self.assertEqual((raw,ext),(self.png,'.png'))
        self.assertEqual(fetch.call_args.args[1:3],('https://img.lightshot.app/a.png','https://prnt.sc/a'))

    def test_ibb_og_and_direct_images_supported(self):
        page=b'<meta content="https://i.ibb.co/a.png" property="og:image">'
        with patch.object(e,'fetch',side_effect=[(page,'text/html','https://ibb.co/a'),(self.png,'image/png','x')]):
            self.assertEqual(e.download(Mock(),'https://ibb.co/a')[1],'.png')
        with patch.object(e,'fetch',return_value=(self.png,'image/png','x')):
            self.assertEqual(e.download(Mock(),'https://i.ibb.co/a.png')[0],self.png)

    def test_invalid_html_and_logo_are_not_saved_as_image(self):
        for raw in [b'<html>Deleted</html>',b'<meta property="og:image" content="https://prnt.sc/logo.png">',b'not an image']:
            with patch.object(e,'fetch',return_value=(raw,'text/html','https://prnt.sc/a')):
                with self.assertRaises(Exception):e.download(Mock(),'https://prnt.sc/a')

    def test_rate_limit_stops_without_retry(self):
        response=Mock(status_code=429);response.__enter__=Mock(return_value=response);response.__exit__=Mock(return_value=False)
        session=Mock();session.get.return_value=response
        with self.assertRaises(e.DownloadPaused):e.fetch(session,'https://prnt.sc/a')
        session.get.assert_called_once()

    def test_download_folders_collision_protection_and_error_report(self):
        path=self.excel([['Tên prompt','1. https://prnt.sc/a\n2. https://prnt.sc/b',''],['Tên prompt','https://prnt.sc/c',''],['Không link','','']])
        with patch.object(e,'download',return_value=(self.png,'.png')),patch.object(e,'emit') as emit:
            code=e.run(path,self.root/'output')
        self.assertEqual(code,0)
        images=list((self.root/'output').rglob('*.png'));self.assertEqual(len(images),3)
        self.assertEqual(len(set(p.parent for p in images)),2)
        self.assertTrue(all('Tên prompt' in p.name and 'Tên prompt' in p.parent.name for p in images))
        report=next((self.root/'output').rglob('ket_qua_tai_anh.csv')).read_text(encoding='utf-8-sig')
        self.assertIn('Prompt không có URL',report)
        self.assertEqual(emit.call_args.kwargs['success'],3)
        self.assertEqual(emit.call_args.kwargs['failed'],0)
        self.assertEqual(emit.call_args.kwargs['no_link'],1)

    def test_stop_preserves_remaining_count(self):
        path=self.excel([['P','https://prnt.sc/a','']]);stop=self.root/'stop';stop.touch()
        with patch.object(e,'download') as download,patch.object(e,'emit') as emit:
            self.assertEqual(e.run(path,self.root/'output',stop),2)
        download.assert_not_called()
        self.assertEqual(emit.call_args.kwargs['pending'],1)

    def test_ui_uses_worker_and_handles_progress(self):
        from PySide6.QtWidgets import QApplication
        from features.lightshot_downloader.page import LightshotDownloaderPage
        app=QApplication.instance() or QApplication([])
        page=LightshotDownloaderPage();path=self.excel([['P','https://prnt.sc/a','']])
        page.excel_edit.setText(str(path));page.output_edit.setText(str(self.root/'output'))
        with patch.object(page.settings,'set_value'),patch.object(page.runner,'start') as start:
            page.start_run()
        self.assertEqual(start.call_args.kwargs['worker_marker'],'--lightshot-worker')
        self.assertFalse(page.start_button.isEnabled())
        page._log_path.write_text(e.EVENT_PREFIX+json.dumps(dict(event='started',output=str(self.root),total=10))+'\n'+
            e.EVENT_PREFIX+json.dumps(dict(event='finished',success=8,failed=2,pending=0,stopped=False))+'\n',encoding='utf-8')
        page._on_finished(1)
        self.assertIn('Đã tải 8',page.status.text())
        self.assertTrue(page.start_button.isEnabled())
        page.close()


if __name__=='__main__':unittest.main()
