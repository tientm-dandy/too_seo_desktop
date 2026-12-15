import io,json,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl import Workbook
from PIL import Image
from features.lightshot_downloader import engine as e

class CategoryTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name);self.excel=self.root/'input.xlsx'
        b=Workbook();s=b.active;s.append(['Prompt','URL ảnh'])
        s.append(['Missing','Không có URL']);s.append(['Broken','https://prnt.sc/broken'])
        s.append(['Good','https://prnt.sc/good']);b.save(self.excel);b.close()
        buf=io.BytesIO();Image.new('RGB',(4,4),'blue').save(buf,'PNG');self.png=buf.getvalue()

    def initial(self):
        def download(session,url):
            if 'broken' in url:raise ValueError('HTTP 404')
            return self.png,'.png'
        with patch.object(e,'download',side_effect=download) as get,patch.object(e,'emit') as events:
            code=e.run(self.excel,self.root/'out')
        return next((self.root/'out').glob('Anh_*')),code,get,events

    def test_missing_is_not_network_failure_or_pending(self):
        folder,code,get,events=self.initial()
        self.assertEqual(code,1);self.assertEqual(get.call_count,2)
        final=events.call_args.kwargs
        self.assertEqual((final['success'],final['failed'],final['no_link'],final['pending']),(1,1,1,0))
        records=json.loads((folder/'resume_download.json').read_text(encoding='utf-8'))['records']
        self.assertEqual([r['status'] for r in records],['Không có link','Lỗi','Đã tải'])
        self.assertEqual(records[0]['attempts'],0)
        self.assertIn('Không có link',(folder/'ket_qua_tai_anh.csv').read_text(encoding='utf-8-sig'))

    def test_numbered_missing_checks_in_mixed_cell_are_counted(self):
        b=Workbook();s=b.active;s.append(['Prompt','URL ảnh'])
        s.append(['P','1. https://prnt.sc/good\n2. Không có URL\n3. Không có link; ảnh lưu cục bộ: images/a.png'])
        b.save(self.excel);b.close()
        tasks=e.read_tasks(self.excel)
        self.assertEqual([(t['check'],t['url']) for t in tasks],[(1,'https://prnt.sc/good'),(2,''),(3,'')])
        with patch.object(e,'download',return_value=(self.png,'.png')) as get,patch.object(e,'emit') as events:
            e.run(self.excel,self.root/'out')
        self.assertEqual(get.call_count,1)
        self.assertEqual(events.call_args.kwargs['no_link'],2)
        self.assertEqual(events.call_args.kwargs['failed'],0)

    def test_retry_only_attempts_real_errors(self):
        folder,_,_,_=self.initial()
        with patch.object(e,'download',return_value=(self.png,'.png')) as get,patch.object(e,'emit') as events:
            self.assertEqual(e.run(None,None,resume=folder,retry_failed=True),0)
        self.assertEqual(get.call_count,1)
        self.assertEqual(get.call_args.args[1],'https://prnt.sc/broken')
        self.assertEqual(events.call_args.kwargs['no_link'],1)
        self.assertEqual(events.call_args.kwargs['failed'],0)

    def test_old_checkpoint_error_without_url_is_reclassified(self):
        folder,_,_,_=self.initial();p=folder/'resume_download.json'
        state=json.loads(p.read_text(encoding='utf-8'));state['records'][0]['status']='Lỗi'
        p.write_text(json.dumps(state),encoding='utf-8')
        with patch.object(e,'download',return_value=(self.png,'.png')) as get,patch.object(e,'emit'):
            e.run(None,None,resume=folder)
        self.assertEqual(get.call_count,1)
        self.assertEqual(json.loads(p.read_text(encoding='utf-8'))['records'][0]['status'],'Không có link')

    def test_legacy_csv_is_reclassified(self):
        folder,_,_,_=self.initial();(folder/'resume_download.json').unlink()
        p=folder/'ket_qua_tai_anh.csv';s=p.read_text(encoding='utf-8-sig').replace('Không có link','Lỗi');p.write_text(s,encoding='utf-8-sig')
        with patch.object(e,'download',return_value=(self.png,'.png')) as get,patch.object(e,'emit') as events:
            e.run(self.excel,None,resume=folder)
        self.assertEqual(get.call_count,1)
        self.assertEqual(events.call_args.kwargs['no_link'],1)

    def test_ui_has_separate_categories_and_totals(self):
        from PySide6.QtWidgets import QApplication
        from features.lightshot_downloader.page import LightshotDownloaderPage
        app=QApplication.instance() or QApplication([]);page=LightshotDownloaderPage()
        missing=dict(status='Không có link',row=2,prompt='Missing',check=0,url='',file='',error='Không có URL')
        failed=dict(status='Lỗi',row=3,prompt='Broken',check=1,url='https://prnt.sc/x',file='',error='HTTP 404')
        page._append_record(missing);page._append_record(failed)
        self.assertIn('Missing',page.no_link_log.toPlainText());self.assertNotIn('Broken',page.no_link_log.toPlainText())
        self.assertIn('HTTP 404',page.error_log.toPlainText());self.assertNotIn('Missing',page.error_log.toPlainText())
        page._log_path=self.root/'events.log'
        page._log_path.write_text(e.EVENT_PREFIX+json.dumps(dict(event='finished',success=560,no_link=4,failed=2,pending=0,stopped=False))+'\n',encoding='utf-8')
        page._read_log()
        self.assertIn('Không có link 4',page.status.text());self.assertIn('Lỗi tải 2',page.status.text())
        page.close()

class KeywordRemovalTests(unittest.TestCase):
    def test_module_removed_and_worker_disabled(self):
        import app
        root=Path(app.__file__).parent
        self.assertFalse((root/'features/keyword_checker').exists())
        self.assertEqual(app.run_engine_worker(),2)

    def test_shared_controls_behaviour_unchanged(self):
        from PySide6.QtWidgets import QApplication
        from ui.checker_controls import PathPicker,PlainValueListEditor,StatCard
        app=QApplication.instance() or QApplication([])
        picker=PathPicker('dir');picker.setText('E:/abc');self.assertEqual(picker.text(),'E:/abc')
        editor=PlainValueListEditor('K','Thêm');editor.set_values(['A','B','A']);self.assertEqual(editor.values(),['A','B'])
        card=StatCard('Total');card.set_value(7);self.assertEqual(card.value_label.text(),'7')
        picker.close();editor.close();card.close()

if __name__=='__main__':unittest.main()
