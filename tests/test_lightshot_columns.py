from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from openpyxl import Workbook
from features.lightshot_downloader import engine as e


class ColumnTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.root=Path(self.temp.name)
        self.path=self.root/'input.xlsx'
        b=Workbook();b.active.title='Bỏ qua';b.active.append(['Other'])
        s=b.create_sheet('Dữ liệu');s.append(['STT','ChatGPT','Ghi chú','Câu hỏi'])
        s.append([1,'1. https://prnt.sc/a\n2. https://prnt.sc/b','https://wrong.test','Nội dung prompt'])
        s.append([2,'https://prnt.sc/c','','Prompt 2'])
        b.save(self.path);b.close()

    def test_nonstandard_reordered_columns_and_named_sheet(self):
        tasks=e.read_tasks(self.path,'Dữ liệu','D','B',2)
        self.assertEqual([t['url'] for t in tasks],['https://prnt.sc/a','https://prnt.sc/b','https://prnt.sc/c'])
        self.assertEqual(tasks[0]['prompt'],'Nội dung prompt')
        self.assertEqual([t['check'] for t in tasks],[1,2,1])

    def test_start_row_can_skip_rows_or_include_headerless_first_row(self):
        self.assertEqual(len(e.read_tasks(self.path,'Dữ liệu',4,2,3)),1)
        b=Workbook();b.active.append(['First prompt','https://prnt.sc/a']);b.save(self.path);b.close()
        self.assertEqual(e.read_tasks(self.path,'Sheet',1,2,1)[0]['prompt'],'First prompt')

    def test_invalid_mapping_is_rejected(self):
        for args in [('Missing',4,2,2),('Dữ liệu',2,2,2),('Dữ liệu',9,2,2),
                     ('Dữ liệu',4,None,2),('Dữ liệu',4,2,0)]:
            with self.subTest(args=args),self.assertRaises(ValueError):e.read_tasks(self.path,*args)

    def test_column_labels_include_letters_and_headers(self):
        info=e.inspect_workbook(self.path)
        self.assertEqual(info[1]['name'],'Dữ liệu')
        self.assertEqual(info[1]['columns'][3]['label'],'D — Câu hỏi')
        self.assertEqual(info[1]['rows'],3)

    def test_cli_forwards_explicit_mapping(self):
        with patch.object(e,'run',return_value=0) as run:
            self.assertEqual(e.main(['--excel',str(self.path),'--output',str(self.root),
                '--sheet','Dữ liệu','--prompt-column','D','--image-column','B','--start-row','3']),0)
        self.assertEqual(run.call_args.kwargs,dict(sheet_name='Dữ liệu',prompt_column='D',image_column='B',start_row=3,resume=None,retry_failed=False))

    def test_ui_sheet_selection_and_worker_flags(self):
        from PySide6.QtWidgets import QApplication
        from features.lightshot_downloader.page import LightshotDownloaderPage
        app=QApplication.instance() or QApplication([])
        page=LightshotDownloaderPage()
        page.excel_edit.setText(str(self.path));page._reload_columns()
        page.sheet_combo.setCurrentIndex(page.sheet_combo.findData('Dữ liệu'))
        self.assertEqual(page.prompt_column_combo.currentData(),4)
        self.assertEqual(page.image_column_combo.currentData(),2)
        page.start_row_spin.setValue(3)
        page.output_edit.setText(str(self.root/'images'))
        with patch.object(page.settings,'set_value'),patch.object(page.runner,'start') as launch:
            page.start_run()
        args=launch.call_args.args[1]
        for flag,value in [('--sheet','Dữ liệu'),('--prompt-column','4'),('--image-column','2'),('--start-row','3')]:
            self.assertEqual(args[args.index(flag)+1],value)
        self.assertFalse(page.sheet_combo.isEnabled())
        page._on_finished(0);page.close()

    def test_ui_manual_choices_are_not_reset_on_start(self):
        from PySide6.QtWidgets import QApplication
        from features.lightshot_downloader.page import LightshotDownloaderPage
        app=QApplication.instance() or QApplication([])
        page=LightshotDownloaderPage()
        page.excel_edit.setText(str(self.path));page._reload_columns()
        page.sheet_combo.setCurrentIndex(1)
        page.prompt_column_combo.setCurrentIndex(0)
        page.image_column_combo.setCurrentIndex(2)
        page.output_edit.setText(str(self.root/'images'))
        with patch.object(page.settings,'set_value'),patch.object(page.runner,'start') as launch:
            page.start_run()
        args=launch.call_args.args[1]
        self.assertEqual(args[args.index('--prompt-column')+1],'1')
        self.assertEqual(args[args.index('--image-column')+1],'3')
        page._on_finished(0);page.close()


if __name__=='__main__':unittest.main()
