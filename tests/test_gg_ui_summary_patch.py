"""Regression coverage for input keywords, output grouping, old checkpoint, stitched image."""
from __future__ import annotations
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl import Workbook,load_workbook
from PIL import Image
from features.gemini_grok_checker import engine
from features.gemini_grok_checker.gpt_style_capture import compose_browser_bar_and_viewport

class KeywordUiEngineTests(unittest.TestCase):
    def test_multi_keyword_direct_ui_without_excel_keyword_column(self):
        with tempfile.TemporaryDirectory() as d:
            file=Path(d)/'prompts.xlsx'
            book=Workbook();ws=book.active
            ws.append(['Prompt']); ws.append(['Câu hỏi 1']);ws.append(['Câu hỏi 2']);book.save(file)
            values=['MB Bank','ngân hàng số', 'Mb Bank', 'thẻ, ưu đãi']
            jobs=engine.load_jobs(file,'',2,1,2,['gemini','grok'],values)
            self.assertEqual(len(jobs),4)
            self.assertTrue(all(job.keywords==('MB Bank','ngân hàng số','Mb Bank','thẻ, ưu đãi') for job in jobs))
            self.assertEqual([j.provider for j in jobs],['gemini','grok']*2)

    def test_summary_result_and_resume(self):
        with tempfile.TemporaryDirectory() as d:
            target=Path(d)/'out.xlsx'
            jobs=[engine.Job(2,'Q1',('MB',),p) for p in ('gemini','grok')]+[engine.Job(5,'Q2',('MB',),p) for p in ('gemini','grok')]
            out=engine.ExcelCheckpoint(target,jobs)
            out.update(jobs[0],profile='AI User 01',status='Xuất hiện',count=3,images=['c:/gemini.png'],remote_images=['https://ibb.co/example'],capture_status='Đã xác minh')
            out.update(jobs[1],profile='AI User 02',status='Không xuất hiện',count=0,images=['c:/grok.png'],capture_status='Đã xác minh')
            out.update(jobs[2],profile='AI User 03',status='Timeout',error='Timeout')
            wb=load_workbook(target)
            self.assertEqual(wb.active.title,'Tong_hop')
            ws=wb['Tong_hop']
            self.assertEqual(ws.max_row,3)
            self.assertEqual(ws['D2'].value,'1. Xuất hiện')
            self.assertEqual(ws['G2'].value,'1. Không xuất hiện')
            self.assertEqual(ws['C2'].value,'1. https://ibb.co/example')
            self.assertEqual(ws['F2'].value,'1. c:/grok.png')
            self.assertEqual(ws['D3'].value,'1. Timeout')
            self.assertIsNone(ws['G3'].value)
            self.assertEqual(wb['Results'].max_row,5)
            wb.close()
            engine.ExcelCheckpoint(target,jobs,resume=True).update(jobs[2],profile='AI User 03',status='Xuất hiện',count=1)
            wb=load_workbook(target)
            self.assertEqual(wb['Tong_hop']['D3'].value,'1. Xuất hiện')
            self.assertIsNone(wb['Tong_hop']['G3'].value)
            wb.close()

    def test_legacy_resume_creates_summary_and_keeps_detail(self):
        with tempfile.TemporaryDirectory() as d:
            target=Path(d)/'legacy.xlsx'
            jobs=[engine.Job(2,'Q1',('MB',),'gemini')]
            out=engine.ExcelCheckpoint(target,jobs)
            out.update(jobs[0],profile='AI User 01',status='Timeout',error='timeout')
            # Simulate a checkpoint from the old release.
            book=load_workbook(target);del book['Tong_hop'];book.active=0;book.save(target);book.close()
            recovered=engine.ExcelCheckpoint(target,jobs,resume=True)
            self.assertEqual(recovered.summary['D2'].value,'1. Timeout')
            recovered.book.close()
            book=load_workbook(target)
            self.assertEqual(book['Results']['G2'].value,'Timeout')
            self.assertEqual(book['Tong_hop']['D2'].value,'1. Timeout')
            book.close()

    def test_stitched_image_excludes_uncaptured_browser_notification(self):
        # Genuine URL bar + WebDriver page; no intervening synthetic infobar.
        header=Image.new('RGB',(600,60),'blue')
        viewport=Image.new('RGB',(600,400),'white')
        result=compose_browser_bar_and_viewport(header,viewport)
        self.assertEqual(result.size,(600,460))
        self.assertEqual(result.getpixel((200,50)),(0,0,255))
        self.assertEqual(result.getpixel((200,61)),(255,255,255))
        result.close()

    def test_worker_complete_ui_keyword_and_two_provider_columns(self):
        import contextlib
        from argparse import Namespace
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as d:
            base=Path(d)
            xlsx=base/'one_prompt_col.xlsx'
            book=Workbook();ws=book.active
            ws.append(['Prompt']);ws.append(['Câu hỏi 1']);ws.append(['Câu hỏi 2']);book.save(xlsx)
            output=base/'result.xlsx'
            picture=base/'verified.png'
            image=Image.new('RGB',(640,480),'white')
            from PIL import ImageDraw
            ImageDraw.Draw(image).rectangle((20,20,220,80),outline='red',width=5)
            image.save(picture);image.close()
            events=[]
            class Driver:
                def quit(self):pass
            def batch(driver,jobs,profile,output_book,*remaining):
                events.extend([j.provider for j in jobs])
                for j in jobs:
                    output_book.update(j,profile=profile.name,status='Xuất hiện' if j.provider=='gemini' else 'Không xuất hiện',
                                       count=2 if j.provider=='gemini' else 0,
                                       images=[str(picture)],capture_status='Đã xác minh')
            args=Namespace(input=str(xlsx),output=str(output),profile_root=str(base/'profiles'),
                           sheet='',start_row=2,prompt_col=1,keyword_col=2,
                           keyword_value=['MB Bank','thẻ'],providers='grok,gemini',profiles='1',tabs=2,
                           stop_file='',resume=False)
            with contextlib.redirect_stdout(io.StringIO()),patch.object(engine,'make_driver',return_value=Driver()),patch.object(engine,'run_batch',new=batch):
                self.assertEqual(engine.run_checks(args),0)
            self.assertEqual(events,['gemini','gemini','grok','grok'])
            wb=load_workbook(output)
            self.assertEqual(wb.active.title,'Tong_hop')
            self.assertEqual([wb.active[f'D{i}'].value for i in (2,3)],['1. Xuất hiện']*2)
            self.assertEqual([wb.active[f'G{i}'].value for i in (2,3)],['1. Không xuất hiện']*2)
            self.assertEqual(wb['Results']['D2'].value,'MB Bank, thẻ')
            wb.close()

    def test_new_command_line_keyword_args(self):
        args=engine.make_parser().parse_args(['--keyword-value','MB Bank','--keyword-value','thẻ tín dụng'])
        self.assertEqual(args.keyword_value,['MB Bank','thẻ tín dụng'])

if __name__=='__main__':unittest.main()
