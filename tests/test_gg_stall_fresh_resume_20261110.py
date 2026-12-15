"""Regression for frozen Gemini streams and fresh-conversation Resume.

No network access, real Perplexity/Gemini session, or Chrome account required.
"""
import contextlib
import io
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path
from unittest.mock import patch
from PIL import Image, ImageDraw
from openpyxl import Workbook, load_workbook
from features.gemini_grok_checker import engine


class VirtualTime:
    def __init__(self): self.now=0.0
    def monotonic(self): return self.now
    def sleep(self, seconds): self.now+=max(.5,seconds)


class FrozenStreamTests(unittest.TestCase):
    def snap(self, *, complete=False):
        return {'count':1,'items':[{'id':'answer_new','text':'Nội dung Gemini đứng yên',
                'root':'answer-root','complete':complete}],
                'generating':True,'busy':True,'toolActive':False,
                'composerReady':True,'composerEmpty':True}

    def test_stalled_generation_times_out_not_absent_without_waiting_full_180(self):
        clock=VirtualTime();previous={'count':0,'items':[]};events=[]
        with patch.object(engine.time,'monotonic',clock.monotonic), \
             patch.object(engine.time,'sleep',clock.sleep), \
             patch.object(engine,'is_login_page',return_value=False), \
             patch.object(engine,'snapshot',return_value=self.snap()), \
             patch.object(engine,'log',side_effect=lambda *a: events.append(' '.join(map(str,a)))):
            state,answer,root=engine.wait_answer(object(),'gemini',previous,None,timeout=180)
        self.assertEqual(state,'Timeout')
        self.assertIn('Nội dung Gemini',answer)
        self.assertEqual(root,'answer-root')
        self.assertLess(clock.now,70)
        self.assertEqual(previous['_diagnostic']['reason'],'GENERATION_STALLED')
        self.assertTrue(any('"stable_seconds": 1' in event or '"stable_seconds": 10' in event for event in events))

    def test_explicit_copy_action_overrides_stale_page_busy(self):
        clock=VirtualTime()
        with patch.object(engine.time,'monotonic',clock.monotonic), \
             patch.object(engine.time,'sleep',clock.sleep), \
             patch.object(engine,'is_login_page',return_value=False), \
             patch.object(engine,'snapshot',return_value=self.snap(complete=True)), \
             patch.object(engine,'log'):
            state,answer,root=engine.wait_answer(object(),'gemini',{'count':0,'items':[]},None,timeout=180)
        self.assertEqual(state,'Hoàn tất')
        self.assertGreaterEqual(clock.now,engine.EXPLICIT_COMPLETE_STABLE_SECONDS)

    def test_stalled_stream_does_not_repeat_wait_on_same_dead_tab(self):
        job=engine.Job(195,'P',('MB',),'gemini',3)
        previous={'_diagnostic':{'reason':'GENERATION_STALLED'}}
        class Driver:
            current_url='https://gemini.google.com/app/test'
            class Switch:
                def window(self,*_): pass
            switch_to=Switch()
        with patch.object(engine,'wait_answer',return_value=('Timeout','partial',None)) as wait:
            result=engine.run_job(Driver(),job,previous,'tab',engine.get_profile(Path.cwd(),1),Path.cwd(),None,'')
        self.assertEqual(wait.call_count,1)
        self.assertEqual(result['status'],'Timeout')


class FreshResumeTests(unittest.TestCase):
    def test_fresh_attempt_clears_old_url_answer_image_and_keeps_valid(self):
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder)
            jobs=[engine.Job(2,'Prompt ổn',('MB',),'gemini'),
                  engine.Job(3,'Prompt bị treo',('MB',),'gemini')]
            workbook=engine.ExcelCheckpoint(root/'out.xlsx',jobs)
            image=root/'ok.png'
            with Image.new('RGB',(640,480),'white') as im:
                ImageDraw.Draw(im).rectangle((20,20,220,150),fill='red')
                im.save(image)
            workbook.update(jobs[0],profile='AI User 01',status='Xuất hiện',answer='MB',
                            images=[str(image)],capture_status='Đã xác minh')
            workbook.update(jobs[1],profile='AI User 01',status='Timeout',
                            answer='VĂN BẢN CŨ',images=['bad.png'],
                            conversation_url='https://gemini.google.com/app/old',error='Stalled')
            self.assertEqual(workbook.pending(),[jobs[1]])
            workbook.begin_fresh_attempt(jobs[1],profile='AI User 02')
            row=workbook.positions[jobs[1].key]
            self.assertEqual(workbook.sheet.cell(row,7).value,'Chưa gửi')
            self.assertIsNone(workbook.sheet.cell(row,10).value)
            self.assertIsNone(workbook.sheet.cell(row,13).value)
            self.assertIsNone(workbook.sheet.cell(row,20).value)
            self.assertEqual(workbook.sheet.cell(row,22).value,'NOT_SENT')
            history=(root/'out_resume_history.jsonl').read_text(encoding='utf-8')
            self.assertIn('https://gemini.google.com/app/old',history)
            self.assertEqual(workbook.sheet.cell(workbook.positions[jobs[0].key],7).value,'Xuất hiện')
            with self.assertRaises(ValueError):
                workbook.begin_fresh_attempt(jobs[0],profile='AI User 02')

    def test_resume_scheduler_submits_fresh_and_replaces_failed_rows(self):
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder);input_path=root/'input.xlsx';output=root/'report.xlsx'
            book=Workbook();book.active.append(['Prompt']);book.active.append(['A']);book.active.append(['B']);book.save(input_path)
            jobs=[engine.Job(2,'A',('MB',),'gemini'),engine.Job(3,'B',('MB',),'gemini')]
            cp=engine.ExcelCheckpoint(output,jobs)
            image=root/'ok.png'
            with Image.new('RGB',(640,480),'white') as im:
                ImageDraw.Draw(im).rectangle((20,20,220,150),fill='red')
                im.save(image)
            cp.update(jobs[0],profile='AI User 01',status='Xuất hiện',answer='MB',
                      images=[str(image)],capture_status='Đã xác minh')
            cp.update(jobs[1],profile='AI User 01',status='Timeout',answer='OLD',
                      conversation_url='https://gemini.google.com/app/old')
            cp.book.close()
            visited=[]
            class Browser:
                def __init__(self):
                    self.current_window_handle='first';self.window_handles=['first'];self.current_url='about:blank';self.switch_to=self
                def window(self,handle):self.current_window_handle=handle
                def get(self,url):visited.append(url);self.current_url=url
                def quit(self):pass
            def fake_submit(_driver,provider,prompt,**kwargs):
                self.assertEqual(prompt,'B')
                self.assertEqual(visited, ['https://gemini.google.com/app'])
                return {'count':0,'items':[]}
            def fake_run(_driver,job,*args):
                return dict(profile='AI User 01',status='Không xuất hiện',answer='NEW',
                            count=0,images=[str(image)],capture_status='Đã xác minh',
                            conversation_url='https://gemini.google.com/app/new')
            args=Namespace(input=str(input_path),output=str(output),profile_root=str(root/'profiles'),
                           sheet='',start_row=2,prompt_col=1,keyword_col=2,keyword_value=['MB'],
                           providers='gemini',profiles='1',tabs=1,stop_file='',resume=True,
                           checks_per_prompt=1,link_type='direct',upload_overview=False,no_clock_box=True)
            with patch.object(engine,'make_driver',return_value=Browser()), \
                 patch.object(engine,'submit',side_effect=fake_submit) as submit, \
                 patch.object(engine,'run_job',side_effect=fake_run), \
                 patch.object(engine,'create_and_save_overviews',return_value=[]), \
                 contextlib.redirect_stdout(io.StringIO()):
                status=engine.run_checks(args)
            self.assertEqual(status,0)
            self.assertEqual(submit.call_count,1)
            self.assertNotIn('https://gemini.google.com/app/old',visited)
            result=load_workbook(output);ws=result['Results']
            self.assertEqual(ws['G2'].value,'Xuất hiện')
            self.assertEqual(ws['G3'].value,'Không xuất hiện')
            self.assertEqual(ws['J3'].value,'NEW')
            self.assertEqual(ws['T3'].value,'https://gemini.google.com/app/new')
            result.close()


if __name__=='__main__': unittest.main()
