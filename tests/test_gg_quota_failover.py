"""Offline integration: sequential profile use; switch only on proven quota."""
from __future__ import annotations
import contextlib
import io
import json
import tempfile
import unittest
from argparse import Namespace
from pathlib import Path
from importlib.util import find_spec
from unittest.mock import patch
from openpyxl import Workbook,load_workbook
from PIL import Image,ImageDraw
from features.gemini_grok_checker import engine
from features.gemini_grok_checker.quota_detection import quota_message


class QuotaRegexTests(unittest.TestCase):
    def test_realistic_english_messages(self):
        for message in (
            "You've reached your usage limit. Try again tomorrow",
            "You've reached your daily message limit",
            "You have reached your free usage limit for this model",
            "You've hit your limit. Try again later",
            "You've reached the maximum number of messages",
            "Rate limit exceeded. Try again later",
            "Quota exceeded",
            "429: Too many requests",
            "You've used all your free messages",
        ):
            with self.subTest(message=message):
                self.assertTrue(quota_message(message))

    def test_vietnamese_messages(self):
        for message in ('Bạn đã đạt giới hạn sử dụng hôm nay',
                        'Bạn đã vượt quá giới hạn',
                        'Bạn đã sử dụng hết số lượt',
                        'Quá nhiều yêu cầu, thử lại sau'):
            with self.subTest(message=message):
                self.assertTrue(quota_message(message))

    def test_network_and_general_text_do_not_trigger(self):
        for message in ('network failed', 'Connection lost', 'Service unavailable',
                        'Gặp lỗi khi tải nội dung', 'Không tìm thấy ô nhập prompt',
                        'ChatGPT can explain rate limits', 'This is a quote about quotas',
                        'Lỗi ảnh ImgBB', '429 status is not always a quota'):
            with self.subTest(message=message):
                self.assertFalse(quota_message(message))
        self.assertEqual(engine.quota_from_snapshot({'error':'network failed'}),'')
        self.assertTrue(engine.quota_from_snapshot({'quota':'Usage limit reached'}))


class FailoverTests(unittest.TestCase):
    @staticmethod
    def setup(tmp, *, n=24, providers='gemini,grok', profiles='1,2,3', tabs=10):
        root=Path(tmp)
        src=root/'in.xlsx';target=root/'out.xlsx'
        workbook=Workbook();ws=workbook.active
        ws.append(['Prompt'])
        for i in range(n): ws.append([f'prompt {i+1}'])
        workbook.save(src)
        pic=root/'evidence.png';im=Image.new('RGB',(640,480),'white')
        ImageDraw.Draw(im).rectangle((10,10,150,60), outline='red', width=4)
        im.save(pic);im.close()
        args=Namespace(input=str(src),output=str(target),profile_root=str(root/'profiles'),
                       sheet='',start_row=2,prompt_col=1,keyword_col=2,
                       keyword_value=['MB'],providers=providers,profiles=profiles,
                       tabs=tabs,stop_file='',resume=False)
        return args, str(pic)

    def test_user1_runs_all_batches_without_quota(self):
        with tempfile.TemporaryDirectory() as tmp:
            args,pic=self.setup(tmp,n=26,providers='gemini',tabs=10)
            batches=[];created=[]
            class Driver:
                def __init__(self,num):self.num=num
                def quit(self):pass
            def batch(driver,jobs,profile,out,*_):
                batches.append((profile.number,[j.excel_row for j in jobs]))
                for job in jobs:
                    out.update(job,profile=profile.name,status='Xuất hiện',count=1,
                               images=[pic],capture_status='Đã xác minh')
                return False
            def make(profile):
                created.append(profile.number)
                return Driver(profile.number)
            with patch.object(engine,'make_driver',side_effect=make),patch.object(engine,'run_batch',side_effect=batch),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(engine.run_checks(args),0)
            self.assertEqual(created,[1])
            self.assertEqual([(u,len(j)) for u,j in batches],[(1,10),(1,10),(1,6)])

    def test_first_quota_switches_to_second_preserves_success_and_order(self):
        with tempfile.TemporaryDirectory() as tmp:
            args,pic=self.setup(tmp,n=25,providers='gemini',tabs=10)
            batches=[];events=[]
            class Driver:
                def quit(self):pass
            def batch(driver,jobs,profile,out,*_):
                batches.append((profile.number,[j.excel_row for j in jobs]))
                if profile.number==1 and len(batches)==2:
                    # Two completed, one explicitly rejected, seven not sent.
                    for job in jobs[:2]:
                        out.update(job,profile=profile.name,status='Xuất hiện',count=1,
                                   images=[pic],capture_status='Đã xác minh')
                    out.update(jobs[2],profile=profile.name,status=engine.QUOTA_STATUS,
                               error='Usage limit reached')
                    return True
                for job in jobs:
                    out.update(job,profile=profile.name,status='Xuất hiện',count=1,
                               images=[pic],capture_status='Đã xác minh')
                return False
            with patch.object(engine,'make_driver',return_value=Driver()),patch.object(engine,'run_batch',side_effect=batch),patch.object(engine,'emit_ui_event',side_effect=lambda typ,**kw:events.append((typ,kw))):
                self.assertEqual(engine.run_checks(args),0)
            self.assertEqual([x[0] for x in batches],[1,1,2,2])
            self.assertEqual(batches[2][1][0],14) # Excel row: 14 explicitly rejected
            all_attempts=[j for _,rows in batches for j in rows]
            self.assertEqual(all_attempts.count(2),1)
            self.assertEqual(all_attempts.count(12),1)
            self.assertEqual(all_attempts.count(13),1)
            self.assertEqual(all_attempts.count(14),2)
            self.assertEqual([e[0] for e in events].count('profile_switch'),1)
            switch=next(e[1] for e in events if e[0]=='profile_switch')
            self.assertEqual((switch['previous'],switch['next']),('AI User 01','AI User 02'))
            wb=load_workbook(args.output)
            ws=wb['Results']
            self.assertEqual(ws.cell(12,6).value,'AI User 01') # previously done remains owner
            self.assertEqual(ws.cell(13,6).value,'AI User 01') # second previously done
            self.assertEqual(ws.cell(14,6).value,'AI User 02') # rejected retried
            self.assertTrue(all(ws.cell(r,7).value=='Xuất hiện' for r in range(2,27)))
            wb.close()

    def test_timeout_does_not_switch_or_auto_resend(self):
        with tempfile.TemporaryDirectory() as tmp:
            args,pic=self.setup(tmp,n=12,providers='gemini',tabs=5)
            calls=[]
            class Driver:
                def quit(self):pass
            def batch(driver,jobs,profile,out,*_):
                calls.append((profile.number,[j.excel_row for j in jobs]))
                for job in jobs:
                    if job.excel_row==3:
                        out.update(job,profile=profile.name,status='Timeout',error='no verified answer')
                    else:
                        out.update(job,profile=profile.name,status='Xuất hiện',count=1,images=[pic],capture_status='Đã xác minh')
                return False
            with patch.object(engine,'make_driver',return_value=Driver()),patch.object(engine,'run_batch',side_effect=batch),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(engine.run_checks(args),2)
            self.assertEqual([x[0] for x in calls],[1,1,1])
            self.assertEqual(sum(3 in rows for _,rows in calls),1)

    def test_exhaust_all_users_stops_before_grok(self):
        with tempfile.TemporaryDirectory() as tmp:
            args,pic=self.setup(tmp,n=2,profiles='1,2',providers='gemini,grok',tabs=1)
            used=[];events=[]
            class Driver:
                def quit(self):pass
            def batch(driver,jobs,profile,out,*_):
                used.append((job.provider,profile.number) if (job:=jobs[0]) else None)
                out.update(job,profile=profile.name,status=engine.QUOTA_STATUS,error='Quota exceeded')
                return True
            with patch.object(engine,'make_driver',return_value=Driver()),patch.object(engine,'run_batch',side_effect=batch),patch.object(engine,'emit_ui_event',side_effect=lambda t,**kw:events.append(t)):
                self.assertEqual(engine.run_checks(args),2)
            self.assertEqual(used,[('gemini',1),('gemini',2)])
            self.assertIn('quota_exhausted',events)
            wb=load_workbook(args.output)
            self.assertEqual(wb['Tong_hop']['F2'].value,None)
            wb.close()

    def test_gemini_finishes_then_grok_begins_with_first_user(self):
        with tempfile.TemporaryDirectory() as tmp:
            args,pic=self.setup(tmp,n=3,providers='grok,gemini',tabs=2)
            used=[]
            class Driver:
                def quit(self):pass
            def batch(driver,jobs,profile,out,*_):
                used.append((jobs[0].provider,profile.number))
                for job in jobs:
                    out.update(job,profile=profile.name,status='Không xuất hiện',images=[pic],capture_status='Đã xác minh')
                return False
            with patch.object(engine,'make_driver',return_value=Driver()),patch.object(engine,'run_batch',side_effect=batch),contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(engine.run_checks(args),0)
            self.assertEqual(used,[('gemini',1),('gemini',1),('grok',1),('grok',1)])

    @unittest.skipUnless(find_spec('selenium'), 'Selenium not installed in offline test environment')
    def test_quota_submit_preflight(self):
        driver=type('D',(),{'current_url':'https://gemini.google.com/app'})()
        with patch.object(engine,'snapshot',return_value={'count':0,'items':[],'quota':'Usage limit reached'}),patch.object(engine,'find_composer') as find:
            with self.assertRaises(engine.QuotaReached):
                engine.submit(driver,'gemini','Prompt 1')
            find.assert_not_called()

    def test_quota_wait_and_submit_probes(self):
        driver=type('D',(),{'current_url':'https://gemini.google.com/app'})()
        with patch.object(engine,'snapshot',return_value={'count':0,'items':[],'quota':'Quota exceeded'}),patch.object(engine.time,'sleep'):
            state,text,_=engine.wait_answer(driver,'gemini',{'count':0,'items':[]},None,timeout=.01)
        self.assertEqual((state,text),(engine.QUOTA_STATUS,''))
        with patch.object(engine,'snapshot',return_value={'count':0,'items':[],'error':'network failed'}),patch.object(engine.time,'sleep'):
            state,_,_=engine.wait_answer(driver,'gemini',{'count':0,'items':[]},None,timeout=.01)
        self.assertEqual(state,'Lỗi nền tảng')


if __name__ == '__main__': unittest.main()

class RealBatchControlTests(unittest.TestCase):
    class Browser:
        def __init__(self):
            self.handles=['tab0'];self.current='tab0';self.switch_to=self;self.seq=0
        @property
        def window_handles(self):return list(self.handles)
        @property
        def current_window_handle(self):return self.current
        def new_window(self,kind):
            self.seq+=1;self.current=f'tab{self.seq}';self.handles.append(self.current)
        def window(self,handle):self.current=handle
        def get(self,url):pass
        def close(self):self.handles.remove(self.current)

    def test_quota_during_dispatch_collects_earlier_sent_tabs(self):
        with tempfile.TemporaryDirectory() as tmp:
            jobs=[engine.Job(i+2,f'Prompt {i}',('MB',),'gemini') for i in range(5)]
            out=engine.ExcelCheckpoint(Path(tmp)/'out.xlsx',jobs)
            browser=self.Browser();sent=[];collected=[]
            def submit(driver,provider,prompt,**kwargs):
                sent.append(prompt)
                if prompt=='Prompt 2':
                    raise engine.QuotaReached('Usage limit reached')
                return {'count':0,'items':[]}
            def job_result(driver,job,before,tab,profile,*_):
                collected.append(job.prompt)
                return {'profile':profile.name,'status':'Xuất hiện','count':1,
                        'answer':'MB','capture_status':'Đã xác minh'}
            with patch.object(engine,'submit',side_effect=submit),patch.object(engine,'run_job',side_effect=job_result),patch.object(engine,'is_login_page',return_value=False),contextlib.redirect_stdout(io.StringIO()):
                self.assertTrue(engine.run_batch(browser,jobs,engine.get_profile(Path(tmp),1),out,Path(tmp),None,''))
            self.assertEqual(sent,['Prompt 0','Prompt 1','Prompt 2'])
            self.assertEqual(collected,['Prompt 0','Prompt 1'])
            self.assertEqual([out.sheet.cell(i,7).value for i in range(2,7)],
                             ['Xuất hiện','Xuất hiện',engine.QUOTA_STATUS,None,None])
            self.assertEqual(len(browser.handles),1) # ready for a following batch

    def test_quota_during_collection_keeps_other_confirmed_results(self):
        with tempfile.TemporaryDirectory() as tmp:
            jobs=[engine.Job(i+2,f'Prompt {i}',('MB',),'grok') for i in range(4)]
            out=engine.ExcelCheckpoint(Path(tmp)/'out.xlsx',jobs)
            browser=self.Browser();sent=[]
            def submit(driver,provider,prompt,**kwargs):
                sent.append(prompt);return {'count':0,'items':[]}
            def job_result(driver,job,before,tab,profile,*_):
                status=engine.QUOTA_STATUS if job.excel_row==3 else 'Xuất hiện'
                return {'profile':profile.name,'status':status,'count':0 if status==engine.QUOTA_STATUS else 1}
            with patch.object(engine,'submit',side_effect=submit),patch.object(engine,'run_job',side_effect=job_result),patch.object(engine,'is_login_page',return_value=False),contextlib.redirect_stdout(io.StringIO()):
                self.assertTrue(engine.run_batch(browser,jobs,engine.get_profile(Path(tmp),1),out,Path(tmp),None,''))
            self.assertEqual(len(sent),4)
            self.assertEqual([out.sheet.cell(i,7).value for i in range(2,6)],
                             ['Xuất hiện',engine.QUOTA_STATUS,'Xuất hiện','Xuất hiện'])
            self.assertEqual([j.excel_row for j in engine._unprocessed_after_quota(jobs,out)],[3])
            self.assertEqual(len(browser.handles),1)
