"""Provider-first integration, bounded retries, exact-once dispatch and evidence."""
import contextlib
import io
import json
import tempfile
import unittest
from importlib.util import find_spec
from argparse import Namespace
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook,load_workbook
from PIL import Image,ImageDraw
from features.gemini_grok_checker import engine,smart_capture
from features.gemini_grok_checker.profiles import provider_batches,get_profile


def picture(folder):
    path=Path(folder)/'ảnh kiểm thử.png'
    image=Image.new('RGB',(640,480),'white')
    ImageDraw.Draw(image).rectangle((30,30,300,80),outline='red',width=3)
    image.save(path);image.close()
    return str(path)


class SchedulerTests(unittest.TestCase):
    def test_resume_evidence_uses_original_account(self):
        with tempfile.TemporaryDirectory() as temp:
            j=engine.Job(2,'p',('x',),'gemini')
            out=engine.ExcelCheckpoint(Path(temp)/'x.xlsx',[j])
            out.update(j,profile='AI User 07',status='Xuất hiện',capture_status='Lỗi')
            self.assertEqual(list(engine.scheduled_batches(out,[j],[1,2],10)),[(7,[j])])

    def test_2000_jobs_all_gemini_then_grok_and_ten_users(self):
        users=[10,3,7,2,6,4,8,9,5,1]
        for n in (10,25,2000):
            with self.subTest(prompts=n):
                jobs=[engine.Job(i+2,f'prompt {i}',('x',),p) for i in range(n) for p in ('grok','gemini')]
                batches=list(provider_batches(jobs,users,10))
                flat=[j for _,batch in batches for j in batch]
                self.assertEqual([j.provider for j in flat],['gemini']*n+['grok']*n)
                self.assertEqual([user for user,_ in batches],[users[i%10] for i in range(len(batches))])
                self.assertTrue(all(len(batch)<=10 and len({j.provider for j in batch})==1 for _,batch in batches))
                self.assertEqual([j.excel_row for j in flat[:n]],list(range(2,n+2)))

    def test_actual_checkpoint_barrier_with_gemini_error_and_resume(self):
        with tempfile.TemporaryDirectory() as temp,contextlib.redirect_stdout(io.StringIO()):
            root=Path(temp);source=root/'đầu vào.xlsx';dest=root/'kết quả.xlsx'
            book=Workbook();book.active.append(['Prompt','Keyword'])
            for i in range(25):book.active.append([f'prompt {i}','x'])
            book.save(source);image=picture(root);events=[]
            class Driver:
                def quit(self):events.append('quit')
            def batch(driver,jobs,profile,out,*args):
                if jobs[0].provider=='grok':
                    self.assertTrue(all(out.sheet.cell(out.positions[j.key],7).value for j in out.jobs if j.provider=='gemini'))
                for job in jobs:
                    events.append(job.key)
                    if job.provider=='gemini' and job.excel_row==2:
                        out.update(job,profile=profile.name,status='Timeout',error='bounded retry exhausted')
                    else:out.update(job,profile=profile.name,status='Xuất hiện',count=1,matched=['x'],answer='x',images=[image],capture_status='Đã xác minh')
            args=Namespace(input=str(source),output=str(dest),profile_root=str(root/'profiles'),sheet='',start_row=2,
                prompt_col=1,keyword_col=2,profiles='1,2,3,4,5,6,7,8,9,10',tabs=10,providers='grok,gemini',stop_file='',resume=False)
            with patch.object(engine,'make_driver',return_value=Driver()),patch.object(engine,'run_batch',side_effect=batch):
                self.assertEqual(engine.run_checks(args),2)
                order=[e[1] for e in events if isinstance(e,tuple)]
                self.assertEqual(order,['gemini']*25+['grok']*25)
                events.clear();args.resume=True
                self.assertEqual(engine.run_checks(args),2)
                # Resume must now resubmit ONLY the failed check in a new chat.
                self.assertEqual([e for e in events if isinstance(e,tuple)],[(2,'gemini',1)])
            result=load_workbook(dest);ws=result["Results"]
            self.assertEqual([(ws.cell(i,2).value,ws.cell(i,5).value) for i in range(2,52)],
                             [(i+2,p) for i in range(25) for p in ('grok','gemini')])
            self.assertEqual(ws.cell(3,7).value,'Timeout');result.close()

    def test_single_provider(self):
        jobs=[engine.Job(i,'a',('x',),'grok') for i in range(11)]
        batches=list(provider_batches(jobs,[4],10))
        self.assertEqual([len(b) for _,b in batches],[10,1])


class CompletionTests(unittest.TestCase):
    def wait(self,snap,previous=None):
        driver=Mock(current_url='https://grok.com/c/fixture')
        # Real monotonic durations replaced with deterministic short polling.
        with patch.object(engine,'snapshot',return_value=snap),patch.object(engine,'STABLE_SECONDS',0),patch.object(engine.time,'sleep'):
            return engine.wait_answer(driver,'grok',previous or {'count':0,'items':[]},None,timeout=.01)

    def test_stable_text_without_completion_is_timeout(self):
        state,_,_=self.wait({'items':[{'id':'1','text':'x','root':'root','complete':False}],'generating':False})
        self.assertEqual(state,'Timeout')

    def test_explicit_completion_accepts_short_answer(self):
        state,text,_=self.wait({'items':[{'id':'1','text':'x','root':'root','complete':True}],'generating':False})
        self.assertEqual((state,text),('Hoàn tất','x'))

    def test_existing_answer_cannot_be_new(self):
        item={'id':'1','text':'x','root':'root','complete':True}
        state,_,_=self.wait({'items':[item],'generating':False},{'count':1,'items':[item]})
        self.assertEqual(state,'Timeout')

    def test_network_error_distinct_from_absent(self):
        state,_,_=self.wait({'error':'network failed','items':[]})
        self.assertEqual(state,'Lỗi nền tảng')

    def test_timeout_retry_is_bounded_and_never_resubmits(self):
        driver=Mock(current_url='https://grok.com/c/fixture')
        job=engine.Job(2,'prompt',('x',),'grok')
        with patch.object(engine,'wait_answer',return_value=('Timeout','partial',None)) as wait,patch.object(engine,'submit') as submit:
            result=engine.run_job(driver,job,{},'tab',get_profile(Path.cwd(),1),Path.cwd(),None,'')
        self.assertEqual(wait.call_count,2);submit.assert_not_called()
        self.assertEqual(result['status'],'Timeout')

    @unittest.skipUnless(find_spec('selenium'), 'Selenium not installed in this test environment')
    def test_click_exception_does_not_fall_through_to_enter(self):
        from selenium.webdriver.common.keys import Keys
        driver=Mock();composer=Mock(tag_name='textarea');button=Mock()
        button.is_displayed.return_value=button.is_enabled.return_value=True
        button.click.side_effect=RuntimeError('dispatch uncertain')
        driver.find_elements.return_value=[button]
        with patch.object(engine,'snapshot',return_value={'count':0,'items':[]}),patch.object(engine,'find_composer',return_value=composer),patch.object(engine,'_composer_value',return_value='prompt'):
            result=engine.submit(driver,'grok','prompt')
            self.assertEqual(result['_submission_state'],'SUBMISSION_UNCERTAIN')
        button.click.assert_called_once()
        self.assertNotIn(((Keys.ENTER,),{}),composer.send_keys.call_args_list)

    @unittest.skipUnless(find_spec('selenium'), 'Selenium not installed in this test environment')
    def test_wrong_typed_prompt_never_sent(self):
        driver=Mock();composer=Mock(tag_name='textarea')
        with patch.object(engine,'snapshot',return_value={}),patch.object(engine,'find_composer',return_value=composer),patch.object(engine,'_composer_value',return_value='truncated'),self.assertRaises(RuntimeError):
            engine.submit(driver,'grok','full prompt')
        driver.find_elements.assert_not_called()


class EvidenceTests(unittest.TestCase):
    def result(self, capture_error=False, upload_error=False):
        driver=Mock(current_url='https://grok.com/c/fixture')
        driver.execute_script.return_value={'valid':True,'counts':{'MB':2},'text':'MB MB'}
        job=engine.Job(2,'prompt',('MB',),'grok')
        with patch.object(engine,'wait_answer',return_value=('Hoàn tất','MB MB',object())),patch.object(engine,'citations',return_value=([],'none')),patch.object(engine,'capture',side_effect=RuntimeError('capture failed') if capture_error else None,return_value=(['local.png'],'VIEWPORT_ONLY')),patch.object(engine,'upload_imgbb',side_effect=RuntimeError('upload failed') if upload_error else None,return_value='remote'):
            return engine.run_job(driver,job,{},'tab',get_profile(Path.cwd(),1),Path.cwd(),None,'key' if upload_error else '')

    def test_capture_failure_keeps_confirmed_keyword(self):
        result=self.result(capture_error=True)
        self.assertEqual(result['status'],'Xuất hiện');self.assertEqual(result['count'],2)
        self.assertEqual(result['capture_status'],'Lỗi');self.assertEqual(result['images'],[])

    def test_upload_failure_preserves_local_evidence(self):
        result=self.result(upload_error=True)
        self.assertEqual(result['images'],['local.png']);self.assertEqual(result['capture_status'],'Đã xác minh')
        self.assertEqual(result['status'],'Xuất hiện');self.assertIn('ImgBB',result['error'])

    def test_resume_rejects_missing_corrupt_and_blank_images(self):
        with tempfile.TemporaryDirectory() as temp:
            root=Path(temp);job=engine.Job(2,'=prompt',('x',),'gemini')
            out=engine.ExcelCheckpoint(root/'result.xlsx',[job]);path=Path(picture(root))
            out.update(job,profile='AI User 01',status='Xuất hiện',images=[str(path)],capture_status='Đã xác minh')
            self.assertEqual(out.pending(),[])
            path.write_bytes(b'not a png');self.assertEqual(out.pending(),[job])
            Image.new('RGB',(640,480),'white').save(path);self.assertEqual(out.pending(),[job])
            path.unlink();self.assertEqual(out.pending(),[job])
            wb=load_workbook(out.path);self.assertEqual(wb.active['C2'].data_type,'s');wb.close()

    def test_capture_only_resume_never_submits(self):
        with tempfile.TemporaryDirectory() as temp:
            root=Path(temp);job=engine.Job(2,'p',('x',),'grok');out=engine.ExcelCheckpoint(root/'x.xlsx',[job])
            out.update(job,profile='AI User 01',status='Xuất hiện',count=1,matched=['x'],answer='x',capture_status='Lỗi',conversation_url='https://grok.com/c/example')
            driver=Mock()
            with patch.object(engine,'wait_answer',return_value=('Hoàn tất','x',object())),patch.object(engine,'finish_evidence',side_effect=lambda d,j,r,result,*a:result),patch.object(engine,'submit') as submit:
                result=engine.resume_evidence(driver,job,get_profile(root,1),out,root,None,'')
            self.assertEqual(result['status'],'Xuất hiện');submit.assert_not_called()
            driver.get.assert_called_once_with('https://grok.com/c/example')

    def test_zoom_floor_and_restore_on_capture_error(self):
        driver=Mock(current_window_handle='tab')
        driver.execute_script.return_value={'valid':True,'count':1}
        with patch.object(smart_capture,'prepare',side_effect=RuntimeError('layout')),self.assertRaises(RuntimeError):
            engine.capture(driver,object(),('x',),Path('verification/never.png'))
        self.assertEqual(driver.execute_script.call_args.args[0],smart_capture.RESTORE_JS)
        self.assertGreaterEqual(min(smart_capture.ZOOM_STEPS),.75)

    def test_checkpoint_failure_stops_without_mutating_keyword_status(self):
        with tempfile.TemporaryDirectory() as temp:
            j=engine.Job(2,'p',('x',),'gemini');out=engine.ExcelCheckpoint(Path(temp)/'x.xlsx',[j])
            with patch.object(engine.os,'replace',side_effect=PermissionError('Excel is open')),self.assertRaises(engine.CheckpointError):
                out.update(j,profile='AI User 01',status='Xuất hiện',count=1)
            self.assertEqual(out.sheet.cell(2,7).value,'Xuất hiện')
