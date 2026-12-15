"""Offline tests; deliberately do NOT claim Chrome live integration validation."""
from __future__ import annotations
import tempfile
import unittest
from importlib.util import find_spec
from pathlib import Path
from openpyxl import Workbook, load_workbook

from features.gemini_grok_checker import engine
from features.gemini_grok_checker.profiles import get_profile, group_jobs_round_robin, parse_profiles, profile_lock
from features.gemini_grok_checker.dom_scripts import PROVIDERS, SNAPSHOT_JS, HIGHLIGHT_JS, CITATION_JS


def evidence(folder):
    from PIL import Image,ImageDraw
    p=Path(folder)/'evidence.png'
    im=Image.new('RGB',(640,480),'white');ImageDraw.Draw(im).rectangle((20,20,200,60),fill='red');im.save(p);im.close()
    return [str(p)]


class MultiProfileTests(unittest.TestCase):
    def test_user_range(self):
        self.assertEqual(parse_profiles('1,5,10'),[1,5,10])
        for invalid in ('','0','11','2,2','a','1,0','1,-2'):
            with self.subTest(raw=invalid),self.assertRaises(ValueError):
                parse_profiles(invalid)

    def test_paths_stable_unique(self):
        with tempfile.TemporaryDirectory() as temp:
            a=get_profile(Path(temp),1)
            b=get_profile(Path(temp),2)
            self.assertNotEqual(a.path,b.path)
            self.assertEqual(a.path,get_profile(Path(temp),1).path)
            self.assertEqual(a.path.name,'User_01')

    def test_batch_rotation(self):
        sequence=list(range(23))
        batches=group_jobs_round_robin(sequence,[1,3,5],4)
        self.assertEqual([user for user,_ in batches],[1,3,5,1,3,5])
        self.assertEqual([len(jobs) for _,jobs in batches],[4,4,4,4,4,3])
        self.assertEqual(sum((items for _,items in batches),[]),sequence)

    def test_batch_10_tabs(self):
        self.assertEqual(len(group_jobs_round_robin(list(range(20)),[1,2],10)),2)
        with self.assertRaises(ValueError):
            group_jobs_round_robin([1],[1],11)

    def test_profile_os_lock(self):
        with tempfile.TemporaryDirectory() as temp:
            p=get_profile(Path(temp),1)
            with profile_lock(p):
                with self.assertRaises(RuntimeError):
                    with profile_lock(p):pass
            with profile_lock(p):pass

    def test_keywords_utf8_normalized(self):
        combined='the\u0309 MB Bank có sản phẩm. MB Bank.'
        count, keys=engine.keyword_matches(combined,('MB Bank','thẻ'))
        self.assertEqual((count,keys),(3,['MB Bank','thẻ']))
        self.assertEqual(engine.keyword_matches('Hello',('Mb','X')), (0,[]))

    def test_keywords_multiple(self):
        self.assertEqual(engine.parse_keywords('MB, MBBank; MB Bank\nmb'),('MB','MBBank','MB Bank','mb'))

    def test_answer_only_selectors(self):
        for provider,cfg in PROVIDERS.items():
            self.assertTrue(cfg['answer'])
            self.assertTrue(cfg['composer'])
            self.assertNotIn('body',cfg['answer'])
            self.assertNotIn('.prose',cfg['answer'])
        self.assertIn('model-response',str(PROVIDERS['gemini']['answer']))
        self.assertIn('assistant',str(PROVIDERS['grok']['answer']))
        self.assertIn('document.createRange()',HIGHLIGHT_JS)
        self.assertIn('root.querySelectorAll',CITATION_JS)

    def test_input_excel_handles_missing_first_cell(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'input.xlsx'
            book=Workbook();ws=book.active
            ws.append(['STT','Prompt','Keyword'])
            ws.append([None,'Prompt có dấu','MB Bank, ngân hàng số'])
            ws.append([2,'','skip'])
            book.save(path)
            jobs=engine.load_jobs(path,'',2,2,3,['gemini','grok'])
            self.assertEqual([(j.excel_row,j.provider) for j in jobs],[(2,'gemini'),(2,'grok')])
            self.assertEqual(jobs[0].keywords,('MB Bank','ngân hàng số'))

    def test_checkpoint_save_resume_no_duplicate(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'out.xlsx'
            j1=engine.Job(2,'prompt 1',('MB Bank',),'gemini')
            j2=engine.Job(2,'prompt 1',('MB Bank',),'grok')
            j3=engine.Job(4,'prompt 2',('AI',),'gemini')
            jobs=[j1,j2,j3]
            out=engine.ExcelCheckpoint(path,jobs)
            out.update(j1,profile='AI User 01',status='Xuất hiện',answer='MB Bank',count=1,matched=['MB Bank'],images=evidence(tmp),capture_status='Đã xác minh')
            out.update(j2,profile='AI User 01',status='Timeout',error='Generation unfinished')
            self.assertEqual([job.key for job in out.pending()],[j2.key,j3.key])
            resumed=engine.ExcelCheckpoint(path,jobs,resume=True)
            self.assertEqual([job.key for job in resumed.pending()],[j2.key,j3.key])
            resumed.update(j2,profile='AI User 02',status='Không xuất hiện',answer='another',images=evidence(tmp),capture_status='Đã xác minh')
            self.assertEqual([job.key for job in resumed.pending()],[j3.key])
            wb=load_workbook(path)
            self.assertEqual(wb["Results"].max_row,4)
            self.assertEqual(wb["Results"]['G2'].value,'Xuất hiện')
            self.assertEqual(wb["Results"]['G3'].value,'Không xuất hiện')
            wb.close()

    def test_checkpoint_refuse_different_input(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'results.xlsx'
            engine.ExcelCheckpoint(path,[engine.Job(2,'prompt',('k',),'gemini')])
            with self.assertRaises(ValueError):
                engine.ExcelCheckpoint(path,[engine.Job(2,'different',('k',),'gemini')],resume=True)

    def test_wait_timeout_never_assumes_absent(self):
        class Driver:
            current_url='https://grok.com/'
            def execute_script(self,script,*args):
                if script==SNAPSHOT_JS:return {'count':0,'items':[]}
                return False
        before={'count':0,'items':[]}
        state,answer,element=engine.wait_answer(Driver(),'grok',before,None,timeout=0)
        self.assertEqual((state,answer,element),('Timeout','',None))

    def test_stop_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            f=Path(tmp)/'stop'
            self.assertFalse(engine.stop_requested(f));f.touch();self.assertTrue(engine.stop_requested(f))

    def test_no_incognito_or_clone_profile(self):
        src=(Path(__file__).parents[1]/'features/gemini_grok_checker/profiles.py').read_text()
        self.assertNotIn('--incognito',src)
        self.assertIn('--user-data-dir=',src)
        self.assertIn('webdriver.Chrome(options=opts)',src)


if __name__=='__main__':unittest.main()

class OfflineEndToEndTests(unittest.TestCase):
    def test_worker_batches_profiles_and_writes_excel(self):
        """Fake-browser test: same profile across batches until quota."""
        from unittest.mock import patch
        from argparse import Namespace
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp)
            src=root/'input.xlsx'
            book=Workbook(); ws=book.active
            ws.append(['Prompt','Keyword'])
            for i in range(5):ws.append([f'Question {i}',f'Keyword {i}'])
            book.save(src)
            xlsx=root/'result.xlsx'
            calls=[]
            class FakeDriver:
                def quit(self):pass
            def fake_run_batch(driver, jobs, profile, output, pictures, stop_file, api_key):
                calls.append((profile.number,[j.excel_row for j in jobs]))
                for job in jobs:
                    output.update(job,profile=profile.name,status='Xuất hiện',
                                  answer=job.keyword_label,matched=list(job.keywords),count=1,images=evidence(tmp),capture_status='Đã xác minh')
            args=Namespace(input=str(src),output=str(xlsx),profile_root=str(root/'profiles'),
                           sheet='',start_row=2,prompt_col=1,keyword_col=2,profiles='1,3,5',
                           tabs=2,providers='gemini',stop_file='',resume=False)
            with patch.object(engine,'make_driver',return_value=FakeDriver()),\
                 patch.object(engine,'run_batch',new=fake_run_batch):
                exit_code=engine.run_checks(args)
            self.assertEqual(exit_code,0)
            self.assertEqual(calls,[(1,[2,3]),(1,[4,5]),(1,[6])])
            wb=load_workbook(xlsx);ws=wb["Results"]
            self.assertEqual([ws.cell(i,7).value for i in range(2,7)],['Xuất hiện']*5)
            self.assertEqual([ws.cell(i,6).value for i in range(2,7)],
                             ['AI User 01']*5)
            wb.close()

    def test_login_and_check_do_not_use_extension_or_profile_cache(self):
        root=Path(__file__).parents[1]
        src=(root/'features/gemini_grok_checker/engine.py').read_text()
        self.assertNotIn('Device ID',src)
        self.assertNotIn('chrome_ai_helper',src)
        self.assertNotIn('chrome_profile_cache',src)
        self.assertIn("driver.switch_to.new_window('tab')",src)
        self.assertIn('hit_quota = any(',src)

    def test_windows_build_script_uses_python_probe_file(self):
        root=Path(__file__).parents[1]
        data=(root/'BUILD_WINDOWS_APP.bat').read_text()
        self.assertIn('windows_python_probe.py',data)
        self.assertIn('pip install',data)
        self.assertIn('PyInstaller',data)
        self.assertNotIn('python -c',data)

    def test_app_keeps_original_four_worker_markers(self):
        src=(Path(__file__).parents[1]/'app.py').read_text()
        for marker in ['--engine-worker','--faq-docx-worker','--slug-map-worker',
                       '--redirect-worker','--gemini-grok-worker']:
            self.assertIn(marker,src)

class ScreenshotFallbackTests(unittest.TestCase):
    @unittest.skipUnless(find_spec('selenium'), 'Selenium not installed in this test environment')
    def test_viewport_fallback_is_labeled_and_zoom_restored(self):
        from unittest.mock import patch
        from PIL import Image
        from io import BytesIO
        with tempfile.TemporaryDirectory() as temp:
            png=Path(evidence(temp)[0]).read_bytes()
            class FakeDriver:
                current_window_handle='tab'
                def __init__(self):self.calls=[]
                def execute_script(self,script,*args):
                    self.calls.append(script)
                    return {'valid':True}
                def get_screenshot_as_png(self):return png
            driver=FakeDriver()
            with patch.object(engine.smart_capture,'prepare',return_value={'valid':True}),patch.object(engine.smart_capture,'chrome_hwnd',side_effect=RuntimeError('fake')),patch.object(engine,'_full_window_capture',side_effect=RuntimeError('foreground')):
                paths,mode=engine.capture(driver,object(),('MB Bank',),Path(temp)/'capture.png',absent=True)
            self.assertEqual(len(paths),1)
            self.assertEqual(mode,'VIEWPORT_ONLY')
            engine.smart_capture.validate_image(Path(paths[0]))
            self.assertIn(engine.smart_capture.RESTORE_JS,driver.calls)

    def test_uncertain_answer_is_not_marked_absent(self):
        from unittest.mock import patch
        job=engine.Job(2,'Ask about MB Bank',('MB Bank',),'grok')
        class Driver:
            current_url='https://grok.com/c/fixture'
            class Switch:
                def window(self,tab):pass
            switch_to=Switch()
        with patch.object(engine,'wait_answer',return_value=('Timeout','partial answer',None)):
            result=engine.run_job(Driver(),job,{'count':0,'items':[]},'tab1',
                get_profile(Path(tempfile.gettempdir()),1),Path(tempfile.gettempdir()),None,'')
        self.assertEqual(result['status'],'Timeout')
        self.assertNotEqual(result['status'],'Không xuất hiện')

class BrowserSequenceTests(unittest.TestCase):
    def test_login_uses_normal_chrome_same_ai_user_directory(self):
        from unittest.mock import patch
        from argparse import Namespace
        with tempfile.TemporaryDirectory() as temp:
            finish=Path(temp)/'finish.flag';profile_root=Path(temp)/'profiles'
            seen=[]
            class Process:
                def poll(self):return 0
            def fake_popen(args):
                seen.extend(args)
                finish.touch()
                return Process()
            args=Namespace(profile_root=str(profile_root),login_user=4,finish_file=str(finish))
            with patch.object(engine,'find_chrome_binary',return_value=Path('C:/Chrome/chrome.exe')), \
                 patch('subprocess.Popen',side_effect=fake_popen):
                result=engine.login_profile(args)
            self.assertEqual(result,0)
            self.assertIn(f'--user-data-dir={get_profile(profile_root,4).path}',seen)
            self.assertNotIn('--incognito',seen)
            self.assertIn('https://gemini.google.com/app',seen)
            self.assertIn('https://grok.com/',seen)

    def test_10_tab_send_then_capture_sequential_order(self):
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as temp:
            jobs=[engine.Job(i+2,f'Prompt {i}',('MB',),'gemini') for i in range(10)]
            workbook=engine.ExcelCheckpoint(Path(temp)/'result.xlsx',jobs)
            events=[]
            class Browser:
                def __init__(self):
                    self.handle='initial';self.extra=0;self.closed=[];self.live=['initial']
                    self.switch_to=self
                @property
                def current_window_handle(self):return self.handle
                @property
                def window_handles(self):
                    return list(self.live)
                def new_window(self,kind):
                    self.extra+=1;self.handle=f'tab{self.extra}';self.live.append(self.handle)
                def window(self,handle):self.handle=handle
                def get(self,url):pass
                def close(self):
                    self.closed.append(self.handle)
                    self.live.remove(self.handle)
            browser=Browser()
            def fake_submit(driver,provider,prompt,**kwargs):
                events.append(('send',prompt))
                return {'count':0,'items':[]}
            def fake_run(driver,job,previous,tab,profile,pictures,stop_file,key):
                events.append(('capture',job.prompt))
                return dict(profile=profile.name,status='Không xuất hiện',answer='unrelated',images=evidence(temp),capture_status='Đã xác minh')
            with patch.object(engine,'submit',new=fake_submit),\
                 patch.object(engine,'run_job',new=fake_run),\
                 patch.object(engine,'is_login_page',return_value=False):
                engine.run_batch(browser,jobs,get_profile(Path(temp),1),workbook,Path(temp),None,'')
            self.assertEqual(browser.extra,9)
            self.assertEqual([k for k,_ in events],['send']*10+['capture']*10)
            self.assertEqual(len(browser.closed),9)
            self.assertEqual(browser.live, [browser.handle])
            self.assertEqual(len(workbook.pending()),0)
