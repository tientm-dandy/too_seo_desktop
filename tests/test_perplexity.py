import json,os,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook,Workbook
from features.perplexity_checker.adapter import Completion,PerError,SNAPSHOT_JS,create_driver
from features.perplexity_checker.banks import keywords,bank_dictionary,detected_banks
from features.perplexity_checker.checkpoint import Checkpoint
from features.perplexity_checker.engine import selected_prompts,parser,run
from features.perplexity_checker.gpt_matcher import MATCH_JS

class PerUnit(unittest.TestCase):
 def test_signed_in_driver_reuses_gemini_profile_without_incognito(self):
  from unittest.mock import MagicMock
  from features.gemini_grok_checker.profiles import get_profile
  with tempfile.TemporaryDirectory() as tmp:
   profile=get_profile(Path(tmp),3);fake=MagicMock();fake.capabilities={}
   with patch('selenium.webdriver.Chrome',return_value=fake) as chrome:
    self.assertIs(create_driver(profile),fake)
    options=chrome.call_args.kwargs['options']
    self.assertIn(f'--user-data-dir={profile.path}',options.arguments)
    self.assertNotIn('--incognito',options.arguments)
    self.assertNotIn('excludeSwitches',options.experimental_options)
 def test_guest_is_rejected_before_submission(self):
  from unittest.mock import Mock
  from features.perplexity_checker.adapter import require_authenticated
  driver=Mock();driver.execute_script.return_value=dict(barrier='',logged_out=True,composer=True)
  with self.assertRaises(PerError) as error:require_authenticated(driver)
  self.assertEqual(error.exception.status,'AUTH_REQUIRED');driver.get_cookies.assert_not_called()
 def test_login_uses_same_persistent_profile(self):
  from unittest.mock import Mock
  from features.perplexity_checker.login import login_profile
  with tempfile.TemporaryDirectory() as tmp:
   args=parser().parse_args(['--login-user','2','--profile-root',tmp,'--finish-file',str(Path(tmp)/'finish')])
   def launch(command):
    self.assertIn('--user-data-dir='+str(Path(tmp).resolve()/'User_02'),command)
    self.assertNotIn('--incognito',command)
    args.finish_file.write_text('finished');proc=Mock();proc.poll.return_value=0;return proc
   with patch('features.perplexity_checker.login.find_chrome_binary',return_value=Path('chrome.exe')),patch('features.perplexity_checker.login.subprocess.Popen',side_effect=launch):
    self.assertEqual(login_profile(args),0)
 def test_completion_requires_fresh_stable_final_control(self):
  c=Completion('old')
  self.assertFalse(c.observe(dict(text='old',completed=True),10))
  self.assertFalse(c.observe(dict(text='new',generating=True,completed=True),11))
  self.assertFalse(c.observe(dict(text='new',generating=False,completed=False),20))
  self.assertTrue(c.observe(dict(text='new',generating=False,completed=True),21))
 def test_unicode_dedupe(self):self.assertEqual(keywords(['MB','mb',' Việt Nam ','Vie\u0323\u0302t Nam']),['MB','Việt Nam'])
 def test_selection(self):
  self.assertEqual(selected_prompts(['a','b','c'],'1,3'),['a','c'])
  with self.assertRaises(ValueError):selected_prompts(['a'],'2')
 def test_banks_outside_keywords(self):self.assertIn('HSBC',detected_banks({'HSBC':1},bank_dictionary()))
 def test_checkpoint_resume_and_gpt_layout(self):
  with tempfile.TemporaryDirectory() as tmp:
   cfg=dict(prompts=['=1+1'],keywords=['MB'],checks=3)
   cp=Checkpoint(tmp,cfg)
   for i,status in enumerate(['SUCCESS','TIMEOUT','SUCCESS'],1):cp.put(dict(pid=1,run=i,status=status,matched=['MB'] if i==1 else [],counts={'MB':1} if i==1 else {},answer='=1+1'))
   path=cp.export();cp.close()
   cp=Checkpoint(tmp,cfg,True);self.assertEqual(len(cp.done()),3);cp.close()
   wb=load_workbook(path);self.assertEqual(wb['Kết quả']['E1'].value,'PER - Từ khóa bắt được')
   self.assertIn('2. TIMEOUT',wb['Kết quả']['C2'].value);self.assertIn('3. Không xuất hiện',wb['Kết quả']['C2'].value)
   self.assertEqual(wb['Kết quả']['A2'].data_type,'s');self.assertEqual(wb['RAW_CHECK'].max_row,4);wb.close()
   with self.assertRaises(ValueError):Checkpoint(tmp,dict(cfg,checks=4),True)
 def test_resume_never_resubmits_dispatched(self):
  with tempfile.TemporaryDirectory() as tmp:
   root=Path(tmp);w=Workbook();w.active.append(['Prompt']);w.active.append(['Test']);w.save(root/'in.xlsx');w.close()
   args=parser().parse_args([str(root/'in.xlsx'),'--output',str(root/'out'),'--keyword-value','MB','--checks-per-prompt','1','--no-screenshot'])
   class Switch:
    def new_window(self,_):pass
    def window(self,_):pass
   class Driver:
    current_window_handle='tab';switch_to=Switch()
    def get(self,_):pass
    def close(self):pass
    def quit(self):pass
   args.profile_root=root/'profiles'
   with patch('features.perplexity_checker.engine.require_authenticated'),patch('features.perplexity_checker.engine.snapshot',return_value={}),patch('features.perplexity_checker.engine.submit',side_effect=PerError('TIMEOUT')):
    self.assertEqual(run(args,Driver),0)
   args.resume=True
   self.assertEqual(run(args,lambda:self.fail('Resume opened browser for completed run')),0)

@unittest.skipUnless(os.environ.get('TOOLSEO_PER_CHROME_TESTS')=='1','Local Chrome fixtures opt-in')
class PerChrome(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  from features.gemini_grok_checker.profiles import get_profile
  cls.profile_tmp=tempfile.TemporaryDirectory()
  cls.driver=create_driver(get_profile(Path(cls.profile_tmp.name),1))
 @classmethod
 def tearDownClass(cls):cls.driver.quit();cls.profile_tmp.cleanup()
 def page(self,html):
  from urllib.parse import quote
  self.driver.get('data:text/html;charset=utf-8,'+quote(html))
 def test_matcher_scoping_unicode_case_multiple(self):
  self.page('<main><h1>Prompt MB</h1><article><div class="prose" id="answer"><p>mb MB MBBank combank MB123</p><p>Vietcombank <b>MB</b> Bank Ngân hàng</p><sup>HSBC</sup><a>https://example.com/HSBC</a></div><button aria-label="Copy"></button></article><aside>HSBC</aside></main>')
  root=self.driver.find_element('id','answer')
  data=self.driver.execute_script(MATCH_JS,root,['MB','mb bank','NGÂN HÀNG','HSBC'],True)
  self.assertEqual(data['counts'],{'MB':3,'mb bank':1,'NGÂN HÀNG':1,'HSBC':0})
  self.assertEqual(len(self.driver.find_elements('css selector','.per-keyword-box')),4)
 def test_completion_dom_and_auth(self):
  self.page('<main><article><div class="prose">New answer</div><button aria-label="Sao chép"></button></article><textarea></textarea></main>')
  snap=self.driver.execute_script(SNAPSHOT_JS);self.assertTrue(snap['completed']);self.assertEqual(snap['text'],'New answer')
  self.driver.execute_script('document.body.insertAdjacentHTML("beforeend",\'<div data-testid="login-modal">Login</div>\')')
  self.assertEqual(self.driver.execute_script(SNAPSHOT_JS)['barrier'],'AUTH_REQUIRED')
 def test_long_capture_and_temp_cleanup(self):
  from features.perplexity_checker.capture import capture
  from PIL import Image
  self.page('<style>body{margin:0}main{width:700px;margin:auto}.prose{font-size:22px;line-height:1.5}</style><main><div class="prose" id="answer">'+''.join(f'<p>Line {i}: MB Bank</p>' for i in range(90))+'</div></main>')
  root=self.driver.find_element('id','answer');self.driver.execute_script(MATCH_JS,root,['MB Bank'],True)
  with tempfile.TemporaryDirectory() as tmp:
   files=capture(self.driver,root,Path(tmp)/'evidence.png')
   self.assertGreater(len(files),0)
   with Image.open(files[0]) as im:self.assertGreater(im.height,1000)
   self.assertFalse(list(Path(tmp).glob('per-capture-*')))
 def test_nfd_text(self):
  import unicodedata
  self.page('<main><div id="answer">'+unicodedata.normalize('NFD','Ngân hàng Việt Nam')+'</div></main>')
  root=self.driver.find_element('id','answer')
  self.assertEqual(self.driver.execute_script(MATCH_JS,root,['VIỆT NAM'],True)['counts']['VIỆT NAM'],1)
 def test_three_runs_two_tabs_and_resume(self):
  from urllib.parse import quote
  html="""<button data-testid="user-menu">Account</button><main><textarea onkeydown="if(event.key==='Enter'){event.preventDefault();let q=this.value;this.value='';setTimeout(()=>{document.querySelector('#answer').textContent='MB '+q;document.querySelector('#copy').hidden=false},300)}"></textarea><article><div id="answer" class="prose"></div><button id="copy" aria-label="Copy" hidden>Copy</button></article></main>"""
  with tempfile.TemporaryDirectory() as tmp:
   root=Path(tmp);w=Workbook();w.active.append(['Prompt']);w.active.append(['Alpha']);w.active.append(['Beta']);w.save(root/'input.xlsx');w.close()
   args=parser().parse_args([str(root/'input.xlsx'),'--output',str(root/'out'),'--keyword-value','MB','--checks-per-prompt','3','--max-tabs','2','--no-screenshot'])
   args.profile_root=root/'profiles'
   with patch('features.perplexity_checker.engine.URL','data:text/html;charset=utf-8,'+quote(html)):
    self.assertEqual(run(args),0)
   wb=load_workbook(root/'out/PER_results.xlsx');rows=list(wb['RAW_CHECK'].values)[1:];wb.close()
   self.assertEqual(len(rows),6);self.assertTrue(all(r[6]=='SUCCESS' for r in rows))
   self.assertTrue(all(('Alpha' if r[0]==1 else 'Beta') in r[10] for r in rows))
   args.resume=True;self.assertEqual(run(args,lambda:self.fail('Duplicate browser run')),0)
 def test_barriers_and_streaming_controls(self):
  for text,status in [('Too many requests','RATE_LIMITED'),('Verify you are human','CAPTCHA_REQUIRED'),('Access denied','ACCESS_BLOCKED'),('Sign in to continue','AUTH_REQUIRED')]:
   self.page('<main><div role="alert">'+text+'</div></main>')
   self.assertEqual(self.driver.execute_script(SNAPSHOT_JS)['barrier'],status)
  self.page('<main><article><div class="prose">Answer</div><button aria-label="Copy"></button></article><button aria-label="Dừng"></button></main>')
  self.assertTrue(self.driver.execute_script(SNAPSHOT_JS)['generating'])
 def test_stop_and_resume_pending_runs(self):
  from urllib.parse import quote
  html="""<button data-testid="user-menu">Account</button><main><textarea onkeydown="if(event.key==='Enter'){event.preventDefault();this.value='';document.querySelector('#answer').textContent='MB';document.querySelector('#copy').hidden=false}"></textarea><article><div class="prose" id="answer"></div><button id="copy" aria-label="Copy" hidden></button></article></main>"""
  with tempfile.TemporaryDirectory() as tmp:
   root=Path(tmp);w=Workbook();w.active.append(['Prompt']);w.active.append(['Question']);w.save(root/'input.xlsx');w.close()
   args=parser().parse_args([str(root/'input.xlsx'),'--output',str(root/'out'),'--keyword-value','MB','--checks-per-prompt','3','--max-tabs','1','--no-screenshot','--stop-file',str(root/'stop')])
   args.profile_root=root/'profiles'
   put=Checkpoint.put
   def stop_after_success(cp,record):
    put(cp,record)
    if record['status']=='SUCCESS':args.stop_file.write_text('stop')
   with patch('features.perplexity_checker.engine.URL','data:text/html;charset=utf-8,'+quote(html)),patch.object(Checkpoint,'put',stop_after_success):
    self.assertEqual(run(args),130)
   args.stop_file.unlink();args.resume=True
   with patch('features.perplexity_checker.engine.URL','data:text/html;charset=utf-8,'+quote(html)):
    self.assertEqual(run(args),0)
   wb=load_workbook(root/'out/PER_results.xlsx');self.assertEqual(wb['RAW_CHECK'].max_row,4);wb.close()
 def test_ui(self):
  from PySide6.QtWidgets import QApplication
  from features.perplexity_checker.page import PerplexityCheckerPage
  app=QApplication.instance() or QApplication([])
  page=PerplexityCheckerPage();self.assertEqual(page.tabs.maximum(),10);self.assertEqual(page.profile_list.count(),10);self.assertEqual(page.link_type_combo.count(),2);page.close()

if __name__=='__main__':unittest.main()
