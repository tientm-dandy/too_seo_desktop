import os,tempfile,unittest
from pathlib import Path
from unittest.mock import patch,Mock
from openpyxl import Workbook,load_workbook
from PIL import Image,ImageDraw
from features.perplexity_checker import gemini_flow as per
from features.gemini_grok_checker import engine as gg

def picture(path):
 with Image.new('RGB',(800,600),'white') as im:
  draw=ImageDraw.Draw(im)
  for y in range(20,550,25):draw.text((30,y),'Evidence MB Bank line '+str(y),fill='black')
  im.save(path)
 return str(path)

class ParityTests(unittest.TestCase):
 def tearDown(self):gg.configure_runtime()
 def test_assign_users_before_quota_not_failover(self):
  jobs=[gg.Job(2,'Q',('MB',),'perplexity',n) for n in range(1,7)]
  batches=per.assigned_batches(jobs,[3,1],2)
  self.assertEqual([n for n,j in batches],[3,1,3])
  self.assertEqual(len({j.key for _,batch in batches for j in batch}),6)
 def test_same_results_and_summary_as_gemini(self):
  with tempfile.TemporaryDirectory() as tmp:
   paths=[]
   for provider,cls in [('gemini',gg.ExcelCheckpoint),('perplexity',per.PerCheckpoint)]:
    jobs=[gg.Job(2,'Q',('MB',),provider,n) for n in (1,2,3)]
    out=cls(Path(tmp)/(provider+'.xlsx'),jobs)
    for j in jobs:out.update(j,profile='AI User 02',status='Xuất hiện',matched=['MB'],count=1,remote_images=['https://ibb.co/test'],links=['https://example.com'],keyword_counts={'MB':1})
    paths.append(out)
   a,b=paths
   self.assertEqual([c.value for c in a.sheet[1]],[c.value for c in b.sheet[1]])
   self.assertEqual(a.summary.max_column,b.summary.max_column)
   for col in range(1,7):self.assertEqual(a.summary.cell(2,col).value,b.summary.cell(2,col).value)
   self.assertEqual(b.provider_progress()['perplexity']['confirmed'],3)
   for out in paths:out.book.close()
 def test_imgbb_viewer_direct_and_key_not_in_url(self):
  with tempfile.TemporaryDirectory() as tmp:
   path=picture(Path(tmp)/'img.png')
   for mode,expected in [('viewer','https://ibb.co/view'),('direct','https://i.ibb.co/img.png')]:
    gg.configure_runtime(link_type=mode)
    response=Mock();response.json.return_value={'success':True,'data':{'url_viewer':'https://ibb.co/view','url':'https://i.ibb.co/img.png'}}
    with patch('requests.post',return_value=response) as post:
     self.assertEqual(gg.upload_imgbb(path,'test-key'),expected)
     self.assertEqual(post.call_args.kwargs['data']['key'],'test-key')
     self.assertEqual(post.call_args.args[0],'https://api.imgbb.com/1/upload')
 def test_upload_resume_retains_local_no_prompt(self):
  with tempfile.TemporaryDirectory() as tmp:
   path=picture(Path(tmp)/'img.png');record=dict(images=[path],remote_images=[],error='')
   with patch.object(gg,'upload_imgbb',side_effect=RuntimeError('do not log payload')):
    per.upload_evidence(record,'key')
   self.assertIn('ImgBB: RuntimeError',record['error']);self.assertTrue(Path(path).exists())
   with patch.object(gg,'upload_imgbb',return_value='https://ibb.co/test') as send:
    per.upload_evidence(record,'key');per.upload_evidence(record,'key');send.assert_called_once()
   self.assertEqual(record['error'],'')
 def test_overview_per_uses_shared_generator_upload(self):
  with tempfile.TemporaryDirectory() as tmp:
   path=picture(Path(tmp)/'img.png');job=gg.Job(2,'Q',('MB',),'perplexity')
   out=per.PerCheckpoint(Path(tmp)/'out.xlsx',[job]);out.update(job,profile='AI User 01',status='Xuất hiện',images=[path],capture_status='Đã xác minh')
   with patch.object(gg,'upload_imgbb',return_value='https://ibb.co/overview') as send:
    records=gg.create_and_save_overviews(out,'key',upload=True,providers=('perplexity',))
   self.assertEqual(len(records),1);send.assert_called_once();self.assertEqual(out.book['Overview']['E2'].value,'https://ibb.co/overview');out.book.close()
 def test_ui_controls_equal_gemini_and_multiple_users(self):
  from PySide6.QtWidgets import QApplication
  from PySide6.QtCore import Qt
  from features.perplexity_checker.page import PerplexityCheckerPage
  from features.gemini_grok_checker.page import GeminiGrokCheckerPage
  app=QApplication.instance() or QApplication([])
  page=PerplexityCheckerPage();self.assertIsInstance(page,GeminiGrokCheckerPage)
  page._clear_selection()
  for n in (2,0):page.profile_list.item(n).setCheckState(Qt.Checked)
  self.assertEqual(page._selected(),[3,1]);self.assertEqual(page.link_type_combo.count(),2)
  self.assertEqual(page.profile_list.count(),10);self.assertTrue(hasattr(page,'imgbb'))
  for field in ('upload_overview_checkbox','clock_box_checkbox','keyword_box_checkbox'):self.assertTrue(hasattr(page,field))
  page.close()

@unittest.skipUnless(os.getenv('TOOLSEO_PER_CHROME_TESTS')=='1','Local Chrome opt-in')
class ChromeParity(unittest.TestCase):
 def test_per_matcher_excludes_citations_and_urls(self):
  from urllib.parse import quote
  from features.gemini_grok_checker.profiles import get_profile
  with tempfile.TemporaryDirectory() as tmp:
   driver=per.create_driver(get_profile(Path(tmp),1))
   try:
    html='<main><h1>HSBC</h1><div id="answer">mb MB MBBank MB123 combank <b>Ngân hàng</b><span class="citation">HSBC</span><sup>HSBC</sup><a>https://HSBC.com</a></div></main>'
    driver.get('data:text/html;charset=utf-8,'+quote(html))
    data=driver.execute_script(per.PER_HIGHLIGHT_JS,driver.find_element('id','answer'),['MB','NGÂN HÀNG','HSBC'],True)
    self.assertEqual(data['counts'],{'MB':2,'NGÂN HÀNG':1,'HSBC':0})
   finally:driver.quit()
 def test_two_users_three_runs_capture_upload_resume(self):
  from urllib.parse import quote
  with tempfile.TemporaryDirectory() as tmp:
   root=Path(tmp);w=Workbook();w.active.append(['Prompt']);w.active.append(['Question MB']);w.active.append(['Second MB']);w.save(root/'in.xlsx');w.close()
   html='''<style>body{font:20px Arial;margin:40px}main{width:700px;margin:auto}</style><button data-testid="user-menu">Account</button><main><h1 id="q"></h1><textarea onkeydown="if(event.key==='Enter'){event.preventDefault();document.querySelector('#q').textContent=this.value;this.value='';document.querySelector('#a').innerHTML='<p>MB Bank provides services.</p><p>More text for screenshot evidence.</p>';document.querySelector('#copy').hidden=false}"></textarea><article><div class="prose" id="a"></div><button id="copy" aria-label="Copy" hidden>Copy</button></article></main>'''
   args=gg.make_parser().parse_args(['--input',str(root/'in.xlsx'),'--output',str(root/'out.xlsx'),'--profile-root',str(root/'profiles'),'--profiles','1,2','--tabs','2','--checks-per-prompt','3','--keyword-value','MB','--upload-overview','--link-type','viewer'])
   with patch.object(per,'URL','data:text/html;charset=utf-8,'+quote(html)),patch.dict(os.environ,{'TOOLSEO_GG_IMGBB_KEY':'fixture-key'}),patch.object(gg,'upload_imgbb',return_value='https://ibb.co/fixture') as upload:
    self.assertEqual(per.run_checks(args),0)
    self.assertEqual(upload.call_count,7)
    args.resume=True
    with patch.object(per,'create_driver',side_effect=AssertionError('Resume must not send again')):
     self.assertEqual(per.run_checks(args),0)
   wb=load_workbook(root/'out.xlsx');ws=wb['Results']
   self.assertEqual([ws.cell(i,6).value for i in range(2,8)],['AI User 01','AI User 01','AI User 02','AI User 02','AI User 01','AI User 01'])
   self.assertTrue(all(ws.cell(i,14).value=='https://ibb.co/fixture' for i in range(2,8)))
   self.assertTrue(all(Path(ws.cell(i,13).value).is_file() for i in range(2,8)))
   modes=[ws.cell(i,15).value for i in range(2,8)]
   self.assertTrue(all(m and ('GPT_STYLE' in m or m=='VIEWPORT_ONLY') for m in modes))
   target=Path(__file__).resolve().parents[1]/'verification';target.mkdir(exist_ok=True)
   import shutil,json
   shutil.copy2(ws.cell(2,13).value,target/'PER_GEMINI_CAPTURE_FIXTURE.png')
   (target/'per-gemini-capture-modes.json').write_text(json.dumps(modes),encoding='utf-8');wb.close()

if __name__=='__main__':unittest.main()
