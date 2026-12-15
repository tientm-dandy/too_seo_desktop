import contextlib,io,json,tempfile,unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock,patch
from selenium.common.exceptions import StaleElementReferenceException
from features.gemini_grok_checker import engine as e

class Clock:
 def __init__(self): self.t=0
 def now(self): return self.t
 def sleep(self,n): self.t+=n

class StabilityTests(unittest.TestCase):
 def setUp(self):
  self.temp=tempfile.TemporaryDirectory();self.base=Path(self.temp.name)
  self.profile=SimpleNamespace(name='AI User 01',number=1)
 def tearDown(self):self.temp.cleanup()
 def snap(self,**kwargs):
  data=dict(items=[dict(id='new',text='MB answer',root='root',complete=False)],count=1,generating=False,
   composerReady=True,composerEmpty=True,busy=False,toolActive=False,error='',quota='')
  data.update(kwargs);return data
 def wait(self,snap,timeout=35):
  clock=Clock();before={'count':0,'items':[]};callback=Mock();before['_progress']=callback
  with patch.object(e.time,'monotonic',clock.now),patch.object(e.time,'sleep',clock.sleep),patch.object(e,'snapshot',return_value=snap),patch.object(e,'is_login_page',return_value=False),patch.object(e,'log'):
   result=e.wait_answer(Mock(),'grok',before,None,timeout=timeout)
  return result,callback,clock.t
 def test_stable_fallback_requires_30_seconds(self):
  result,callback,elapsed=self.wait(self.snap())
  self.assertEqual(result[0],'Hoàn tất');self.assertGreaterEqual(elapsed,30)
  self.assertEqual(callback.call_args.args[2]['reason'],'STABLE_IDLE_30S')
 def test_not_complete_when_busy_tool_error_or_composer_unknown(self):
  for changes in [dict(toolActive=True),dict(busy=True),dict(composerReady=False),dict(composerEmpty=None),dict(generating=True)]:
   with self.subTest(changes=changes):
    result,cb,_=self.wait(self.snap(**changes));self.assertEqual(result[0],'Timeout');self.assertEqual(result[1],'MB answer')
 def test_typing_stale_retries_before_one_send(self):
  first=Mock();first.click.side_effect=StaleElementReferenceException()
  second=Mock();second.tag_name='textarea';button=Mock();driver=Mock();driver.find_elements.return_value=[button]
  with patch.object(e,'find_composer',side_effect=[first,second,second]),patch.object(e,'_composer_value',return_value='Q'),patch.object(e,'snapshot',side_effect=[{'count':0,'items':[]},self.snap()]),patch.object(e,'log'):
   before=e.submit(driver,'grok','Q')
  button.click.assert_called_once();self.assertEqual(before['_submission_state'],'SUBMITTED')
 def test_stale_at_send_never_reclicks_or_presses_enter(self):
  composer=Mock();composer.tag_name='textarea';button=Mock();button.click.side_effect=StaleElementReferenceException()
  driver=Mock();driver.find_elements.return_value=[button];transitions=[]
  with patch.object(e,'find_composer',return_value=composer),patch.object(e,'_composer_value',return_value='Q'),patch.object(e,'snapshot',return_value={'count':0,'items':[]}):
   before=e.submit(driver,'grok','Q',on_transition=lambda state,*args:transitions.append(state))
  self.assertEqual(transitions,['NOT_SENT','SUBMITTING','SUBMISSION_UNCERTAIN'])
  button.click.assert_called_once();self.assertEqual(before['_submission_state'],'SUBMISSION_UNCERTAIN')
  self.assertNotIn('\ue007',[arg for call in composer.send_keys.call_args_list for arg in call.args])
 def test_find_composer_skips_stale(self):
  stale=Mock();stale.is_displayed.side_effect=StaleElementReferenceException();fresh=Mock()
  driver=Mock();driver.find_elements.return_value=[stale,fresh]
  self.assertIs(e.find_composer(driver,'grok'),fresh)
 def driver(self):
  driver=Mock();driver._toolseo_preserve_tabs=False;driver.current_window_handle='tab'
  driver.current_url='https://grok.com/c/test'
  return driver
 def test_batch_failure_isolated_and_resume_never_submits(self):
  jobs=[e.Job(1,'Q',('MB',),'grok',i) for i in (1,2,3)]
  out=e.ExcelCheckpoint(self.base/'batch.xlsx',jobs);driver=self.driver();send_count=[]
  def submit(driver,provider,prompt,on_transition=None):
   before={'count':0,'items':[]};on_transition('SUBMITTING',before,{'sent_at':'now'});on_transition('SUBMITTED',before,{})
   send_count.append(1);return before
  def run(driver,job,*args):
   if job.check_index==2:
    args[0]['_progress']('PENDING','partial answer',{'reason':'COMPOSER_NOT_READY'})
    raise RuntimeError('DOM replaced')
   return dict(profile='AI User 01',status='Xuất hiện',answer='MB answer',count=1,matched=['MB'],conversation_url='https://grok.com/c/test')
  with patch.object(e,'submit',side_effect=submit),patch.object(e,'_new_job_tab',return_value='tab'),patch.object(e,'_release_job_tab'),patch.object(e,'run_job',side_effect=run),patch.object(e,'log'),patch.object(e,'emit_ui_event'):
   e.run_batch(driver,jobs,self.profile,out,self.base,None,'')
  self.assertEqual(len(send_count),3)
  self.assertTrue(out.keyword_done(jobs[0]));self.assertTrue(out.keyword_done(jobs[2]))
  self.assertEqual(out.sheet.cell(out.positions[jobs[1].key],10).value,'partial answer')
  self.assertTrue(out.needs_observation(jobs[1]))
  loaded=e.ExcelCheckpoint(out.path,jobs,True)
  with patch.object(e,'submit') as send,patch.object(e,'snapshot',return_value=self.snap()),patch.object(e,'run_job',return_value=dict(profile='AI User 01',status='Không xuất hiện',answer='answer',conversation_url='https://grok.com/c/test')),patch.object(e,'_release_job_tab'):
   e.resume_observation(driver,jobs[1],self.profile,loaded,self.base,None,'')
   send.assert_not_called()
  self.assertTrue(loaded.keyword_done(jobs[1]))
 def test_no_url_retained_and_never_resent(self):
  job=e.Job(1,'Q',('MB',),'grok');out=e.ExcelCheckpoint(self.base/'no-url.xlsx',[job]);driver=self.driver()
  out.save_runtime(job,profile='AI User 01',state='SUBMITTING',status='Đang theo dõi')
  with patch.object(e,'_release_job_tab') as close,patch.object(e,'submit') as send,patch.object(e,'log'):
   e._preserve_or_release(driver,job,out,'tab');close.assert_not_called()
   e.run_batch(driver,[job],self.profile,out,self.base,None,'');send.assert_not_called()
   e.resume_observation(driver,job,self.profile,out,self.base,None,'');send.assert_not_called()
  self.assertTrue(driver._toolseo_preserve_tabs)
 def test_stop_preserves_all_dispatched_tabs(self):
  jobs=[e.Job(1,'Q',('MB',),'grok',i) for i in (1,2,3)];out=e.ExcelCheckpoint(self.base/'stop.xlsx',jobs)
  marker=self.base/'stop.flag';sent=[]
  def submit(driver,provider,prompt,on_transition):
   before={'count':0,'items':[]};on_transition('SUBMITTING',before,{});sent.append(1)
   if len(sent)==3:marker.write_text('{"source":"ui_stop_button"}')
   return before
  with patch.object(e,'submit',side_effect=submit),patch.object(e,'_new_job_tab',return_value='tab'),patch.object(e,'snapshot',return_value=self.snap()),patch.object(e,'_release_job_tab'),patch.object(e,'log'),patch.object(e,'emit_ui_event'):
   e.run_batch(self.driver(),jobs,self.profile,out,self.base,marker,'')
  for job in jobs:
   self.assertEqual(out.runtime(job)['state'],'STOPPED')
   self.assertEqual(out.sheet.cell(out.positions[job.key],10).value,'MB answer')
   self.assertIn('ui_stop_button',out.runtime(job)['evidence'])
 def test_checkpoint_failure_keeps_tab_open(self):
  job=e.Job(1,'Q',('MB',),'grok');out=e.ExcelCheckpoint(self.base/'disk-failure.xlsx',[job]);driver=self.driver()
  def submit(driver,provider,prompt,on_transition):
   before={'count':0,'items':[]};on_transition('SUBMITTING',before,{});return before
  result=dict(profile='AI User 01',status='Không xuất hiện',answer='answer',conversation_url='https://grok.com/c/test')
  with patch.object(e,'submit',side_effect=submit),patch.object(e,'_new_job_tab',return_value='tab'),patch.object(e,'run_job',return_value=result),patch.object(out,'update',side_effect=e.CheckpointError('disk full')),patch.object(e,'_release_job_tab') as release,patch.object(e,'log'),patch.object(e,'emit_ui_event'):
   with self.assertRaises(e.CheckpointError):e.run_batch(driver,[job],self.profile,out,self.base,None,'')
   release.assert_not_called()
  self.assertTrue(driver._toolseo_preserve_tabs)

 def test_four_batch_sizes_and_independent_jobs(self):
  for prompts,checks,tabs in [(1,1,1),(1,3,3),(5,3,3),(43,3,3)]:
   with self.subTest(prompts=prompts,checks=checks):
    jobs=[e.Job(row,'Q',('MB',),'grok',check) for row in range(1,prompts+1) for check in range(1,checks+1)]
    out=e.ExcelCheckpoint(self.base/f'tier{prompts}-{checks}.xlsx',jobs)
    def submit(driver,provider,prompt,on_transition):
     before={'count':0,'items':[]};on_transition('SUBMITTING',before,{});on_transition('SUBMITTED',before,{});return before
    def result(driver,job,*args):return dict(profile='AI User 01',status='Không xuất hiện',answer='answer',conversation_url=f'https://grok.com/c/{job.excel_row}-{job.check_index}')
    with patch.object(e,'submit',side_effect=submit) as send,patch.object(e,'_new_job_tab',return_value='tab'),patch.object(e,'_release_job_tab'),patch.object(e,'run_job',side_effect=result),patch.object(e,'log'),patch.object(e,'emit_ui_event'):
     for i in range(0,len(jobs),tabs):e.run_batch(self.driver(),jobs[i:i+tabs],self.profile,out,self.base,None,'')
    self.assertEqual(send.call_count,prompts*checks)
    self.assertTrue(all(out.keyword_done(j) for j in jobs))
    self.assertEqual(len({out.runtime(j)['job_id'] for j in jobs}),len(jobs))
    self.assertEqual(out.summary.max_column,6)

if __name__=='__main__': unittest.main()
