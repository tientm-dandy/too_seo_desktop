"""Run actual PER run_batch with minimal in-memory Gemini/adapter stubs."""
import sys,types,importlib
from pathlib import Path
from unittest.mock import patch
from types import SimpleNamespace
root=Path(__file__).resolve().parents[1];sys.path.insert(0,str(root))
import features.gemini_grok_checker as package
engine=types.ModuleType('features.gemini_grok_checker.engine')
engine.ExcelCheckpoint=object
engine.CheckpointError=type('CheckpointError',(Exception,),{})
engine.DONE=('Xuất hiện','Không xuất hiện')
events=[]
engine.safe_url=lambda driver:driver.current_url
engine.emit_ui_event=lambda *args,**kw:events.append(('event',args[0]))
engine.emit_result_event=lambda output,job:events.append(('result',job.prompt))
engine.log=lambda *args: events.append(('log',args))
sys.modules['features.gemini_grok_checker.engine']=engine
package.engine=engine
scripts=types.ModuleType('features.gemini_grok_checker.dom_scripts');scripts.HIGHLIGHT_JS="String(s||'').normalize('NFC')";scripts.FIND_PROMPT_JS='';sys.modules[scripts.__name__]=scripts
profiles=types.ModuleType('features.gemini_grok_checker.profiles');profiles.get_profile=lambda *a:None;profiles.parse_profiles=lambda *a:None;profiles.profile_lock=lambda *a:None;sys.modules[profiles.__name__]=profiles
adapter=types.ModuleType('features.perplexity_checker.adapter')
adapter.URL='https://www.perplexity.ai/';adapter.BARRIERS={'AUTH_REQUIRED','RATE_LIMITED'}
adapter.PerError=type('PerError',(RuntimeError,),{'__init__':lambda self,status,message='': (RuntimeError.__init__(self,message or status),setattr(self,'status',status))[0]})
adapter.Completion=object
adapter.create_driver=lambda *a:None
adapter.require_authenticated=lambda driver,stop:None
adapter.snapshot=lambda d: {'url':d.current_url,'text':'good answer','root':object(),'barrier':'','generating':False,'completed':True}
adapter.submit=lambda d,prompt,stop: events.append(('send',prompt,d.current_window_handle)) or SimpleNamespace(observe=lambda *args:True)
sys.modules[adapter.__name__]=adapter
from features.perplexity_checker import gemini_flow as per
class Switch:
 def __init__(self,driver):self.driver=driver
 def new_window(self,_):
  d=self.driver; name=f'tab{len(d.window_handles)+1}';d.window_handles.append(name);d.current_window_handle=name;events.append(('new',name))
 def window(self,handle):
  self.driver.current_window_handle=handle
  events.append(('switch',handle))
class Driver:
 def __init__(self):self.window_handles=['startup'];self.current_window_handle='startup';self.current_url='about:blank';self.switch_to=Switch(self)
 def get(self,url):self.current_url=url;events.append(('get',self.current_window_handle,url))
 def close(self):self.window_handles.remove(self.current_window_handle);events.append(('close',self.current_window_handle))
class Out:
 def __init__(self):self.states={};self.results={}
 def save_runtime(self,job,profile,state,**kw):self.states[job.prompt]=state;events.append(('checkpoint',job.prompt,state))
 def update(self,job,**kw):self.results[job.prompt]=kw;events.append(('saved',job.prompt))
 def keyword_done(self,job):return bool(self.results.get(job.prompt,{}).get('status')=='Xuất hiện')
class Job:
 def __init__(self,prompt):self.prompt=prompt;self.excel_row=2;self.check_index=1
 def __repr__(self):return self.prompt

def finish_answer(driver,job,snap,profile,output,pictures,key,stop):
 events.append(('finish',job.prompt,driver.current_window_handle))
 output.update(job,status='Xuất hiện',profile=profile.name)

with patch.object(per,'finish_answer',finish_answer):
 d=Driver();out=Out()
 status=per.run_batch(d,[Job('A'),Job('B'),Job('C')],SimpleNamespace(name='AI User 01'),out,Path('/tmp'),' ',lambda:False)
 assert status is None
 assert d.window_handles==['startup'],d.window_handles
 assert [v for v in events if v[0]=='send']==[('send','A','startup'),('send','B','tab2'),('send','C','tab3')]
 assert [v for v in events if v[0]=='finish']==[('finish','A','startup'),('finish','B','tab2'),('finish','C','tab3')]
 assert events.index(('finish','A','startup'))<events.index(('new','tab2'))
 assert events.index(('finish','B','tab2'))<events.index(('new','tab3'))
 assert [v for v in events if v[0]=='close']==[('close','tab3'),('close','tab2')]
 print('SCHEDULER PASS: strictly A -> B -> C; startup reused; only 3 tabs; extra tabs closed')
 for e in events:print(e)
