"""Isolated verification harness: no third-party Selenium package needed."""
import sys, types, importlib, pathlib, unittest
from unittest.mock import patch
from pathlib import Path
root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root))
# Only adapter.py needs Selenium's definitions at import time.
selenium=types.ModuleType('selenium');selenium.webdriver=types.ModuleType('selenium.webdriver')
common=types.ModuleType('selenium.webdriver.common');by=types.ModuleType('selenium.webdriver.common.by');keys=types.ModuleType('selenium.webdriver.common.keys')
by.By=type('By',(),{'CSS_SELECTOR':'css selector','TAG_NAME':'tag name'});keys.Keys=type('Keys',(),{'ENTER':'ENTER'})
exc=types.ModuleType('selenium.common.exceptions')
for name in ('ElementClickInterceptedException','ElementNotInteractableException','StaleElementReferenceException','WebDriverException'):
 setattr(exc,name,type(name,(Exception,),{}))
sys.modules.update({'selenium':selenium,'selenium.webdriver':selenium.webdriver,'selenium.webdriver.common':common,'selenium.webdriver.common.by':by,'selenium.webdriver.common.keys':keys,'selenium.common':types.ModuleType('selenium.common'),'selenium.common.exceptions':exc})
from features.perplexity_checker import adapter as a
class FakeEditor:
 def __init__(self,driver):self.driver=driver;self.value=''
 def is_displayed(self):return True
 def is_enabled(self):return True
 def click(self):pass
 def send_keys(self,value):
  if value=='ENTER': self.driver.send_by_enter+=1
  else:self.value+=value
class FakeButton:
 def __init__(self,driver):self.driver=driver;self.count=0
 def click(self):
  self.count+=1
  if self.driver.send_works:
   self.driver.url='https://www.perplexity.ai/search/test123';self.driver.editor.value='';self.driver.sent=True
class FakeDriver:
 def __init__(self,send_works=True):
  self.editor=FakeEditor(self);self.button=FakeButton(self)
  self.url='https://www.perplexity.ai/';self.sent=False
  self.send_works=send_works;self.send_by_enter=0
 def find_elements(self,_,query):
  if query=='button':return []
  return [self.editor]
 def execute_script(self,script,*args):
  if script==a.SNAPSHOT_JS:return dict(barrier='',logged_out=False,composer=True,composer_text=self.editor.value,user_messages=['Test MB'] if self.sent else [],root=None,text='',url=self.url,generating=False)
  if script==a.SEND_BUTTON_JS:return self.button
  if script.startswith('return ((\'value\''):return self.editor.value
  raise AssertionError('unexpected JS '+script[:75])
class FakeClock:
 def __init__(self):self.t=0
 def monotonic(self):self.t+=0.31;return self.t
 def sleep(self,seconds):self.t+=seconds
class Tests(unittest.TestCase):
 def test_explicit_button_click_succeeds_and_stops_before_multiple(self):
  d=FakeDriver();c=FakeClock()
  with patch.object(a.time,'monotonic',c.monotonic),patch.object(a.time,'sleep',c.sleep):
   state=a.submit(d,'Test MB')
  self.assertIsInstance(state,a.Completion)
  self.assertEqual(d.button.count,1)
  self.assertEqual(d.send_by_enter,0)
  self.assertTrue(d.sent)
 def test_failure_stays_unsent_and_never_marks_submitted(self):
  d=FakeDriver(False);c=FakeClock()
  with patch.object(a.time,'monotonic',c.monotonic),patch.object(a.time,'sleep',c.sleep):
   with self.assertRaises(a.PerError) as caught:a.submit(d,'Test MB')
  self.assertEqual(caught.exception.status,'SEND_NOT_CONFIRMED')
  self.assertEqual(d.button.count,2)
  self.assertEqual(d.send_by_enter,0)
  self.assertEqual(d.editor.value,'Test MB')
 def test_missing_send_arrow_does_not_fall_back_to_enter(self):
  class MissingArrowDriver(FakeDriver):
   def execute_script(self,script,*args):
    if script==a.SEND_BUTTON_JS:return None
    return super().execute_script(script,*args)
  d=MissingArrowDriver();c=FakeClock()
  with patch.object(a.time,'monotonic',c.monotonic),patch.object(a.time,'sleep',c.sleep):
   with self.assertRaises(a.PerError) as caught:a.submit(d,'Test MB')
  self.assertEqual(caught.exception.status,'SEND_BUTTON_NOT_FOUND')
  self.assertEqual(d.button.count,0)
  self.assertEqual(d.send_by_enter,0)
  self.assertEqual(d.editor.value,'Test MB')
 def test_submitted_detection_uses_search_url_or_user_message(self):
  self.assertTrue(a._submitted({'url':'https://www.perplexity.ai/search/abc'},'A','https://www.perplexity.ai/',''))
  self.assertTrue(a._submitted({'url':'https://www.perplexity.ai/','user_messages':['A']},'A','https://www.perplexity.ai/',''))
  self.assertFalse(a._submitted({'url':'https://www.perplexity.ai/','composer_text':'A'},'A','https://www.perplexity.ai/',''))
if __name__=='__main__':unittest.main(verbosity=2)
