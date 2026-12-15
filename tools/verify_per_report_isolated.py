"""Validate the user-facing PER 6-column report and private Resume checkpoint.

No real browser/account is used. This test generates a temporary Excel report.
"""
import sys
import types
import tempfile
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET
from types import SimpleNamespace

root=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(root))
selenium=types.ModuleType('selenium');selenium.webdriver=types.ModuleType('selenium.webdriver')
common=types.ModuleType('selenium.webdriver.common');by=types.ModuleType('selenium.webdriver.common.by')
by.By=type('By',(),{'CSS_SELECTOR':'css selector','TAG_NAME':'tag name'})
exc=types.ModuleType('selenium.common.exceptions')
for name in ('ElementClickInterceptedException','ElementNotInteractableException','StaleElementReferenceException','WebDriverException'):
 setattr(exc,name,type(name,(Exception,),{}))
sys.modules.update({'selenium':selenium,'selenium.webdriver':selenium.webdriver,
 'selenium.webdriver.common':common,'selenium.webdriver.common.by':by,
 'selenium.common':types.ModuleType('selenium.common'),'selenium.common.exceptions':exc})
from features.gemini_grok_checker import engine as gg
from features.perplexity_checker.gemini_flow import PerCheckpoint

ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def content(path):
 with ZipFile(path) as z:
  book=ET.fromstring(z.read('xl/workbook.xml'))
  sheets=book.find('s:sheets',ns)
  assert len(sheets)==1 and sheets[0].get('name')=='PER', [(e.get('name')) for e in sheets]
  shared=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   tree=ET.fromstring(z.read('xl/sharedStrings.xml'))
   shared=[''.join(t.text or '' for t in si.iter('{%s}t'%ns['s'])) for si in tree]
  ws=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
  values={}
  for c in ws.findall('.//s:sheetData/s:row/s:c',ns):
   v=c.find('s:v',ns)
   if v is None:
    txt=''.join(t.text or '' for t in c.iter('{%s}t'%ns['s']))
   elif c.get('t')=='s':txt=shared[int(v.text)]
   else:txt=v.text
   values[c.get('r')]=txt
  return values

with tempfile.TemporaryDirectory() as folder:
 path=Path(folder)/'Perplexity_output.xlsx'
 jobs=[gg.Job(2,'Chứng chỉ tiền gửi ngân hàng',('MB','Vietcombank'),'perplexity',i) for i in (1,2)]
 out=PerCheckpoint(path,jobs,False)
 cfg=SimpleNamespace(profile_root=folder,tabs=2,link_type='viewer',no_keyword_box=False,no_clock_box=False,resume=False)
 out.validate_config(cfg,[1])
 out.export_public()
 initial=content(path)
 assert [initial.get(chr(65+i)+'1') for i in range(6)]==list(PerCheckpoint.PUBLIC_HEADERS),initial
 assert initial['A2']=='1' and initial['B2']==jobs[0].prompt
 assert 'G2' not in initial
 out.update(jobs[0],profile='AI User 01',status='Xuất hiện', matched=['Vietcombank'],
            remote_images=['https://ibb.co/abcd'],links=['https://www.vietcombank.com.vn/abc'],capture_status='Đã xác minh')
 out.update(jobs[1],profile='AI User 01',status='Không xuất hiện', matched=[],
            remote_images=['https://ibb.co/defg'],links=[],capture_status='Đã xác minh')
 values=content(path)
 assert '1. https://ibb.co/abcd' in values['C2'] and '2. https://ibb.co/defg' in values['C2'], values
 assert '1. Xuất hiện' in values['D2'] and '2. Không xuất hiện' in values['D2'],values
 assert '1. https://www.vietcombank.com.vn/abc' in values['E2'] and '2. Không có link' in values['E2'],values
 assert '1. Vietcombank' in values['F2'] and '2. Không có' in values['F2'], values
 checkpoint=PerCheckpoint.checkpoint_for(path)
 with ZipFile(checkpoint) as z:
  raw=z.read('xl/workbook.xml').decode()
  assert all(x in raw for x in ('Results','Tong_hop','_PER_CONFIG')),raw
 out.book.close()
 resumed=PerCheckpoint(path,jobs,True)
 resumed.validate_config(cfg,[1]);resumed.export_public()
 assert content(path)['D2']==values['D2']
 resumed.book.close()
 print('PER REPORT PASS: one sheet PER, exactly six headers, two numbered checks, checkpoint preserved and Resume succeeds')
