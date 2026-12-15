import json
import subprocess
import unittest
from features.gemini_grok_checker.dom_scripts import FIND_PROMPT_JS

class PromptLookupTests(unittest.TestCase):
    def test_exact_visible_prompt_before_answer_without_known_selector(self):
        script=r'''
const find=new Function(SCRIPT);
global.Node={DOCUMENT_POSITION_FOLLOWING:4};
function element(text,order,excluded=false,visible=true){return {innerText:text,isConnected:true,
 getClientRects:()=>visible?[{}]:[],closest:()=>excluded?{}:null,
 contains(e){return e===this},compareDocumentPosition:e=>order<e.order?4:2,order};}
const root=element('An answer repeating My question',10);
const sidebar=element('My question',1,true);
const earlier=element('My question',2);
const prompt=element('My  question',8);
const later=element('My question',12);
const hidden=element('My question',9,false,false);
let all=[sidebar,earlier,prompt,later,hidden,root];
global.document={querySelectorAll:s=>s==='known'?[]:all};
if(find(root,['known'],'My question')!==prompt)throw Error('Wrong prompt');
if(find(root,['known'],'Different question')!==null)throw Error('Unrelated prompt accepted');
all=[sidebar,later,hidden,root];
if(find(root,['known'],'My question')!==null)throw Error('Unsafe fallback');
'''.replace('SCRIPT',json.dumps(FIND_PROMPT_JS))
        result=subprocess.run(['node','-e',script],capture_output=True,text=True)
        self.assertEqual(result.returncode,0,result.stderr)
