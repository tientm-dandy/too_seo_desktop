import json
import subprocess
import unittest
from unittest.mock import Mock, patch
from features.gemini_grok_checker import smart_capture

class AbsentCaptureTests(unittest.TestCase):
    def test_long_answer_scrolls_to_prompt(self):
        script = r'''
const align=new Function(SCRIPT);
let scroll=1800;
global.innerWidth=1200;global.innerHeight=900;
global.window={scrollBy:(_x,y)=>{scroll+=y}};
global.getComputedStyle=()=>({overflowY:'auto'});
function rect(top,height){return {x:40,y:top-scroll,left:40,right:940,top:top-scroll,bottom:top-scroll+height,width:900,height};}
const sc={scrollHeight:4000,clientHeight:900,get scrollTop(){return scroll},set scrollTop(v){scroll=v}};
const prompt={isConnected:true,parentElement:sc,getBoundingClientRect:()=>rect(100,80),scrollIntoView:()=>{scroll=100},contains:e=>e===prompt};
const root={isConnected:true,parentElement:sc,getBoundingClientRect:()=>rect(200,3000),contains:e=>e===root};
global.document={elementFromPoint:(_x,y)=>y<140?prompt:root};
const before=align(root,prompt,false,true);
const after=align(root,prompt,true,true);
if(before.valid||!after.valid||!after.both||scroll!==40)throw Error(JSON.stringify({before,after,scroll}));
if(align(root,null,true,true).valid)throw Error('Missing prompt accepted');
'''.replace('SCRIPT',json.dumps(smart_capture.ALIGN_JS))
        result=subprocess.run(['node','-e',script],capture_output=True,text=True)
        self.assertEqual(result.returncode,0,result.stderr)

    def test_no_fallback_that_drops_prompt(self):
        driver=Mock();driver.execute_script.return_value=1
        root=object();prompt=object()
        with patch.object(smart_capture,'browser_zoom',return_value=1),patch.object(smart_capture,'wait_layout',return_value={'valid':False}) as wait:
            with self.assertRaises(RuntimeError):
                smart_capture.prepare(driver,root,prompt,prompt_first=True)
        self.assertTrue(wait.call_args_list)
        for call in wait.call_args_list:
            self.assertEqual(call.args,(driver,root,prompt))
            self.assertTrue(call.kwargs['prompt_first'])

    def test_missing_prompt_is_rejected(self):
        with self.assertRaises(RuntimeError):
            smart_capture.prepare(Mock(),object(),prompt_first=True)
