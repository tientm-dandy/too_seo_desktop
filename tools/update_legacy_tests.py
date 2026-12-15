from pathlib import Path
p=Path('tests/test_gg_selenium_multi_profiles.py')
s=p.read_text(encoding='utf-8')
at=s.index('\n\nclass MultiProfileTests')
s=s[:at]+'''

def evidence(folder):
    from PIL import Image,ImageDraw
    p=Path(folder)/'evidence.png'
    im=Image.new('RGB',(640,480),'white');ImageDraw.Draw(im).rectangle((20,20,200,60),fill='red');im.save(p);im.close()
    return [str(p)]
''' + s[at:]
s=s.replace("count=1,matched=['MB Bank'])", "count=1,matched=['MB Bank'],images=evidence(tmp),capture_status='Đã xác minh')")
s=s.replace("status='Không xuất hiện',answer='another')", "status='Không xuất hiện',answer='another',images=evidence(tmp),capture_status='Đã xác minh')")
s=s.replace("answer=job.keyword_label,matched=list(job.keywords),count=1)", "answer=job.keyword_label,matched=list(job.keywords),count=1,images=evidence(tmp),capture_status='Đã xác minh')")
s=s.replace("self.assertIn('run_batch(driver,batch',src)", "self.assertIn('provider_batches(pending,profiles,args.tabs)',src)")
a=s.index('    def test_viewport_fallback_is_labeled_and_zoom_restored');b=s.index('    def test_uncertain_answer',a)
s=s[:a]+'''    def test_viewport_fallback_is_labeled_and_zoom_restored(self):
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
            with patch.object(engine.smart_capture,'prepare'),patch.object(engine,'_full_window_capture',side_effect=RuntimeError('foreground')):
                paths,mode=engine.capture(driver,object(),('MB Bank',),Path(temp)/'capture.png',absent=True)
            self.assertEqual(len(paths),1)
            self.assertEqual(mode,'VIEWPORT_ONLY')
            engine.smart_capture.validate_image(Path(paths[0]))
            self.assertIn(engine.smart_capture.RESTORE_JS,driver.calls)

''' +s[b:]
s=s.replace('        class Driver:\n            class Switch:', "        class Driver:\n            current_url='https://grok.com/c/fixture'\n            class Switch:")
s=s.replace("return dict(profile=profile.name,status='Không xuất hiện',answer='unrelated')", "return dict(profile=profile.name,status='Không xuất hiện',answer='unrelated',images=evidence(temp),capture_status='Đã xác minh')")
p.write_text(s,encoding='utf-8')
