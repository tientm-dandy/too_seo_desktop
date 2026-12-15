"""Real Chrome rendering against LOCAL fixtures only. No provider login/network."""
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.parse import quote

from features.gemini_grok_checker import engine, smart_capture
from features.gemini_grok_checker.dom_scripts import HIGHLIGHT_JS


@unittest.skipUnless(os.environ.get('TOOLSEO_CHROME_TESTS')=='1','Enable TOOLSEO_CHROME_TESTS=1 for local Chrome fixtures')
class ChromeDOMTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from selenium import webdriver
        from selenium.webdriver.chrome.service import Service
        opts=webdriver.ChromeOptions()
        if os.environ.get('TOOLSEO_VISIBLE_TESTS')!='1':opts.add_argument('--headless=new')
        opts.add_argument('--window-size=1200,900')
        service=Service(os.environ['TOOLSEO_TEST_DRIVER']) if os.environ.get('TOOLSEO_TEST_DRIVER') else Service()
        cls.driver=webdriver.Chrome(options=opts,service=service)
        cls.driver.set_script_timeout(10)
        cls.driver.set_page_load_timeout(15)

    @classmethod
    def tearDownClass(cls):cls.driver.quit()

    def fixture(self, body, provider='gemini', spacer=0):
        response=(f'<model-response><message-content>{body}</message-content><button data-test-id="copy-button">Copy</button></model-response>'
                  if provider=='gemini' else f'<div data-message-author-role="assistant">{body}<button aria-label="Copy">Copy</button></div>')
        html=f'''<meta charset="utf-8"><title>ToolSEO local fixture</title><style>
        body{{font:22px Arial;margin:30px;background:white;color:#222}} main{{max-width:900px}}
        model-response,message-content,user-query{{display:block}} button{{font:18px Arial}}
        </style><aside>MB Bank hidden sidebar</aside><main><user-query>MB Bank prompt only</user-query>
        <div style="height:{spacer}px"></div>{response}</main><textarea placeholder="Ask"></textarea>'''
        self.driver.get('data:text/html;charset=utf-8,'+quote(html))
        snap=engine.snapshot(self.driver,provider)
        self.assertEqual(snap['count'],1)
        return snap['items'][0]['root']

    def test_cross_tags_hyperlinks_nfc_nfd_and_prompt_exclusion(self):
        root=self.fixture('<p><a href="https://example.com">MB <b>Bank</b></a> và THE<span>̉</span>. thẻ.</p><p hidden>MB Bank</p><button>MB Bank</button>')
        before=self.driver.execute_script('return arguments[0].innerHTML',root)
        result=self.driver.execute_script(HIGHLIGHT_JS,root,['MB Bank','thẻ','khong dau'],True)
        self.assertEqual(result['counts'],{'MB Bank':1,'thẻ':1,'khong dau':0})
        self.assertEqual(before,self.driver.execute_script('return arguments[0].innerHTML',root))

    def test_grok_assistant_scope_and_block_boundaries(self):
        root=self.fixture('<p>MB</p><p>Bank</p><ul><li>Không dấu</li><li>khong dau</li></ul>',provider='grok')
        result=self.driver.execute_script(HIGHLIGHT_JS,root,['MB Bank','khong dau'],False)
        self.assertEqual(result['counts'],{'MB Bank':1,'khong dau':1})

    def test_strict_case_whole_words_counts_and_red_boxes(self):
        root=self.fixture('<p>MB mb Mb Techcombank combank MBBank MB123 xMB MB_ MB-Bank (MB), MB.</p>')
        result=self.driver.execute_script(HIGHLIGHT_JS,root,['MB','mb','Mb','Bank'],True)
        self.assertEqual(result['counts'],{'MB':4,'mb':1,'Mb':1,'Bank':1})
        # Only whole-word matches are outlined, never the substring of a brand.
        rect_count=self.driver.execute_script(
            "return window.__ggHighlight?.ranges.length || 0")
        self.assertEqual(rect_count,7)
        self.driver.execute_script(smart_capture.RESTORE_JS)

    def test_unicode_boundaries_accent_and_case(self):
        root=self.fixture('<p>thẻ THẺ Thẻ thẻđỏ mãthẻ (thẻ), THE<span>̉</span>.</p>')
        result=self.driver.execute_script(HIGHLIGHT_JS,root,['thẻ','THẺ','Thẻ'],True)
        self.assertEqual(result['counts'],{'thẻ':2,'THẺ':2,'Thẻ':1})
        self.assertEqual(self.driver.execute_script(
            'return window.__ggHighlight.ranges.length'),5)
        self.driver.execute_script(smart_capture.RESTORE_JS)

    def test_many_matches_not_truncated(self):
        root=self.fixture('<p>'+'MB Bank '*650+'</p>')
        result=self.driver.execute_script(HIGHLIGHT_JS,root,['MB Bank'],False)
        self.assertEqual(result['count'],650)

    def test_overlay_tracks_zoom_scroll_and_dynamic_layout(self):
        root=self.fixture('<p>Ngân hàng <b>MB Bank</b> ở đây.</p>',spacer=900)
        self.driver.execute_script(HIGHLIGHT_JS,root,['MB Bank'],True)
        for factor in (1,.9,.8,.75):
            self.driver.execute_script('document.documentElement.style.zoom=arguments[0]',factor)
            self.driver.execute_script(smart_capture.ALIGN_JS,root,None,True)
            state=smart_capture.wait_layout(self.driver,root)
            self.assertTrue(state['valid'],(factor,state))
            self.assertTrue(state['aligned'])
        self.driver.execute_script("arguments[0].style.paddingTop='80px'",root)
        self.assertTrue(smart_capture.wait_layout(self.driver,root)['aligned'])

    def test_completion_controls_and_loading_states(self):
        root=self.fixture('<p>MB Bank</p>')
        snap=engine.snapshot(self.driver,'gemini')
        self.assertTrue(snap['items'][0]['complete'])
        self.assertFalse(snap['generating'])
        self.driver.execute_script("arguments[0].setAttribute('aria-busy','true')",root)
        self.assertTrue(engine.snapshot(self.driver,'gemini')['generating'])

    def test_fresh_viewport_capture_and_restoration(self):
        root=self.fixture('<p>Đây là <b>MB Bank</b>, một câu trả lời để kiểm thử ảnh.</p>',spacer=300)
        with tempfile.TemporaryDirectory() as temp,patch.object(smart_capture,'browser_zoom',return_value=1),patch.object(engine,'_full_window_capture',side_effect=RuntimeError('fixture fallback')):
            before=self.driver.execute_script('return [document.documentElement.style.zoom,scrollY]')
            paths,mode=engine.capture(self.driver,root,('MB Bank',),Path(temp)/'ảnh có dấu.png')
            self.assertEqual(mode,'VIEWPORT_ONLY')
            smart_capture.validate_image(Path(paths[0]))
            self.assertEqual(before,self.driver.execute_script('return [document.documentElement.style.zoom,scrollY]'))
            self.assertEqual(self.driver.execute_script('return document.querySelectorAll("[data-toolseo-gg-overlay]").length'),0)

    def test_smart_capture_keyword_priority_at_75(self):
        root=self.fixture('<p>MB Bank là keyword.</p>',spacer=2500)
        prompt=self.driver.find_element('css selector','user-query')
        self.driver.execute_script(HIGHLIGHT_JS,root,['MB Bank'],True)
        try:
            with patch.object(smart_capture,'browser_zoom',return_value=1):
                state=smart_capture.prepare(self.driver,root,prompt)
            self.assertTrue(state['valid'])
            self.assertEqual(float(self.driver.execute_script('return document.documentElement.style.zoom')),.75)
        finally:self.driver.execute_script(smart_capture.RESTORE_JS)

    def test_popup_cover_rejected(self):
        root=self.fixture('<p>MB Bank</p>')
        self.driver.execute_script(HIGHLIGHT_JS,root,['MB Bank'],True)
        self.driver.execute_script("const e=document.createElement('div');e.style='position:fixed;inset:0;background:white;z-index:999999';document.body.appendChild(e)")
        with patch.object(smart_capture,'browser_zoom',return_value=1),self.assertRaises(RuntimeError):
            smart_capture.prepare(self.driver,root)
        self.driver.execute_script(smart_capture.RESTORE_JS)
