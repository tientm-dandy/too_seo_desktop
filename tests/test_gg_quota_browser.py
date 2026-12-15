"""Optional real Chromium DOM fixture; not dependent on live Gemini/Grok accounts."""
from __future__ import annotations
import shutil
import unittest
from importlib.util import find_spec
from pathlib import Path
from features.gemini_grok_checker.dom_scripts import SNAPSHOT_JS,PROVIDERS

BROWSER=shutil.which('chromium') or shutil.which('google-chrome')


@unittest.skipUnless(BROWSER and find_spec('playwright'), 'Chromium/Playwright not available')
class QuotaDomBrowserTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from playwright.sync_api import sync_playwright
        cls.playwright=sync_playwright().start()
        cls.browser=cls.playwright.chromium.launch(executable_path=BROWSER,
                                                    headless=True,args=['--no-sandbox','--disable-dev-shm-usage'])

    @classmethod
    def tearDownClass(cls):
        cls.browser.close()
        cls.playwright.stop()

    def extract(self,html,provider):
        page=self.browser.new_page()
        try:
            page.set_content(html)
            fn='(params)=>{const result=(function(){'+SNAPSHOT_JS+'}).apply(null,params); return {quota:result.quota,error:result.error,count:result.count}}'
            return page.evaluate(fn,[provider,PROVIDERS[provider]['answer'],PROVIDERS[provider]])
        finally:
            page.close()

    def test_assistant_quotes_quota_but_does_not_trigger(self):
        snap=self.extract('<model-response><div>Research note: You have reached your daily message limit is an error to explain.</div></model-response>', 'gemini')
        self.assertEqual(snap['quota'],'')
        self.assertEqual(snap['count'],1)

    def test_gemini_warning_triggers(self):
        snap=self.extract('<model-response><div>Normal answer</div></model-response><div role="alert">You have reached your daily message limit. Try again later</div>', 'gemini')
        self.assertIn('limit',snap['quota'])

    def test_grok_status_message_triggers(self):
        snap=self.extract('<div data-testid="assistant-message">Normal answer</div><span role="status">Quota exceeded for today</span>', 'grok')
        self.assertIn('Quota exceeded',snap['quota'])

    def test_navigation_and_user_prompt_do_not_trigger(self):
        snap=self.extract('<nav><span>You have reached your usage limit</span></nav><user-query>You have reached your usage limit?</user-query><model-response>Yes.</model-response>', 'gemini')
        self.assertEqual(snap['quota'],'')

    def test_vietnamese_quota_banner_is_recognized(self):
        snap=self.extract('<div role="alert">Bạn đã đạt giới hạn sử dụng hôm nay</div>', 'gemini')
        self.assertIn('giới hạn',snap['quota'])

    def test_user_composer_quota_quote_does_not_trigger(self):
        snap=self.extract('<div role="textbox" contenteditable="true"><span>How does "Usage limit reached" work?</span></div>', 'grok')
        self.assertEqual(snap['quota'],'')

    def test_grok_markdown_assistant_quote_does_not_trigger(self):
        snap=self.extract('<div class="message-row"><div class="response-content-markdown"><p>Rate limit exceeded means the user should wait.</p></div><div class="action-buttons"></div></div>', 'grok')
        self.assertEqual(snap['quota'],'')

    def test_network_error_does_not_trigger_quota(self):
        snap=self.extract('<div role="alert">Network failed, try again</div>', 'grok')
        self.assertEqual(snap['quota'],'')
        self.assertTrue(snap['error'])
