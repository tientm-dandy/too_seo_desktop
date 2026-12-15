import contextlib
from functools import partial
import os
from pathlib import Path
from types import SimpleNamespace
import tempfile
import unittest
from unittest.mock import Mock, patch
from features.gemini_checker import source_links as links
from features.chatgpt_checker.source_links import collect_source_url_candidates
from features.gemini_grok_checker import engine as gg


class SourceTests(unittest.TestCase):
    def extract(self, html, domains=()):
        driver = Mock()
        driver.execute_script.return_value = {'html': html, 'htmlChars': len(html)}
        with patch.object(links, 'collect_source_url_candidates', partial(collect_source_url_candidates, sleep=lambda _: None)):
            return links.extract_links(driver, 'Prompt', domains)[0]

    def test_hidden_json_and_escaped_urls(self):
        html = r'<script>{"url":"https:\/\/mbbank.com.vn\/news?id=7\u0026utm_source=g"}</script>'
        self.assertEqual(self.extract(html, ['mbbank.com.vn']), ['https://mbbank.com.vn/news?id=7'])

    def test_exact_domain_subdomain_and_lookalike(self):
        html = 'https://mbbank.com.vn/a https://news.mbbank.com.vn/b https://mbbank.com.vn.evil.com/c https://notmbbank.com.vn/d'
        self.assertEqual(self.extract(html, ['https://www.mbbank.com.vn/']),
                         ['https://mbbank.com.vn/a', 'https://news.mbbank.com.vn/b'])

    def test_redirect_prefers_destination_and_keeps_content_query(self):
        html = 'https://www.google.com/url?q=https%3A%2F%2Fexample.com%2Fa%3Fid%3D2%26utm_source%3Dg'
        self.assertEqual(self.extract(html), ['https://example.com/a?id=2'])

    def test_tracking_duplicates_removed(self):
        html = 'https://example.com/a?id=7&utm_source=g#x https://example.com/a?id=7&fbclid=y'
        self.assertEqual(self.extract(html), ['https://example.com/a?id=7'])

    def test_empty_domains_external_only(self):
        html = 'https://gemini.google.com/app/a https://accounts.google.com/login https://example.com/a https://other.com/b'
        self.assertEqual(self.extract(html), ['https://example.com/a', 'https://other.com/b'])

    def test_more_than_eighty_urls(self):
        self.assertEqual(len(self.extract(' '.join(f'https://example.com/{i}' for i in range(100)))), 100)

    def test_failed_dom_reports_unverified(self):
        driver = Mock()
        driver.execute_script.side_effect = RuntimeError('closed')
        with patch.object(links, 'collect_source_url_candidates', partial(collect_source_url_candidates, sleep=lambda _: None)):
            found, note = links.extract_links(driver)
        self.assertEqual(found, [])
        self.assertIn('Cần xác minh', note)

    def test_finish_evidence_routes_only_gemini_to_new_collector(self):
        for provider in ['gemini', 'perplexity']:
            with self.subTest(provider=provider), \
                 patch.object(links, 'extract_links', return_value=(['https://example.com/new'], 'new')) as new, \
                 patch.object(gg, 'citations', return_value=(['https://example.com/old'], 'old')) as old, \
                 patch.object(gg, 'stop_requested', return_value=True):
                job = SimpleNamespace(provider=provider, prompt='P')
                result = gg.finish_evidence(object(), job, None, {}, Path('.'), '', None)
                self.assertEqual(new.call_count, int(provider == 'gemini'))
                self.assertEqual(old.call_count, int(provider != 'gemini'))
                self.assertEqual(result['source_note'], 'new' if provider == 'gemini' else 'old')


class UiTests(unittest.TestCase):
    def test_gemini_domains_passed_and_per_ui_unchanged(self):
        os.environ['QT_QPA_PLATFORM'] = 'offscreen'
        from PySide6.QtWidgets import QApplication
        from features.gemini_grok_checker.page import GeminiGrokCheckerPage
        application = QApplication.instance() or QApplication([])
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as temp, \
             patch.object(GeminiGrokCheckerPage, '_restore'):
            page = GeminiGrokCheckerPage(provider='gemini')
            source = Path(temp) / 'input.xlsx'
            source.touch()
            page.input_picker.setText(str(source))
            page.output_picker.setText(temp)
            page.profile_picker.setText(temp)
            page.keyword_list_editor.set_values(['brand'])
            page.website_list_editor.set_values(['example.com', 'other.com'])
            with patch.object(page, '_selected', return_value=[1]), patch.object(page, '_save'), patch.object(page, '_launch') as launch:
                page._start()
                args = launch.call_args.args[0]
                domains = [args[i+1] for i, value in enumerate(args) if value == '--reference-domain-value']
                self.assertEqual(domains, ['example.com', 'other.com'])
            page._set_busy(True)
            self.assertFalse(page.website_list_editor.isEnabled())
            per = GeminiGrokCheckerPage(provider='perplexity')
            self.assertIsNone(per.website_list_editor)
            page.close(); per.close()


if __name__ == '__main__':
    unittest.main()
