"""Regression tests for the Keyword Checker source-link fix (v18.4)."""
import ast
import unittest
from pathlib import Path
from urllib.parse import parse_qs, parse_qsl, unquote, urlencode, urlparse

from engine.source_links import collect_source_url_candidates, SOURCE_DOM_SCRIPT


class MockDriver:
    def __init__(self, initial_urls=(), popup_urls=(), *, buttons=0, prompt_found=True):
        self.initial_urls = list(initial_urls)
        self.popup_urls = list(popup_urls)
        self.buttons = buttons
        self.prompt_found = prompt_found
        self.actions = []

    def execute_script(self, script, action, prompt, index):
        self.actions.append((action, index))
        if action == 'collect':
            return dict(urls=self.initial_urls, answerFound=True,
                        promptFound=self.prompt_found, buttons=self.buttons, payloads=1)
        if action == 'click':
            return index < self.buttons
        if action == 'overlay':
            return dict(urls=self.popup_urls, answerFound=True,
                        promptFound=self.prompt_found, buttons=self.buttons, payloads=1)
        raise ValueError(action)

    def find_element(self, by, value):
        return self

    def send_keys(self, keys):
        return None


def load_wrapper():
    src = Path(__file__).resolve().parents[1] / 'engine' / 'gpt_checker_v33.py'
    tree = ast.parse(src.read_text(encoding='utf-8'))
    needed = {'extract_reference_links_for_domains','normalize_reference_domain',
              '_unwrap_reference_candidate','_canonicalize_reference_url',
              '_reference_url_matches_domain'}
    funcs = [node for node in tree.body if isinstance(node, ast.FunctionDef)
             and node.name in needed]
    assert {f.name for f in funcs} == needed
    module = ast.Module(body=funcs, type_ignores=[])
    # Strip annotations to avoid Selenium/browser imports in the unit test.
    for f in funcs:
        f.returns = None
        for a in f.args.args:
            a.annotation = None
    ns = {'__name__':'engine.gpt_checker_v33', 'urlparse':urlparse, 'unquote':unquote,
          'parse_qs':parse_qs, 'parse_qsl':parse_qsl, 'urlencode':urlencode,
          '_REFERENCE_TRACKING_QUERY_KEYS': {
             'gclid','dclid','fbclid','msclkid','mc_cid','mc_eid','igshid','yclid',
             'gbraid','wbraid','srsltid'
          }, 'webdriver':None, 'Path':Path}
    exec(compile(module, str(src), 'exec'), ns)
    return ns['extract_reference_links_for_domains']


class KeywordLinkTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.extract = staticmethod(load_wrapper())

    def test_blank_website_input_collects_all_external_sources(self):
        d = MockDriver(['https://fpt.ai/a?utm_source=c&id=8',
                        'https://mbbank.com.vn/b',
                        'https://chatgpt.com/c/abc'])
        result = self.extract(d, 'prompt', [])
        self.assertEqual(result, ['https://fpt.ai/a?id=8', 'https://mbbank.com.vn/b'])

    def test_domain_matching_exact_or_subdomain_not_lookalike(self):
        d = MockDriver(['https://blog.fpt.ai/ok', 'https://notfpt.ai/wrong',
                        'https://fpt.ai.evil.com/wrong2', 'https://fpt.ai/second'])
        self.assertEqual(self.extract(d, 'prompt', ['fpt.ai']),
                         ['https://blog.fpt.ai/ok', 'https://fpt.ai/second'])

    def test_url_redirect_wrapped_and_tracking(self):
        d = MockDriver(['https://chatgpt.com/redirect?url=https%3A%2F%2Fmbbank.com.vn%2Fpage%3Fid%3D19%26utm_campaign%3Dtest'])
        self.assertEqual(self.extract(d, 'prompt', ['mbbank.com.vn']),
                         ['https://mbbank.com.vn/page?id=19'])

    def test_click_citation_sources_if_inline_links_absent(self):
        d = MockDriver([], ['https://fpt.ai/citation'], buttons=1)
        self.assertEqual(self.extract(d, 'prompt', ['fpt.ai']), ['https://fpt.ai/citation'])
        self.assertIn(('click', 0), d.actions)
        self.assertIn(('overlay', 0), d.actions)

    def test_not_match_unrelated_domain(self):
        d = MockDriver(['https://other.org/article'])
        self.assertEqual(self.extract(d, 'prompt', ['fpt.ai']), [])

    def test_duplicate_urls_are_canonicalized(self):
        d = MockDriver(['https://fpt.ai/a?utm_source=x', 'https://fpt.ai/a?utm_source=y'])
        self.assertEqual(self.extract(d, 'prompt', []), ['https://fpt.ai/a'])

    def test_correct_reply_scoping_in_browser_script(self):
        self.assertIn("const payloadNodes = answer ? answer.querySelectorAll", SOURCE_DOM_SCRIPT)
        self.assertIn("if (answer) scan(answer, true)", SOURCE_DOM_SCRIPT)
        self.assertNotIn("document.querySelectorAll('[data-assistant-sources-payload]')", SOURCE_DOM_SCRIPT)

    def test_process_job_captures_even_without_selected_domain(self):
        txt = (Path(__file__).resolve().parents[1] / 'engine/gpt_checker_v33.py').read_text(encoding='utf8')
        self.assertIn('reference_links = extract_reference_links_for_domains(\n            driver, job.prompt, REFERENCE_LINK_DOMAINS', txt)
        self.assertIn('"Link nguồn (tất cả website)"', txt)


if __name__ == '__main__': unittest.main()
