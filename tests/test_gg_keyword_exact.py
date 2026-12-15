"""Regression: exact case, Unicode whole-token matching, DOM/Python parity.

The Node fixture executes the genuine HIGHLIGHT_JS against a lightweight fake
DOM. It does NOT claim live Gemini/Grok integration on Chrome/Windows.
"""
import json
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

from features.gemini_grok_checker.dom_scripts import HIGHLIGHT_JS
from features.gemini_grok_checker.engine import keyword_matches, keyword_occurrences, normalize_keyword_values


FIXTURES = [
    dict(name='bank names and case-sensitive words',
         children=['MB mb Mb Techcombank combank MBBank MB123 xMB MB_ MB-Bank (MB), MB.'],
         keywords=['MB', 'mb', 'Mb', 'Bank'],
         expected={'MB': 4, 'mb': 1, 'Mb': 1, 'Bank': 1}),
    dict(name='Vietnamese accents, no substring inside words',
         children=['thẻ THẺ Thẻ thẻđỏ mãthẻ (thẻ), THE', '̉', '.'],
         keywords=['thẻ', 'THẺ', 'Thẻ'],
         expected={'thẻ': 2, 'THẺ': 2, 'Thẻ': 1}),
    dict(name='phrases across inline HTML elements',
         children=['MB ', {'child': 'Bank'}, ' Mb ', {'child': 'Bank'}, ' mb ', {'child': 'Bank'}],
         keywords=['MB Bank', 'Mb Bank', 'mb Bank'],
         expected={'MB Bank': 1, 'Mb Bank': 1, 'mb Bank': 1}),
    dict(name='strict Unicode token boundary',
         children=['ngân hàng ngân_hàng ngân_hàngsố _ngân ngân 123ngân ngân1'],
         keywords=['ngân'], expected={'ngân': 2}),
    dict(name='MB never matches Techcombank or combank',
         children=['Techcombank - combank mb mB Mbbank.'],
         keywords=['MB'], expected={'MB': 0}),
    dict(name='NFC and NFD equivalent, case preserved',
         children=['thẻ thẻ THẺ Thẻ'], keywords=['thẻ','THẺ'],
         expected={'thẻ': 2, 'THẺ': 1}),
]


class ExactKeywordTests(unittest.TestCase):
    def test_matching_count_case_and_word_boundaries(self):
        for record in FIXTURES:
            text = ''.join(i if isinstance(i, str) else i['child'] for i in record['children'])
            with self.subTest(record['name']):
                for keyword, expected in record['expected'].items():
                    self.assertEqual(keyword_occurrences(text, keyword), expected)
                total, matched = keyword_matches(text, tuple(record['keywords']))
                self.assertEqual(total, sum(record['expected'].values()))
                self.assertEqual(matched, [k for k in record['keywords'] if record['expected'][k]])

    def test_input_dedup_preserves_case_but_merges_unicode_equivalents(self):
        self.assertEqual(normalize_keyword_values(['MB','mb','Mb','MB','thẻ','thẻ','THẺ']),
                         ('MB','mb','Mb','thẻ','THẺ'))

    @unittest.skipUnless(shutil.which('node'), 'Node.js not available: browser-JS fixture skipped')
    def test_exact_highlighter_js_dom_ranges(self):
        root = Path(__file__).parent
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'highlight.js'
            source.write_text(HIGHLIGHT_JS, encoding='utf-8')
            cases = Path(directory) / 'cases.json'
            cases.write_text(json.dumps(FIXTURES, ensure_ascii=False), encoding='utf-8')
            run = subprocess.run([shutil.which('node'), str(root/'gg_keyword_dom_node.cjs'),
                                  str(source), str(cases)],
                                 capture_output=True, text=True, timeout=20)
            self.assertEqual(run.returncode, 0, run.stdout + '\n' + run.stderr)
            for item in json.loads(run.stdout):
                self.assertTrue(item['ok'], item)


if __name__ == '__main__':
    unittest.main()
