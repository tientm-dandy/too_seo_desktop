"""Offline tests for GPT keyword export, with no Chrome/Selenium dependency.

The two Excel writer functions are loaded directly from the actual engine AST so
no Selenium driver or Windows COM is required to test workbook output.
"""
from __future__ import annotations

import ast
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ENGINE = Path(__file__).resolve().parents[1] / 'engine' / 'gpt_checker_v33.py'


def load_excel_writers():
    source = ast.parse(ENGINE.read_text(encoding='utf-8'), filename=str(ENGINE))
    names = {'create_excel_workbook', 'update_prompt_result_in_excel'}
    functions = [n for n in source.body if isinstance(n, ast.FunctionDef) and n.name in names]
    assert len(functions) == 2, 'Cannot find GPT Excel functions in engine'
    code = compile(ast.fix_missing_locations(ast.Module(body=functions, type_ignores=[])), str(ENGINE), 'exec')
    namespace = dict(
        Workbook=Workbook, Path=Path, REFERENCE_LINK_DOMAINS=[], PatternFill=PatternFill,
        Font=Font, Alignment=Alignment, get_column_letter=get_column_letter,
        SearchResult=SimpleNamespace,
    )
    exec(code, namespace)
    return namespace['create_excel_workbook'], namespace['update_prompt_result_in_excel']


def sample(check_index, status, matched=None, counts=None, error=''):
    return SimpleNamespace(
        check_index=check_index, matched_keywords=matched or [], keyword_counts=counts or {},
        status=status, image_url='https://example.com/image.png', reference_links=[], error=error,
    )


class GptKeywordExcelTests(unittest.TestCase):
    def setUp(self):
        self.create, self.update = load_excel_writers()
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.file = Path(self.dir.name) / 'gpt.xlsx'

    def test_headers_and_two_checks_one_prompt(self):
        wb, sheet = self.create(self.file, ['So sánh thẻ ngân hàng', 'Prompt khác'])
        self.update(wb, sheet, self.file, 1, [
            sample(1, 'Xuất hiện', ['BIDV', 'MB'], {'BIDV': 2, 'MB': 1}),
            sample(2, 'Không xuất hiện'),
        ])
        wb2 = load_workbook(self.file)
        try:
            s = wb2.active
            self.assertEqual(s.max_column, 6)
            self.assertEqual(s['E1'].value, 'GPT - Từ khóa bắt được')
            self.assertEqual(s['F1'].value, 'GPT - Số lần từng keyword')
            self.assertEqual(s.auto_filter.ref, 'A1:F3')
            self.assertEqual(s['E2'].value, '1. BIDV, MB\n\n2. Không có')
            self.assertEqual(s['F2'].value, '1. BIDV: 2; MB: 1\n\n2. Không có')
            self.assertIsNone(s['E3'].value)
            self.assertIsNone(s['F3'].value)
        finally:
            wb2.close()

    def test_error_not_reported_absent_and_keeps_unicode(self):
        wb, sheet = self.create(self.file, ['Tài khoản'])
        self.update(wb, sheet, self.file, 1, [
            sample(1, 'Lỗi'),
            sample(2, 'Xuất hiện', ['thẻ', 'MB Bank'], {'thẻ': 3, 'MB Bank': 1}, error='ImgBB timeout'),
        ])
        wb2 = load_workbook(self.file)
        try:
            self.assertEqual(wb2.active['E2'].value, '1. Chưa xác định\n\n2. thẻ, MB Bank')
            self.assertEqual(wb2.active['F2'].value, '1. Chưa xác định\n\n2. thẻ: 3; MB Bank: 1')
            self.assertIn('ImgBB timeout', wb2.active['C2'].value)
        finally:
            wb2.close()

    def test_partial_update_overwrites_same_prompt_only(self):
        wb, sheet = self.create(self.file, ['P1', 'P2'])
        self.update(wb, sheet, self.file, 1, [sample(1, 'Xuất hiện', ['MB'], {'MB': 1})])
        self.update(wb, sheet, self.file, 2, [sample(1, 'Không xuất hiện')])
        self.update(wb, sheet, self.file, 1, [sample(1, 'Xuất hiện', ['MB'], {'MB': 1}), sample(2, 'Xuất hiện', ['BIDV'], {'BIDV': 2})])
        wb2 = load_workbook(self.file)
        try:
            self.assertEqual(wb2.active['E2'].value, '1. MB\n\n2. BIDV')
            self.assertEqual(wb2.active['F2'].value, '1. MB: 1\n\n2. BIDV: 2')
            self.assertEqual(wb2.active['E3'].value, '1. Không có')
        finally:
            wb2.close()


if __name__ == '__main__':
    unittest.main()
