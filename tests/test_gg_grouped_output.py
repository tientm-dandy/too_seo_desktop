"""Requested Excel format: one prompt per row, three columns per AI provider."""
import tempfile
import unittest
from pathlib import Path
from openpyxl import load_workbook
from features.gemini_grok_checker.engine import ExcelCheckpoint, Job

class GroupedOutputTests(unittest.TestCase):
    def test_two_providers_three_columns_each(self):
        with tempfile.TemporaryDirectory() as temp:
            file = Path(temp) / 'gg.xlsx'
            jobs = [Job(2,'Ngân hàng cho vay online',('MB',),provider,index)
                    for index in range(1,5) for provider in ('gemini','grok')]
            output = ExcelCheckpoint(file,jobs)
            for job in jobs:
                output.update(job, profile='AI User 01', status='Xuất hiện',
                              remote_images=[f'https://ibb.co/{job.provider}{job.check_index}'],
                              links=[f'https://www.mbbank.com.vn/article/{job.check_index}'])
            book = load_workbook(file)
            ws = book['Tong_hop']
            self.assertEqual((ws.max_row,ws.max_column),(2,10))
            self.assertEqual(ws['B2'].value,'Ngân hàng cho vay online')
            self.assertEqual(ws['C2'].value.count('https://ibb.co/'),4)
            self.assertEqual(ws['F2'].value.count('https://ibb.co/'),4)
            self.assertIn('4. Xuất hiện',ws['D2'].value)
            self.assertIn('1. https://www.mbbank.com.vn/',ws['H2'].value)
            book.close()
            resumed = ExcelCheckpoint(file,jobs,resume=True)
            self.assertEqual(resumed.summary.max_row,2)
            self.assertEqual(resumed.summary['G2'].value.count('Xuất hiện'),4)
            resumed.book.close()
    def test_no_links_and_unfinished_check(self):
        with tempfile.TemporaryDirectory() as temp:
            file=Path(temp)/'gg.xlsx'
            jobs=[Job(2,'Prompt',('MB',),'gemini',i) for i in (1,2)]
            output=ExcelCheckpoint(file,jobs)
            output.update(jobs[0],profile='AI User 01',status='Không xuất hiện')
            self.assertEqual(output.summary['E2'].value,'1. Không có link')
            self.assertEqual(output.summary['D2'].value,'1. Không xuất hiện')
            self.assertEqual(output.summary['F2'].value,'1. Không có')
            output.book.close()
if __name__ == '__main__': unittest.main()
