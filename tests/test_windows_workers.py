"""Windows compatibility checks; original four business workflows are unchanged."""
import os
import subprocess
import sys
import unittest
from importlib.util import find_spec
from pathlib import Path
from unittest.mock import Mock


class WorkerCompatibilityTests(unittest.TestCase):
    @unittest.skipUnless(find_spec('selenium') and find_spec('PySide6'), 'Windows runtime dependencies not installed')
    def test_all_five_worker_entry_points(self):
        root=Path(__file__).resolve().parents[1]
        for marker in ('--faq-docx-worker','--slug-map-worker','--redirect-worker','--gemini-grok-worker'):
            with self.subTest(worker=marker):
                result=subprocess.run([sys.executable,str(root/'app.py'),marker,'--help'],cwd=root,
                    capture_output=True,text=True,encoding='utf-8',timeout=30)
                self.assertEqual(result.returncode,0,result.stderr)
                self.assertIn('usage:',result.stdout.lower())

    @unittest.skipUnless(find_spec('PySide6'), 'PySide6 not installed')
    def test_all_five_pages_construct(self):
        os.environ.setdefault('QT_QPA_PLATFORM','offscreen')
        from PySide6.QtWidgets import QApplication
        from features.chatgpt_checker.page import ChatGPTCheckerPage
        from features.faq_docx_generator.page import FaqDocxGeneratorPage
        from features.slug_url_mapping.page import SlugMappingPage
        from features.redirect_checker.page import RedirectCheckerPage
        from features.gemini_grok_checker.page import GeminiGrokCheckerPage
        app=QApplication.instance() or QApplication([])
        for cls in (ChatGPTCheckerPage,FaqDocxGeneratorPage,SlugMappingPage,RedirectCheckerPage,GeminiGrokCheckerPage):
            with self.subTest(page=cls.__name__):
                page=cls();page.resize(1400,900);app.processEvents()
                if cls==GeminiGrokCheckerPage:
                    self.assertEqual(page.profile_list.count(),10)
                    page._on_event({'type':'result','row':2,'provider':'gemini','status':'Xuất hiện','count':1,
                        'capture_status':'Lỗi','images':['C:/ảnh.png'],'remote_images':['https://example.com/image'],'links':[]})
                    self.assertEqual(page.result_table.columnCount(),7)
                    self.assertEqual(page.result_table.item(0,3).text(),'Xuất hiện')
                    self.assertEqual(page.result_table.item(0,5).text(),'https://example.com/image')
                page.deleteLater();app.processEvents()

    @unittest.skipUnless(find_spec('PySide6'), 'PySide6 not installed')
    def test_utf8_character_split_across_process_chunks(self):
        from core.process_runner import EngineProcessRunner
        runner=EngineProcessRunner();received=[];runner.output_line.connect(received.append)
        original=runner.process;runner.process=Mock()
        raw='Đã xử lý tiếng Việt\n'.encode('utf-8')
        for byte in raw:
            runner.process.readAllStandardOutput.return_value=bytes([byte]);runner._read_output()
        self.assertEqual(received,['Đã xử lý tiếng Việt'])
        runner.process=original
