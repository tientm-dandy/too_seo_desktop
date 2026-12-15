"""Offline tests for DOC/DOCX -> PDF planning and Word COM lifecycle.

Runs on Linux without Office by replacing the COM boundary with fakes.
"""
import contextlib
from io import StringIO
import os
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from features.doc_pdf_converter import engine


class FakeDocument:
    def __init__(self, name, *, fail=False, on_export=None):
        self.name = name
        self.fail = fail
        self.on_export = on_export
        self.closed = False
        self.close_called = []

    def ExportAsFixedFormat(self, **kwargs):
        target = Path(kwargs['OutputFileName'])
        assert kwargs['ExportFormat'] == 17
        assert kwargs['OpenAfterExport'] is False
        target.write_bytes(b'%PDF-1.4\n%Mock exported PDF\n')
        if self.on_export:
            self.on_export()
        if self.fail:
            raise RuntimeError('synthetic ExportAsFixedFormat failure')

    def Close(self, **kwargs):
        assert kwargs['SaveChanges'] is False
        self.closed = True
        self.close_called.append(kwargs)


class FakeWord:
    def __init__(self, fail_names=(), on_export=None):
        self.Visible = None
        self.DisplayAlerts = None
        self.AutomationSecurity = None
        self.closed = False
        self.documents = []
        self.fail_names = set(fail_names)
        self.on_export = on_export
        self.Documents = SimpleNamespace(Open=self.open)

    def open(self, **kwargs):
        assert kwargs['ReadOnly'] is True
        assert kwargs['AddToRecentFiles'] is False
        assert kwargs['ConfirmConversions'] is False
        assert kwargs['UpdateLinks'] == 0
        path = Path(kwargs['FileName'])
        doc = FakeDocument(path.name, fail=path.name in self.fail_names, on_export=self.on_export)
        self.documents.append(doc)
        return doc

    def Quit(self):
        self.closed = True


class ConverterTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.source = self.root / 'word'
        self.dest = self.root / 'pdf'
        self.source.mkdir()
        self.events = []

    def tearDown(self):
        self.tmp.cleanup()

    def doc(self, filename, content=b'doc'):
        path = self.source / filename
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
        return path

    @contextlib.contextmanager
    def fake_com(self, word):
        calls = []
        pythoncom = SimpleNamespace(CoInitialize=lambda: calls.append('init'),
                                    CoUninitialize=lambda: calls.append('uninit'))
        win32 = SimpleNamespace(DispatchEx=lambda name: self._dispatch(name, word))
        with patch.object(engine, 'os', SimpleNamespace(name='nt', replace=os.replace)):
            with patch.dict('sys.modules', {
                'pythoncom': pythoncom, 'win32com': SimpleNamespace(client=win32),
                'win32com.client': win32,
            }):
                yield calls

    def _dispatch(self, name, word):
        self.assertEqual(name, 'Word.Application')
        return word

    def test_recursive_discovery_skips_word_lock_and_other_types(self):
        self.doc('a.doc')
        self.doc('sub/b.docx')
        self.doc('~$c.docx')
        self.doc('c.pdf')
        self.assertEqual([p.name for p in engine.find_documents(self.source, False)], ['a.doc'])
        self.assertEqual([p.name for p in engine.find_documents(self.source, True)], ['a.doc', 'b.docx'])

    def test_relative_folders_and_same_stem_never_overwrite(self):
        self.doc('a.doc')
        self.doc('a.docx')
        self.doc('sub/a.docx')
        pairs = engine.make_plan(self.source, self.dest, True)
        mapped = {p.source.relative_to(self.source).as_posix(): p.destination.relative_to(self.dest).as_posix() for p in pairs}
        self.assertEqual(mapped, {'a.doc': 'a_doc.pdf', 'a.docx': 'a_docx.pdf', 'sub/a.docx': 'sub/a.pdf'})

    def test_skip_existing_without_com(self):
        self.doc('a.docx')
        self.dest.mkdir()
        (self.dest/'a.pdf').write_bytes(b'existing')
        with contextlib.redirect_stdout(StringIO()):
            result = engine.convert_directory(self.source, self.dest, on_event=self.event)
        self.assertEqual((result.skipped, result.converted, result.failed), (1, 0, 0))
        self.assertEqual((self.dest/'a.pdf').read_bytes(), b'existing')

    def event(self, event, **data):
        self.events.append((event, data))

    def test_converts_and_continues_after_export_failure(self):
        a = self.doc('a.doc', b'A original')
        b = self.doc('b.docx')
        self.doc('sub/c.docx')
        word = FakeWord(fail_names=('b.docx',))
        with self.fake_com(word) as calls, contextlib.redirect_stdout(StringIO()):
            result = engine.convert_directory(self.source, self.dest, on_event=self.event)
        self.assertEqual((result.converted, result.failed, result.skipped), (2, 1, 0))
        self.assertTrue((self.dest/'a.pdf').exists())
        self.assertFalse((self.dest/'b.pdf').exists())
        self.assertTrue((self.dest/'sub/c.pdf').exists())
        self.assertEqual(a.read_bytes(), b'A original')
        self.assertEqual(b.read_bytes(), b'doc')
        self.assertEqual(list(self.dest.rglob('*.tmp.pdf')), [])
        self.assertTrue(word.closed)
        self.assertTrue(all(d.closed for d in word.documents))
        self.assertEqual(word.AutomationSecurity, 3)
        self.assertEqual(calls, ['init', 'uninit'])
        self.assertEqual(len([name for name, _ in self.events if name=='progress']), 3)

    def test_overwrite_existing_pdf(self):
        self.doc('a.docx')
        self.dest.mkdir()
        (self.dest/'a.pdf').write_bytes(b'old')
        word = FakeWord()
        with self.fake_com(word), contextlib.redirect_stdout(StringIO()):
            result = engine.convert_directory(self.source, self.dest, overwrite=True)
        self.assertEqual(result.converted, 1)
        self.assertTrue((self.dest/'a.pdf').read_bytes().startswith(b'%PDF-'))

    def test_stop_after_current_document(self):
        self.doc('1.docx')
        self.doc('2.docx')
        marker = self.root/'stop.flag'
        word = FakeWord(on_export=lambda: marker.write_text('stop'))
        with self.fake_com(word), contextlib.redirect_stdout(StringIO()):
            result = engine.convert_directory(self.source, self.dest, stop_marker=marker)
        self.assertTrue(result.stopped)
        self.assertEqual(result.converted, 1)
        self.assertTrue((self.dest/'1.pdf').is_file())
        self.assertFalse((self.dest/'2.pdf').exists())
        self.assertTrue(word.closed)

    def test_invalid_source_reports_error(self):
        with self.assertRaises(ValueError):
            engine.convert_directory(self.source/'nonexistent', self.dest)

    def test_empty_folders_do_not_start_word(self):
        with contextlib.redirect_stdout(StringIO()):
            result = engine.convert_directory(self.source, self.dest)
        self.assertEqual(result.total, 0)
        self.assertTrue(self.dest.is_dir())

    def test_cli_returns_nonzero_for_missing_input(self):
        with contextlib.redirect_stdout(StringIO()), contextlib.redirect_stderr(StringIO()):
            status = engine.main(['--input', str(self.source/'missing'), '--output', str(self.dest)])
        self.assertEqual(status, 2)


if __name__ == '__main__':
    unittest.main()
