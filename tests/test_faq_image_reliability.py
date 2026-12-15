"""Kiểm thử không gọi mạng thật cho tải ảnh/cache/resume/429."""
import io
import os
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import requests
from PIL import Image
from openpyxl import Workbook, load_workbook

from features.faq_docx_generator import engine
from features.faq_docx_generator.download_control import (
    ImageDiskCache, RequestGovernor, RateLimitPaused, parse_retry_after,
)


def mock_png():
    buffer = io.BytesIO()
    Image.new("RGB", (18, 12), "white").save(buffer, format="PNG")
    return buffer.getvalue()


def response(content, status=200, mime="image/png", retry_after=None):
    res = requests.Response()
    res.status_code = status
    res.url = "https://ibb.co/example"
    res._content = content
    res._content_consumed = True
    res.headers["Content-Type"] = mime
    if retry_after is not None:
        res.headers["Retry-After"] = str(retry_after)
    return res


class TestFAQImageReliability(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.png = mock_png()
        self.old = {name: getattr(engine, name) for name in (
            "GOVERNOR", "IMAGE_CACHE", "STOP_FILE", "USE_IMAGE_CACHE",
            "MAX_WORKERS", "PER_IMAGE_RETRY", "FAILED_ROUND_RETRY",
            "RETRY_DELAY", "MAX_RATE_LIMIT_WAIT", "REQUEST_INTERVAL",
            "RESUME_COMPLETED",
        )}
        self.addCleanup(lambda: [setattr(engine, key, value) for key, value in self.old.items()])
        engine.GOVERNOR = RequestGovernor(0)
        engine.IMAGE_CACHE = ImageDiskCache(self.root / "cache")
        engine.STOP_FILE = str(self.root / "stop")
        engine.USE_IMAGE_CACHE = True
        engine.MAX_WORKERS = 2
        engine.PER_IMAGE_RETRY = 2
        engine.FAILED_ROUND_RETRY = 1
        engine.RETRY_DELAY = 0
        engine.MAX_RATE_LIMIT_WAIT = 90
        engine.REQUEST_INTERVAL = 0
        engine.RESUME_COMPLETED = True

    def fake_backend(self, fail_slug=None):
        calls = []
        def req(session, method, url, **kwargs):
            calls.append(url)
            slug = url.rstrip("/").split("/")[-1].split(".")[0]
            if fail_slug == slug:
                return response(b"", 429, "text/html", retry_after=120)
            if "i.ibb.co" in url:
                return response(self.png)
            return response(
                f'<meta property="og:image" content="https://i.ibb.co/{slug}.png">'.encode(),
                mime="text/html",
            )
        return calls, req

    def test_cache_avoids_repeat_downloads(self):
        calls, fake = self.fake_backend()
        with patch.object(requests.Session, "request", new=fake):
            result = engine.download_all_images(["https://ibb.co/a", "https://ibb.co/b"])
            self.assertEqual(len(result), 2)
            self.assertEqual(len(calls), 4)
            result_again = engine.download_all_images(["https://ibb.co/a", "https://ibb.co/b"])
            self.assertEqual(result, result_again)
            self.assertEqual(len(calls), 4)

    def test_rate_limit_stops_without_extra_retries(self):
        calls, fake = self.fake_backend(fail_slug="limit")
        with patch.object(requests.Session, "request", new=fake):
            with self.assertRaises(RateLimitPaused):
                engine.download_all_images(["https://ibb.co/limit"])
        self.assertEqual(len(calls), 1)

    def test_stop_marker(self):
        Path(engine.STOP_FILE).write_text("stop")
        self.assertTrue(engine.stop_requested())
        calls, fake = self.fake_backend()
        with patch.object(requests.Session, "request", new=fake):
            with self.assertRaises(engine.StopRequested):
                engine.download_all_images(["https://ibb.co/a"])
        self.assertEqual(calls, [])

    def test_retry_after_and_cache_corruption(self):
        self.assertEqual(parse_retry_after("120"), 120.0)
        self.assertIsNone(parse_retry_after("garbage"))
        cache = engine.IMAGE_CACHE
        cache.put("https://ibb.co/id", self.png)
        self.assertEqual(cache.get("https://ibb.co/id"), self.png)
        cache.path_for("https://ibb.co/id").write_bytes(b"not image")
        self.assertIsNone(cache.get("https://ibb.co/id"))

    def test_rate_limit_pauses_pending_jobs_then_resume(self):
        sample = Path(__file__).resolve().parents[1] / "samples/faq_docx_generator/Mau_Template_FAQ.docx"
        count = len(engine.get_template_image_slots(str(sample)))
        excel = self.root / "batch.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["Title", "Links"])
        ws.append(["Doc1", "\n".join(f"https://ibb.co/x{i}" for i in range(count))])
        ws.append(["Doc2", "\n".join(f"https://ibb.co/y{i}" for i in range(count))])
        ws.append(["Doc3", "\n".join(f"https://ibb.co/z{i}" for i in range(count))])
        wb.save(excel)
        args = [str(excel), str(sample), str(self.root / "out"),
                "--request-interval", "0", "--retry-delay", "0"]
        calls, fake = self.fake_backend(fail_slug="y0")
        with patch.object(requests.Session, "request", new=fake):
            self.assertEqual(engine.main(args), 3)
        result = self.root / "batch_doc_result.xlsx"
        wb1 = load_workbook(result)
        self.assertEqual(wb1.active["E2"].value, "OK")
        self.assertTrue(wb1.active["E3"].value.startswith("TẠM DỪNG:"))
        self.assertIsNone(wb1.active["E4"].value)
        wb1.close()
        calls2, fake2 = self.fake_backend()
        with patch.object(requests.Session, "request", new=fake2):
            self.assertEqual(engine.main(args), 0)
        # Job1 không gửi lại ảnh, Job2/3 tiếp tục dựa trên cache nếu có.
        self.assertFalse(any("ibb.co/x" in url for url in calls2))
        self.assertEqual(len(list((self.root / "out").glob("FAQ ChatGPT - *.docx"))), 3)

    def test_consecutive_network_timeouts_pause_batch(self):
        engine.MAX_WORKERS = 1
        calls = []
        def timeout(session, method, url, **kwargs):
            calls.append(url)
            raise requests.ReadTimeout("simulated timeout")
        with patch.object(requests.Session, "request", new=timeout):
            with self.assertRaises(RateLimitPaused):
                engine.download_all_images([f"https://ibb.co/f{i}" for i in range(10)])
        self.assertLessEqual(len(calls), 8, "Chỉ tối đa 4 ảnh lỗi, mỗi ảnh 2 lượt")

    def test_access_denied_immediate_pause(self):
        engine.MAX_WORKERS = 1
        calls = []
        def forbidden(session, method, url, **kwargs):
            calls.append(url)
            return response(b"denied", 403, "text/html")
        with patch.object(requests.Session, "request", new=forbidden):
            with self.assertRaises(RateLimitPaused):
                engine.download_all_images(["https://ibb.co/blocked"])
        self.assertEqual(len(calls), 1)

    def test_provider_request_pacing(self):
        import time
        gov = RequestGovernor(min_interval=0.02)
        start = time.monotonic()
        gov.before_request("https://ibb.co/abc")
        gov.before_request("https://i.ibb.co/abc.png")
        self.assertGreaterEqual(time.monotonic() - start, 0.018)

    def test_resume_from_existing_result(self):
        result = self.root / "sample_doc_result.xlsx"
        source = self.root / "created.docx"
        with zipfile.ZipFile(source, "w") as zf:
            zf.writestr("[Content_Types].xml", "<Types/>")
        template = self.root / "template.docx"
        template.write_text("older")
        os.utime(template, (source.stat().st_mtime - 10, source.stat().st_mtime - 10))
        wb = Workbook()
        ws = wb.active
        ws.append(["Tiêu đề", "Ảnh", "Docx", "Số ảnh", "Trạng thái"])
        ws.append(["Foo", "https://ibb.co/a", str(source), 1, "OK"])
        wb.save(result)
        jobs = [{"row": 2, "title": "Foo", "links": ["https://ibb.co/a"]}]
        self.assertEqual(engine.load_previous_successes(str(result), jobs, str(template)), {2: str(source)})
        jobs[0]["links"] = ["https://ibb.co/b"]
        self.assertEqual(engine.load_previous_successes(str(result), jobs, str(template)), {})

    def test_end_to_end_build_and_resume_no_network_second_run(self):
        # Template thật được cung cấp sẵn trong source, giữ nguyên thiết kế.
        sample = Path(__file__).resolve().parents[1] / "samples/faq_docx_generator/Mau_Template_FAQ.docx"
        if not sample.exists():
            self.skipTest("Không có template mẫu")
        slots = engine.get_template_image_slots(str(sample))
        self.assertGreaterEqual(len(slots), 1)
        excel = self.root / "input.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.append(["Title", "Links"])
        links = "\n".join(f"https://ibb.co/x{i}" for i in range(len(slots)))
        ws.append(["Doc1", links])
        ws.append(["Doc2", links])
        wb.save(excel)
        args = [str(excel), str(sample), str(self.root / "out"), "--max-workers", "2", 
                "--request-interval", "0", "--retry-delay", "0"]
        calls, fake = self.fake_backend()
        with patch.object(requests.Session, "request", new=fake):
            self.assertEqual(engine.main(args), 0)
        self.assertEqual(len(calls), len(slots) * 2)
        files = list((self.root / "out").glob("FAQ ChatGPT - *.docx"))
        self.assertEqual(len(files), 2)
        self.assertTrue(all(zipfile.is_zipfile(p) for p in files))
        # Chạy lại: cả hai kết quả được resume, không gửi request mới.
        calls2, fake2 = self.fake_backend()
        with patch.object(requests.Session, "request", new=fake2):
            self.assertEqual(engine.main(args), 0)
        self.assertEqual(calls2, [])
        self.assertEqual(len(list((self.root / "out").glob("FAQ ChatGPT - *.docx"))), 2)
        output_wb = load_workbook(self.root / "input_doc_result.xlsx")
        self.assertEqual(output_wb.active["E2"].value, "OK")
        self.assertEqual(output_wb.active["E3"].value, "OK")
        output_wb.close()


if __name__ == "__main__":
    unittest.main()
