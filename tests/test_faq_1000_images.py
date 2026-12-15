"""Kiểm thử chịu tải offline (không truy cập dịch vụ ảnh thật)."""
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import requests
from PIL import Image
from openpyxl import Workbook, load_workbook

from features.faq_docx_generator import engine
from features.faq_docx_generator.download_control import ImageDiskCache


class TestFAQBatch1000(unittest.TestCase):
    @staticmethod
    def png_bytes():
        buf = io.BytesIO()
        Image.new("RGB", (14, 8), "white").save(buf, format="PNG")
        return buf.getvalue()

    def make_response(self, content, mime):
        result = requests.Response()
        result.status_code = 200
        result.url = "https://ibb.co/sample"
        result._content = content
        result._content_consumed = True
        result.headers["Content-Type"] = mime
        return result

    def prepare(self, root: Path, count=100):
        template = Path(__file__).resolve().parents[1] / "samples/faq_docx_generator/Mau_Template_FAQ.docx"
        slots = engine.get_template_image_slots(str(template))
        self.assertEqual(len(slots), 10, "Mẫu stress test mặc định 10 ảnh/DOCX")
        excel = root / "input.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append(["Title", "Links"])
        for idx in range(count):
            sheet.append([f"Document {idx+1:03d}", "\n".join(f"https://ibb.co/a{idx:03d}{j:02d}" for j in range(10))])
        book.save(excel)
        return excel, template, root / "output"

    def test_100_docs_1000_images_temporary_cache_then_cleanup(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            excel, template, output = self.prepare(root)
            counters = {"http":0, "html":0, "image":0, "sessions":0}
            png = self.png_bytes()
            original_create = engine.create_session

            def count_session():
                counters["sessions"] += 1
                return original_create()

            def mock_request(session, method, url, **kwargs):
                counters["http"] += 1
                if "i.ibb.co" in url:
                    counters["image"] += 1
                    return self.make_response(png, "image/png")
                counters["html"] += 1
                slug = url.rsplit("/", 1)[-1]
                return self.make_response(
                    f'<meta property="og:image" content="https://i.ibb.co/{slug}.png">'.encode(),
                    "text/html",
                )

            args = [str(excel), str(template), str(output),
                    "--max-workers", "2", "--request-interval", "0", "--retry-delay", "0"]
            with patch.object(requests.Session, "request", new=mock_request), patch.object(engine, "create_session", side_effect=count_session):
                code = engine.main(args)
            self.assertEqual(code, 0)
            self.assertEqual(counters["http"], 2000)
            self.assertEqual(counters["html"], 1000)
            self.assertEqual(counters["image"], 1000)
            self.assertLessEqual(counters["sessions"], 2, "Session phải được dùng lại giữa DOCX")
            self.assertEqual(len(list(output.glob("FAQ ChatGPT - *.docx"))), 100)
            self.assertFalse((output / ".faq_image_cache").exists(), "Cache phải biến mất khi hoàn tất")
            wb = load_workbook(root / "input_doc_result.xlsx", read_only=True, data_only=True)
            self.assertEqual([wb.active.cell(i, 5).value for i in range(2, 102)], ["OK"] * 100)
            wb.close()
            # Chạy lại dựa vào Resume: không tải lại bất kỳ ảnh nào.
            before = counters["http"]
            with patch.object(requests.Session, "request", new=mock_request):
                self.assertEqual(engine.main(args), 0)
            self.assertEqual(counters["http"], before)

    def test_cache_keep_opt_out_and_clear_only_own_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            cache = ImageDiskCache(Path(tmp) / "images", max_cache_mb=64)
            cache.put("https://ibb.co/x", self.png_bytes())
            (cache.folder / "notes.txt").write_text("dont delete")
            files, amount = cache.clear()
            self.assertEqual(files, 1)
            self.assertGreater(amount, 0)
            self.assertFalse(cache.path_for("https://ibb.co/x").exists())
            self.assertTrue((cache.folder / "notes.txt").exists())


if __name__ == "__main__":
    unittest.main()
