# TEST REPORT — Tool SEO Windows v18.4 + Selenium Gemini/Grok (offline)

## Phạm vi đã kiểm thử

- Python test suite: **30 passed**, thêm **7 subtests passed** (`pytest -q tests`).
- Node JS regression `node tests/test_keyword_source_dom.js`: **PASS**.
- Syntax của 4 JavaScript blocks DOM: **PASS** với Node `new Function()`.
- Python source `compileall -q .`: **PASS**.
- Kiểm thử mock: tạo 10 tab (1 tab đầu + 9 tab bổ sung), gửi đủ 10 prompt trước, xử lý/chụp tuần tự.
- Kiểm thử mock: 5 job chia theo 3 profile, checkpoint Excel đúng thứ tự, resume không gửi lại kết quả đã xác minh.
- Kiểm thử fake login: khởi chạy Chrome **thường** với `--user-data-dir` riêng, không Incognito.
- Kiểm thử fallback ảnh viewport: gắn nhãn `VIEWPORT_ONLY`, tạo 2 ảnh khi keyword vắng mặt, khôi phục CSS zoom.
- Kiểm thử logic: keyword tiếng Việt NFC/NFD, error/timeout không suy thành `Không xuất hiện`, profile process lock.

## So sánh nguyên v18.4

- Đã đối chiếu **12** tệp quan trọng; **12** tệp có byte giống nhau.
- Trang Redirect UI đã có điều chỉnh riêng cho Windows từ bản chuyển đổi trước: ẩn chế độ chưa được hỗ trợ và đổi chữ "Mac" thành "MB"; engine Redirect giữ nguyên.

- `OK` `engine/gpt_checker_v33.py` (SHA256 862bf01b9706a0cb...)
- `OK` `engine/source_links.py` (SHA256 62155edbaea9b4d4...)
- `OK` `features/keyword_checker/page.py` (SHA256 1908a28741782fa2...)
- `OK` `features/faq_docx_generator/engine.py` (SHA256 602e7e0b0a9206e2...)
- `OK` `features/faq_docx_generator/page.py` (SHA256 705f346cdbb6c1e2...)
- `OK` `features/slug_url_mapping/engine.py` (SHA256 d85dd8d6b163814d...)
- `OK` `features/slug_url_mapping/page.py` (SHA256 e56e3488426e089c...)
- `OK` `features/redirect_checker/engine.py` (SHA256 642ecaffb7822f16...)
- `OK` `features/redirect_checker/mb_http_runner.py` (SHA256 1e2ca41c140635ed...)
- `OK` `chrome_mb_http_helper/manifest.json` (SHA256 3c4132e4a32ed82b...)
- `OK` `assets/cat_icon.ico` (SHA256 136d71b9dd2f49b8...)
- `OK` `assets/cat_icon.png` (SHA256 2e909221b7c705c2...)

## CHƯA được kiểm thử thực tế

- Không có Windows GUI để build / chạy PyInstaller EXE thực tế, test `QProcess` trong `.exe` và cài đặt qua installer.
- Không có tài khoản Chrome Gemini/Grok thật: chưa kiểm chứng login Google/Grok, DOM selectors, thao tác submit/stop thực tế, và trích dẫn nguồn từ popup `+N`.
- Chưa kiểm chứng 10 tab và 10 profile trên máy Windows x64 thật, tốc độ, RAM, hay trường hợp Chrome chặn automation.
- Chưa kiểm chứng `ImageGrab` full Chrome window và thanh địa chỉ ở các cấu hình DPI/monitor.
- Chưa kiểm chứng upload ImgBB thực tế.

## Kết luận

**Đây là mã nguồn Windows để build và thử nghiệm, KHÔNG phải bản ứng dụng đã nghiệm thu vận hành thực tế.** Chạy test 1–2 prompt, 1 user/1 tab trước. Khi có log thực tế có thể hiệu chỉnh selectors của Gemini/Grok nếu giao diện thay đổi.
