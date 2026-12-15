# Tool SEO Windows v18.4.2 — 5 module

Hỗ trợ Windows 10/11 x64. Bộ ZIP gồm mã nguồn, EXE dạng thư mục, icon mèo và nguyên bộ mẫu đầu vào.

## Chạy ngay

1. Giải nén toàn bộ ZIP vào một thư mục có quyền ghi.
2. Mở `dist/Tool SEO Win v1842 GPT UI GG/Tool SEO Win v1842 GPT UI GG.exe`. Giữ nguyên thư mục `_internal` bên cạnh EXE.
3. Hoặc chạy `INSTALL_WINDOWS_APP.bat` để chép vào LocalAppData và tạo shortcut Desktop.

## Chạy mã nguồn / build lại

Ưu tiên CPython 3.12 x64. `BUILD_WINDOWS_APP.bat` tự tìm Python 3.12, tạo `.venv_win`, cài `requirements_win.txt` và build bằng PyInstaller. Python 3.11/3.13 x64 vẫn được script chấp nhận; bản bàn giao được kiểm tra bằng 3.12.10.

- Chạy mã nguồn: `RUN_TOOL_SEO_WINDOWS.bat` sau khi đã tạo môi trường.
- Build không tương tác: đặt `TOOLSEO_NONINTERACTIVE=1` rồi chạy script build.
- Log build: `BUILD_WINDOWS_DIAGNOSTICS.log`, UTF-8.
- Các phiên bản thực tế dùng để build có trong `requirements_win.lock.txt`. Khi cần tái tạo đúng môi trường: cài file lock bằng pip trong môi trường Python 3.12 x64 mới.
- Cài Google Chrome; Selenium Manager chọn ChromeDriver tương thích. Lần đầu có thể cần Internet. Không cài thêm extension cho Gemini/Grok.

## Gemini & Grok

1. Chọn AI User, mở Chrome đăng nhập thủ công. Đóng tất cả cửa sổ Chrome của AI User đó rồi bấm “Đã đóng Chrome — Lưu phiên”.
2. Chọn Excel: mặc định cột A là prompt, B là keyword, bắt đầu dòng 2. Giữ nguyên mẫu có sẵn; có thể đổi sheet/cột/dòng trong UI.
3. Keyword phân cách bằng dấu phẩy, chấm phẩy hoặc xuống dòng. Không phân biệt hoa/thường, chuẩn hóa NFC/NFD. Có dấu và không dấu là các keyword riêng (không tự bỏ dấu).
4. Tick tối đa 10 AI User theo thứ tự muốn chạy và chọn 1–10 tab. Mỗi batch chỉ dùng một driver/profile. Gửi đủ prompt trong batch rồi mới thu thập kết quả.
5. Chạy toàn bộ Gemini, bao gồm lượt thử lại có giới hạn và ghi lỗi, rồi mới chuyển toàn bộ Grok. Excel vẫn giữ thứ tự dòng đầu vào và thứ tự nền tảng ban đầu.
6. Smart capture ưu tiên tỷ lệ hiện tại, giảm lần lượt về 100/90/80/75% nếu cần; không giảm dưới 75%. Đo DPI Windows riêng với browser zoom. Khi prompt và keyword không vừa, ưu tiên keyword.
7. Lỗi/timeout chưa xác minh hoàn tất không bao giờ thành “Không xuất hiện”. Lỗi ảnh không xóa kết quả keyword. Ảnh toàn Chrome ưu tiên; fallback có nhãn `VIEWPORT_ONLY`.

## Dừng, Resume và Excel

- Dừng bằng nút “Dừng an toàn”; worker kiểm tra cờ dừng và giải phóng driver trong `finally`. Các bước mạng đang chạy có timeout hữu hạn.
- Đóng Excel kết quả khi tool đang ghi. Nếu Excel khóa file, worker dừng và báo lỗi ghi checkpoint; không tiếp tục sang nền tảng sau khi checkpoint không lưu được.
- Resume kiểm tra input khớp: dòng gốc, prompt, keyword, nền tảng. Không đổi thứ tự lựa chọn nền tảng của checkpoint cũ.
- Dòng keyword đã xác minh và ảnh còn hợp lệ được bỏ qua. Ảnh mất/hỏng/lỗi: chỉ mở lại URL hội thoại trên AI User đã tạo hội thoại, không gửi lại prompt. Vì vậy Resume ảnh có thể dùng AI User gốc ngay cả khi thứ tự user hiện tại thay đổi.
- Checkpoint cũ không có URL và không có ảnh hợp lệ vẫn giữ kết quả keyword nhưng báo thiếu bằng chứng; không tự gửi lại để thay ảnh cũ.
- Giữ 17 cột cũ, thêm ba cột: **Trạng thái ảnh**, **Số lần từng keyword** (JSON), **URL hội thoại**. Cột “Trạng thái” là kết luận keyword; cần đọc kèm “Trạng thái ảnh”.
- ImgBB là tùy chọn. Upload lỗi vẫn giữ ảnh local và kết luận keyword.
- Khi nhà cung cấp thay đổi DOM, xem `ANSWER_TIMEOUT`, `ANSWER_ERROR`, `CAPTURE_LAYOUT` và traceback trong log. Không sử dụng captcha bypass, cookie copying hoặc anti-bot bypass.

## Năm module giữ lại

GPT Keyword Checker; FAQ DOCX Generator; Slug URL Mapping; Redirect 301 Checker; Gemini & Grok Checker.
Redirect giữ flow HTTP Helper hiện có và extension `chrome_mb_http_helper`. Không đổi nghiệp vụ bốn module đầu.

## Kiểm thử lại

```powershell
.\.venv_win\Scripts\python.exe tools/run_tests.py
# Có Chrome/ChromeDriver và cho phép khởi động dịch vụ cục bộ:
.\.venv_win\Scripts\python.exe tools/run_tests.py --chrome
node tests/test_keyword_source_dom.js
```

`--chrome` chỉ mở trang fixture cục bộ. `tools/live_smoke.py` là lệnh riêng, chủ động gửi một prompt lên mỗi dịch vụ bằng AI User 01; chỉ chạy khi muốn kiểm thử tài khoản thật.

Xem `TEST_REPORT_v18_4_2.md`, `CHANGELOG_v18_4_2.md` và `DIRECTORY_STRUCTURE.txt`.
