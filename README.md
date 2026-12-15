# Tool SEO v18.4.6 — Mã nguồn đầy đủ

Bản cập nhật 15/11/2026 đã gỡ module Grok. Các module còn lại và luồng xử lý được giữ nguyên.

Chạy `dist/ToolSEO/ToolSEO.exe`; bộ cài mới ở `release/ToolSEO_v18.4.6_Setup.exe`.
Xem `BAO_CAO_TOI_UU_20261115.md` để biết dung lượng đã dọn và kết quả kiểm thử.

## Chạy từ mã nguồn (Windows x64)

Khuyến nghị Python 3.12 x64. Mở PowerShell tại thư mục đã giải nén:

```powershell
py -3.12 -m venv .venv_win
.\.venv_win\Scripts\python.exe -m pip install -r requirements_win.lock.txt
.\.venv_win\Scripts\python.exe app.py
```

Sau khi đã tạo môi trường, có thể mở `RUN_TOOL_SEO_WINDOWS.bat`.

## Build file exe

Chạy `BUILD_WINDOWS_APP.bat`. Bản build dùng PySide6 6.8.3.
File được tạo tại `dist\Tool SEO v1846 Separate AI\Tool SEO v1846 Separate AI.exe`.
Có thể chạy `INSTALL_WINDOWS_APP.bat` sau khi build để cài và tạo shortcut mới.

## Kiểm thử

```powershell
.\.venv_win\Scripts\python.exe -X utf8 -m unittest discover -s tests -p "test_gg*.py"
.\.venv_win\Scripts\python.exe -X utf8 -m unittest discover -s tests -p "test_runtime_stability_v1846.py"
```

Các bài Chrome thật yêu cầu cấu hình riêng; các kiểm thử mặc định không đăng nhập hay gửi prompt lên tài khoản thật.

## Các phần chính

- `app.py`: menu sáu module và worker.
- `features/gemini_checker`: module Gemini; module Grok đã được gỡ.
- `features/gemini_grok_checker`: phần dùng chung — Selenium, checkpoint, Resume, DOM, ảnh.
- `features/keyword_checker`, `engine/gpt_checker_v33.py`: ChatGPT.
- `core`, `ui`, `assets`, `samples`, `chrome_mb_http_helper`: thành phần và tài nguyên đầy đủ.
- `tests`: kiểm thử; `tools`: công cụ bảo trì của dự án.

Xem `HUONG_DAN_v1846.md` để biết hành vi Resume, quy tắc ảnh 75% và giới hạn đã kiểm chứng.
Các CHANGELOG/README/TEST_REPORT mang tên v18.4.1/v18.4.2 là tài liệu lịch sử; một số công cụ `tools/update_*` là script nâng cấp cũ, không cần chạy để sử dụng bản này.

Gói không chứa .venv, file exe, thư mục build, profile Chrome, cookie hoặc API key.
`SOURCE_MANIFEST.json` ghi SHA-256 của từng file trong gói (trừ chính manifest).

## Module DOC / DOCX → PDF (tích hợp bổ sung)

Module mới chuyển hàng loạt `.doc` / `.docx` sang PDF ngay trong giao diện ToolSEO,
có chọn thư mục, quét thư mục con, tùy chọn ghi đè, tiến độ, nhật ký và dừng an toàn.
Cần Windows và Microsoft Word desktop; thư viện COM `pywin32` được bổ sung vào build.
Chi tiết: [HUONG_DAN_DOC_PDF.md](HUONG_DAN_DOC_PDF.md).

## Bản vá FAQ DOCX – tải ảnh ổn định (2026-11-06)

Cache ảnh ibb.co/prnt.sc, giãn request dùng chung nhiều luồng, xử lý HTTP 429/Retry-After, Resume kết quả DOCX, dừng an toàn. Xem `HUONG_DAN_FAQ_TAI_ANH_ON_DINH.md`. Không thay đổi các module Gemini, ChatGPT, Redirect, Slug, DOC → PDF.

## FAQ DOCX: 100 DOCX / 1.000 ảnh và cache tự dọn (bổ sung)

Tái dùng session HTTP riêng theo worker xuyên suốt batch, giữ cache tối đa 1024 MB, tạm dừng an toàn khi bị 403/429 hoặc nhiều timeout; tự xóa cache sau khi **tất cả DOCX** thành công, giữ cache khi cần Resume. Mặc định bật tự dọn, có checkbox trên UI. Đọc `HUONG_DAN_FAQ_1000_ANH_CACHE_TU_DON.md` và `tests/test_faq_1000_images.py`.

## GPT: danh sách từ khóa và số lần xuất hiện (bổ sung)

Kết quả ChatGPT xuất Excel ở sheet `Kết quả` với cột **E — GPT - Từ khóa bắt được**
và cột **F — GPT - Số lần từng keyword**. Mỗi lần check có nhãn `1.`, `2.`...
riêng theo một dòng prompt; lỗi/giới hạn không bị xem là "Không có".
Bảng kết quả trên giao diện GPT cũng đặt tên cột **Từ khóa bắt được**.

Chỉ liệt kê các keyword **đã nhập trước trong giao diện** và được matcher tìm thấy
trong câu trả lời GPT; không tự động suy luận mọi tên ngân hàng ngoài danh sách.
Xem `HUONG_DAN_GPT_TU_KHOA_XUAT_EXCEL.md` và
`tests/test_gpt_keyword_excel_v1846.py`.

## Icon Desktop / mở ToolSEO bằng một cú nhấp đúp

`BUILD_WINDOWS_APP.bat` tự cài bản build thành công và tạo shortcut **Tool SEO v18.4.6** trên Desktop. Nếu muốn cài lại icon mà không build, chạy `INSTALL_WINDOWS_APP.bat`. Khi chạy GUI, ứng dụng cũng có thể tự tạo shortcut nếu chưa có. Có thêm `INSTALL_MAC_DESKTOP.command` và icon ICNS dành cho **bản `.app` macOS sau khi đã port** (gói mã nguồn này vẫn dùng Windows). Xem `HUONG_DAN_ICON_DESKTOP.md`.

## Windows portable — 1 BAT, 1 EXE, Desktop icon

Chạy `BUILD_WINDOWS_APP.bat` trên Windows x64. Khi build và smoke tests thành công, sẽ có `dist\ToolSEO.exe` (một EXE duy nhất) và Desktop shortcut `Tool SEO v18.4.6`. Gửi riêng EXE cho Windows x64 khác; máy nhận double-click một lần để mở và tạo shortcut Desktop (không cần Python). Cần Chrome để chạy các module web và Word Desktop để chuyển DOC/DOCX sang PDF. Xem `HUONG_DAN_BUILD_1_BAT_1_EXE_DESKTOP.md`.

Prompt Codex chuyển sang Mac và tạo `.app`/`.dmg`: `PROMPT_CODEX_MACOS_1_BUILD_1_APP_DESKTOP_DMG.md`.


## Cập nhật 17/11/2026: ảnh backup ChatGPT và link nguồn Gemini

ChatGPT giữ PNG offline theo từng prompt, kể cả upload thành công. Gemini lấy link nguồn bằng bộ quét HTML như ChatGPT và có danh sách website riêng. EXE và Setup đã cập nhật. Xem `HUONG_DAN_CHATGPT_ANH_BACKUP.md`, `HUONG_DAN_GEMINI_LINK_NGUON.md` và `verification/backup_links_20261117.json`.


## Cập nhật 17/11/2026: đảm bảo tỷ lệ ChatGPT

Có công tắc bật/tắt, ngưỡng kích hoạt, tỷ lệ mục tiêu và số vòng chạy lại. Giữ nguyên số lượt; chỉ lượt chạy lại xuất hiện mới thay dữ liệu cũ. Hỗ trợ bật khi Resume checkpoint cũ, lưu đầy đủ lịch sử và báo chưa đạt khi hết vòng. EXE và Setup đã cập nhật. Xem `HUONG_DAN_CHATGPT_DAM_BAO_TY_LE.md` và `verification/chatgpt_rate_assurance_20261117.json`.


## Cập nhật 18/11/2026: vòng/batch ChatGPT và tải ảnh Lightshot

Pha đảm bảo tỷ lệ dùng Check / prompt làm ngân sách mỗi vòng, Tab / batch làm số tab mỗi đợt. Đủ tỷ lệ thì đóng các tab còn chờ và chuyển prompt. Thêm module Tải ảnh Lightshot đọc cột URL ảnh của Excel ChatGPT, tải về thư mục và tên ảnh theo prompt. EXE và Setup đã cập nhật. Xem `HUONG_DAN_CHATGPT_DAM_BAO_TY_LE.md`, `HUONG_DAN_TAI_ANH_LIGHTSHOT.md` và `verification/batch_download_20261118.json`.


## Chọn cột Excel khi tải ảnh — 18/11/2026

Module Tải ảnh Lightshot cho chọn sheet, cột prompt, cột link ảnh và dòng bắt đầu. Hỗ trợ tiêu đề tùy ý như Câu hỏi/ChatGPT, tự gợi ý cột và nhớ lựa chọn cho file vừa dùng. EXE và Setup đã cập nhật. Xem `HUONG_DAN_TAI_ANH_LIGHTSHOT.md` và `verification/lightshot_columns_20261118.json`.


## Resume ảnh và tải lại ảnh lỗi — 19/11/2026

Module tải ảnh có checkpoint sau từng ảnh, Resume vào cùng thư mục, bỏ qua ảnh thành công và nút tải lại riêng ảnh lỗi. Hỗ trợ nhập tiến độ bản cũ từ CSV + Excel gốc. EXE/Setup đã cập nhật. Xem `HUONG_DAN_TAI_ANH_LIGHTSHOT.md` và `verification/lightshot_resume_20261119.json`.


## Cập nhật 25/11/2026: gỡ Keyword Checker và tách log tải ảnh

Đã gỡ trang và package Keyword Checker, chặn worker cũ và loại module khỏi các cấu hình đóng gói. Ba thành phần giao diện mà Gemini còn dùng đã chuyển sang `ui/checker_controls.py`. Các hàm chụp/xuất kết quả dùng chung bởi Gemini/PER vẫn được giữ trong engine dùng chung.

Lightshot hiển thị riêng không có link và lỗi tải ở thống kê, các tab log, CSV và checkpoint. Resume/tải lại lỗi không thử các mục URL rỗng. EXE và Setup đã cập nhật. Xem `HUONG_DAN_TAI_ANH_LIGHTSHOT.md` và `verification/keyword_remove_20261125.json`.
