# Changelog — Gemini/Grok UI keyword, side-by-side Excel, clean screenshot

## Đã thực hiện

1. **Keyword nhập từ UI như module GPT**: nhập trực tiếp nhiều keyword vào các ô (+/-); cột keyword Excel không còn hiển thị trong UI, danh sách dùng chung cho mọi prompt/cả hai nền tảng và được lưu trong SettingsStore. Worker nhận nhiều `--keyword-value` từ giao diện; CLI cũ vẫn chấp nhận `--keyword-col` để tương thích.
2. **Excel tổng hợp**: sheet `Tong_hop` mở đầu, mỗi prompt đúng một hàng; `Gemini` và `Grok` cạnh nhau (E/F); cột riêng cho số lần xuất hiện, ảnh, ImgBB, URL nguồn, trạng thái ảnh, user và lỗi. Sheet `Results` 20 cột vẫn tồn tại cho checkpoint/Resume, giữ nguyên dữ liệu chi tiết. Resume file cũ sẽ tự tạo lại `Tong_hop` mà không đổi dữ liệu gốc.
3. **Ảnh giống luồng GPT**: chia sẻ các hàm Win32 chụp thanh URL thật/taskbar/clock và ghép với ảnh viewport thật. Dải thông báo Selenium nằm ngoài viewport; không tô đè hoặc làm giả thanh trình duyệt. Nếu không chụp được Chrome Win32 sẽ dùng `VIEWPORT_ONLY`. Selenium Chrome options loại `enable-automation` để không hiện infobar từ đầu.
4. **Không thay đổi** thứ tự Gemini hết trước rồi Grok, 1–10 tab/batch, 1–10 AI User, đăng nhập thường trên profile riêng, kiểm tra DOM, highlight, zoom tối thiểu 75%, ImgBB, Redirect/ChatGPT/Slug/FAQ engine.

## Kiểm thử

- Bộ test riêng `test_gg_*.py`: 53 bài, **45 passed / 8 skipped**, không failures/errors (kiểm thử offline/mocks).
- Bộ kiểm thử toàn ứng dụng: 64 bài, 54 passed, 8 skipped, 2 errors do môi trường không cài được **PySide6**; hai bài lỗi là kiểm thử khởi tạo Qt và `EngineProcessRunner`.
- `compileall`: pass cho source Python.
- Chưa kiểm chứng trực tiếp Win32 Chrome, Selenium/Gemini/Grok đăng nhập trên máy Windows. Người dùng cần chạy test thực tế trước batch lớn.
- Không đóng gói `.venv_win`, profile/session Chrome, dist/build logs; chạy `BUILD_WINDOWS_APP.bat` trên Windows để cài dependencies/build EXE.
