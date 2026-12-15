# ToolSEO v18.4.6 — Windows Onefile + Desktop icon

## Chỉnh sửa thực tế trong source

- `BUILD_WINDOWS_APP.bat`: một file BAT chạy toàn bộ build, kiểm thử bản EXE, cài Desktop shortcut.
- `ToolSEO_Windows_ONEFILE.spec`: PyInstaller onefile `dist\ToolSEO.exe`, nhúng Python/PySide6/selenium và 7 module.
- `INSTALL_WINDOWS_APP.ps1`: cài per-user theo SHA256 và đặt Desktop shortcut `.lnk`.
- `INSTALL_WINDOWS_APP.bat`: tùy chọn chạy lại bước cài và tạo shortcut từ bản EXE đã build.
- `core/portable_install.py`: EXE đã gửi sang Windows khác tự copy vào `%LOCALAPPDATA%\Programs\ToolSEO` ở lần mở GUI đầu tiên.
- `core/desktop_shortcut.py`: tạo shortcut trỏ tới bản EXE ổn định, icon trỏ tới `.exe,0` chứ không tới file ICO giải nén tạm.
- `app.py`: chỉ khởi tạo cài đặt Desktop khi chạy UI, **không** kích hoạt từ worker hoặc self-test.
- `tools/verify_frozen.py`: smoke-test `--self-test` + 6 worker markers trên EXE đóng gói.
- `tests/test_onefile_distribution.py`: 5 kiểm thử đơn vị, không chạm Desktop thật.
- `tests/test_desktop_shortcut.py`: cập nhật bài kiểm thử việc chỉ chạy startup từ UI.
- `HUONG_DAN_BUILD_1_BAT_1_EXE_DESKTOP.md`: hướng dẫn build/sử dụng/giới hạn.
- `PROMPT_CODEX_MACOS_1_BUILD_1_APP_DESKTOP_DMG.md`: prompt Codex để chuyển sang Mac ARM64 với cơ chế một lệnh build và Desktop alias.

## Các phần giữ nguyên

Tất cả 7 engine và luồng nghiệp vụ/Excel: GPT, Gemini, Grok, Redirect 301, Slug Mapping, FAQ DOCX, DOC→PDF. Không thay đổi code nhận diện keyword, browser capture, kiểm tra quota hoặc ảnh.

## Kết quả thử nghiệm hiện tại

- 5/5 kiểm thử onefile phân phối: PASS (mock/đơn vị).
- 5/5 kiểm thử Desktop shortcut: PASS (mock/đơn vị).
- 3/3 kiểm thử Excel GPT: PASS.
- 2/2 kiểm thử FAQ, trong đó có batch mô phỏng 100 DOCX/1.000 ảnh: PASS.
- Python syntax/compile: PASS.
- **PyInstaller EXE và Desktop shortcut trên Windows thật: CHƯA KIỂM THỬ**, vì môi trường này không phải Windows. BAT sẽ tự build và xác minh khi chạy trên Windows.
