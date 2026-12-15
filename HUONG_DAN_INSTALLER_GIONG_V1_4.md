# ToolSEO v18.4.6 — Installer giống v1.4

## Bạn chỉ cần một BAT trên MÁY BUILD

1. Cài Python 3.12 x64 (nếu chưa có). Giải nén ZIP đầy đủ.
2. Nhấp đúp `BUILD_WINDOWS_APP.bat`. Script tự tạo `.venv_win`, cài dependencies và build `dist\ToolSEO\ToolSEO.exe` bằng PyInstaller ONEDIR.
3. Nếu máy build thiếu **Inno Setup 6**, BAT sẽ hỏi trước khi cài bằng `winget` (nếu có); nếu từ chối hoặc không có winget, BAT dừng và hướng dẫn cài Inno Setup 6. Không tự ý bỏ qua lỗi.
4. BAT chạy smoke test cho 7 worker. Chỉ khi vượt qua smoke test mới tạo `release\ToolSEO_v18.4.6_Setup.exe`.
5. Chuyển **chỉ một tệp Setup.exe** sang máy Windows x64 khác.

## Trên máy người nhận

1. Nhấp đúp `ToolSEO_v18.4.6_Setup.exe`.
2. Trình cài Inno Setup có checkbox **Tạo biểu tượng ToolSEO trên Desktop** (bật mặc định, có thể bỏ chọn).
3. Cài phần mềm vào `%LOCALAPPDATA%\Programs\ToolSEO` (không cần quyền Admin).
4. Có shortcut Start Menu, mục Gỡ cài đặt của Windows và lựa chọn mở ToolSEO sau cài.
5. Không cần Python, pip, PyInstaller, Inno Setup hoặc source code trên máy nhận.

**Lưu ý:** Setup.exe không tự tải thư viện Python trên máy người nhận; các thư viện đã nằm trong bộ cài. Máy nhận vẫn cần Chrome (các module AI/redirect), internet và Microsoft Word desktop (DOC/DOCX → PDF). Một số ChromeDriver có thể tải ở lần đầu theo Selenium Manager. Cần cài/cấu hình extension nếu tính năng Redirect yêu cầu.

## Khác gì so với bản ONEFILE tự cài?

Bản mới dùng **ONEDIR bên trong + Inno Setup một file** như v1.4, để khởi động nhanh hơn và hỏi trước khi tạo shortcut. Mở ToolSEO.exe sẽ **không tự sao chép/cài đặt hoặc tự tạo icon** nữa. Quá trình cài và tạo shortcut chỉ do Inno Setup thực hiện theo lựa chọn người dùng.

Nếu cần bản EXE portable cho việc thử nhanh, bạn vẫn có thể dùng `BUILD_WINDOWS_PORTABLE_ONEFILE.bat`; đầu ra của script này là `dist\ToolSEO.exe`, **không** có trình cài/checkbox shortcut. Không chạy đồng thời hai BAT build vì dùng chung thư mục build/dist.

## Tính toàn vẹn / kiểm thử

`app.py` chỉ thay đoạn tự cài và tạo shortcut, không thay engine hay UI 7 module. Spec ONEDIR sử dụng chính bộ import/tài nguyên của bản ONEFILE hiện tại. Chưa thể chạy Inno Setup/PyInstaller Windows trong môi trường phân tích Linux: phải build và xác minh `release\ToolSEO_v18.4.6_Setup.exe` trên máy Windows x64 thực.

## Tài liệu gốc v1.4

Đã đối chiếu `BUILD_RELEASE.bat`, `Tool_SEO.spec` và `installer/Tool_SEO_v1.4.iss` trong bản v1.4 người dùng cung cấp. Cơ chế hoạt động và checkbox shortcut được khôi phục nhưng giữ tên/version/7 module của v18.4.6.
