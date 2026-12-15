# PROMPT CHO CODEX — PORT TOOLSEO WINDOWS INSTALLER V1.4-STYLE SANG MACOS ARM64

Bạn là senior Python/macOS packaging engineer. Tôi cung cấp ZIP toàn bộ source ToolSEO v18.4.6 bản **Windows Inno Setup (ONEDIR nội bộ, một Setup.exe phân phối) theo cơ chế v1.4**. Hãy thực sự sửa code, test và đóng gói bản **macOS Apple Silicon M1–M5**, không dừng ở tư vấn. Giữ nguyên bản Windows, toàn bộ nghiệp vụ và đầu ra Excel hiện có.

## Đồng bộ trải nghiệm cài đặt với ToolSEO v1.4 Windows

Bản Windows mới build PyInstaller ONEDIR rồi dùng Inno Setup tạo `ToolSEO_v18.4.6_Setup.exe`; bộ cài có checkbox **Tạo biểu tượng ngoài Desktop**. Khi chuyển macOS, giữ nguyên nguyên tắc **xin lựa chọn của người dùng**: ưu tiên DMG có biểu tượng kéo vào Applications theo chuẩn macOS, và cung cấp tùy chọn tạo alias Desktop ở lần mở đầu nếu người dùng chọn. Không tự tạo alias/symlink chỉ vì người dùng mở ứng dụng. Không xóa hoặc thay alias không thuộc ToolSEO. Người dùng có thể mở từ Applications/Finder/Dock mà không cần Desktop alias. Không phụ thuộc vào Inno Setup trên macOS.


## Mục tiêu sử dụng cuối cùng

**Trên máy build Mac:** chỉ cần chạy/double click `BUILD_MAC_APP.command` (hoặc `BUILD_MAC_APP.sh` tương ứng) để cài môi trường build, kiểm thử, tạo `dist_mac/ToolSEO.app`, đặt ứng dụng ổn định ở `~/Applications/ToolSEO.app` (hoặc `/Applications` nếu người dùng cho phép), và cung cấp lựa chọn **tạo icon ToolSEO trên Desktop** (không tự tạo nếu chưa được người dùng chọn). Không cần mở Terminal mỗi lần dùng. Giữ icon `assets/cat_icon.icns` và hiển thị đẹp trên Dock/Finder/Retina.

**Để gửi cho Mac khác:** xuất `ToolSEO_Mac_ARM64.dmg` chứa `ToolSEO.app` và hướng dẫn kéo vào Applications, không cần cài Python hoặc chạy source code trên máy nhận. Khi mở app lần đầu, có tùy chọn tạo alias/shortcut đến bản `.app` trong Applications trên Desktop; phải tránh shortcut gãy khi di chuyển DMG. Ưu tiên phát hành bản có ký/notarize nếu có chứng chỉ; nếu không, mô tả đúng giới hạn Gatekeeper, không hướng dẫn tắt cơ chế bảo mật toàn hệ thống. **Không cố tạo EXE Windows trên Mac:** deliverable phân phối của macOS là `.app/.dmg`.

## Yêu cầu phân tích ban đầu

1. Giải nén, đọc source, lập báo cáo đầy đủ thành phần Windows-only, kiểm tra `app.py`, `core/process_runner.py`, `core/app_paths.py`, `core/desktop_shortcut.py`, `core/portable_install.py`, `ToolSEO_Windows_ONEFILE.spec`, thư mục features và PySide6 UI.
2. Giữ nguyên BAT/spec và logic portable installer Windows, không để startup trên Mac chạy thao tác Windows.
3. Tạo lớp adapter platform rõ ràng cho file paths, subprocess workers, Chrome profile, capture, installer và Word-to-PDF.
4. Mọi file làm việc (Excel, checkpoint, ảnh cache, logs) phải ở vị trí có quyền ghi, không ghi bên trong bundle `.app` chỉ đọc. Hỗ trợ đường dẫn Unicode/khoảng trắng.

## Bảy module phải tồn tại và chạy được

1. GPT Keyword Checker: gửi prompt đúng một lần mỗi check, xác minh câu trả lời, nhận diện keyword, xuất **GPT - Từ khóa bắt được** và **GPT - Số lần từng keyword**, chụp ảnh thật/khoanh từ khóa/ghép ảnh.
2. Gemini Checker: giữ batch/checkpoint/Resume và cột từ khóa bắt được.
3. Grok Checker: giữ batch/checkpoint/Resume và cột từ khóa bắt được; phân biệt quota, rate limit, CAPTCHA; không tự chuyển tài khoản nhằm vượt qua giới hạn.
4. Redirect 301 Checker: giữ Chrome HTTP Helper, xác minh chính xác profile, chuỗi HTTP, mapping, xuất Excel; extension phải được cài ngoài `.app` tại thư mục bền vững.
5. Slug URL Mapping: giữ nguyên đầu ra và thuật toán.
6. FAQ DOCX Generator: tải ~1.000 ảnh/100 DOCX với pooling, cache giới hạn, retry, tôn trọng 429/Retry-After, checkpoint/Resume, tự dọn cache khi toàn bộ DOCX thành công, giữ cache khi lỗi hoặc dừng.
7. DOC/DOCX → PDF: thay Windows `win32com` bằng Microsoft Word for Mac qua AppleScript/JXA nếu kiểm thử được hoặc LibreOffice CLI làm lựa chọn rõ ràng; không mất dữ liệu gốc và không tuyên bố giống hệt layout nếu backend khác.

## Chrome trên macOS

- Tìm Chrome ở `/Applications/Google Chrome.app` và người dùng có thể tùy chỉnh đường dẫn.
- Tìm thông tin Chrome profile ở `~/Library/Application Support/Google/Chrome` khi được cấp quyền.
- Dùng **profile tự động hóa riêng** (persistent), yêu cầu đăng nhập thủ công một lần; không sao chép cookie/Keychain của profile đang hoạt động một cách thiếu an toàn.
- Không mặc định Incognito; tránh profile lock; tương thích Selenium 4, ChromeDriver/Selenium Manager ARM64; worker đóng an toàn, không tạo quy trình mồ côi.
- Không tự động vượt CAPTCHA, quota, anti-bot hoặc giới hạn của nền tảng. Có cơ chế dừng/Resume bảo toàn trạng thái khi dịch vụ từ chối yêu cầu.

## Screenshot macOS

- Thay `win32gui`, `PrintWindow`, `BitBlt`, GDI và các đoạn ctypes Windows bằng Selenium screenshot cho nội dung web; có phương án ScreenCaptureKit/`screencapture` chụp cửa sổ thật nếu cần thanh Chrome và được cấp quyền Screen Recording.
- Giữ zoom 75%, keyword bounding boxes, cuộn/ghép ảnh không lặp, dừng hợp lý khi layout thay đổi; không dựng ảnh hoặc thanh địa chỉ giả.
- Nếu không lấy được ảnh ứng dụng do quyền macOS, hiển thị nguyên nhân và dùng ảnh viewport rõ ràng, không báo thành công giả.

## Build, launcher, Desktop alias

- File `BUILD_MAC_APP.command` là **entrypoint duy nhất** trên máy Mac build: kiểm tra Python 3.12 arm64, tạo `.venv_mac`, pip install `requirements_mac.txt`, chạy kiểm thử, build `.app` với `ToolSEO_Mac.spec`, smoke test app và tạo DMG.
- PyInstaller macOS dùng bundle `.app` có `CFBundleIdentifier`, `Info.plist`, `NSHighResolutionCapable`, icon `assets/cat_icon.icns`, `windowed=True`, `console=False`. Bundle phải chứa đúng asset/tài nguyên, tất cả hidden imports/Qt plugins và các worker mode.
- Worker QProcess của ứng dụng đóng gói phải khởi chạy đúng executable nhị phân trong `.app` với marker `--engine-worker`, `--faq-docx-worker`, `--redirect-worker`, `--gemini-grok-worker`, `--doc-pdf-worker`, `--slug-map-worker`; đừng spawn Finder hoặc chạy lại giao diện gây đệ quy.
- Sau build, copy `.app` đến thư mục Applications ổn định và đặt Desktop alias/symlink trỏ đến ứng dụng **đã cài**; không trỏ vào `.app` trên DMG hoặc thư mục build tạm.
- Khi mở app đã cài trên Mac nhận, có tùy chọn tạo/khôi phục Desktop alias nếu chưa có; không xóa/ghi đè file không thuộc ToolSEO trên Desktop. Nếu quyền bị từ chối, app vẫn chạy.
- App nhận có thể mở bằng double-click; không yêu cầu cài Python, Selenium, PySide6, numpy hay pip.
- Word for Mac/Chrome vẫn là phần mềm bên ngoài khi dùng module tương ứng; chỉ dẫn quyền Automation và Screen Recording rõ ràng.

## Kiểm thử bắt buộc

- Self-test GUI đủ 7 module; Python tests không cần mạng; worker --help và smoke tests khi frozen.
- Thử opening `.app` từ Finder, Dock, icon Desktop; thử mở `.app` nằm trong `~/Applications` và DMG chưa copy; bảo đảm không tạo alias gãy.
- Kiểm thử paths Unicode, tài nguyên bundled, Apple Silicon native (`arm64`), app lifecycle, exit codes, Qt UI on Retina.
- Kiểm tra các module xuất Excel đúng cột, chụp ảnh, stop/resume; giả lập 1.000 ảnh và 100 DOCX; tài khoản AI/Chrome thực chỉ thử khi được phép và phân biệt rõ với mock.
- Test DOC→PDF trên Word for Mac/LibreOffice thật nếu có; báo cáo khác biệt layout, không khẳng định chính xác tuyệt đối nếu chưa được xác minh.

## Đầu ra phải bàn giao

1. ZIP toàn bộ source có thay đổi, giữ build Windows chạy độc lập.
2. `BUILD_MAC_APP.command`, `BUILD_MAC_APP.sh`, `RUN_TOOLSEO_MAC.command`, `requirements_mac.txt`, `ToolSEO_Mac.spec`.
3. `dist_mac/ToolSEO.app`, `dist_mac/ToolSEO_Mac_ARM64.dmg` nếu đang có máy build Mac; nếu không phải Mac, ghi rõ không thể build/thử thực tế.
4. `README_MAC.md` với hướng dẫn 1-click build, cài đặt, icon Desktop, Chrome/profile, Word, quyền macOS.
5. Danh sách file sửa, báo cáo test PASS/FAIL/SKIP, các phụ thuộc ngoài app và các vấn đề chưa xử lý.

**Bắt đầu ngay bằng kiểm kê source và sửa mã nguồn. Không chỉ viết mô tả hoặc bản thiết kế. Không thay đổi logic nghiệp vụ Windows hoặc xóa module khi gặp lỗi port.**
