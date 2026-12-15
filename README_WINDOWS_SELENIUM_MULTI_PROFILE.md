# Tool SEO Windows x64 — v18.4 + Gemini/Grok Selenium Multi-Profile

## Phạm vi và nguyên tắc

Bản này dùng **mã nguồn Tool SEO v18.4**, giữ 4 module: Keyword Checker ChatGPT, FAQ DOCX, Slug URL Mapping và Redirect 301 Checker. Chỉ bổ sung module thứ năm **Gemini & Grok Checker** với Selenium. Các engine v18.4 được giữ nguyên, ngoại trừ nhãn nhỏ trong trang Redirect phù hợp Windows (chế độ HTTP Helper vẫn còn).

**Không cần Chrome Extension mới cho Gemini/Grok; không có Device ID, mã ghép nối hoặc Incognito.** Lưu ý Redirect 301 vẫn dùng **HTTP Helper cũ** như trong v18.4 — không gỡ extension Redirect.

## Yêu cầu Windows

- Windows 10/11 x64, Python 3.12 x64 (cũng hỗ trợ Python 3.11 hoặc 3.13), Chrome cập nhật, Internet để pip và ChromeDriver (Selenium Manager) hoạt động.
- **Các Chrome AI Profile này là profile mới tách biệt**, không phải `Profile 6`/Chrome MB đang dùng hàng ngày. Mỗi profile được lưu cố định và có thể đăng nhập thủ công một lần; trang AI có thể yêu cầu xác minh/đăng nhập lại khi hết phiên.
- Chưa thể khẳng định mọi tài khoản Google cho phép đăng nhập qua trình duyệt Selenium; nếu nhà cung cấp chặn đăng nhập tự động, người dùng phải xử lý hợp lệ theo hướng dẫn của họ. Tool không vượt CAPTCHA hoặc xác minh tài khoản.

## Build, cài, mở

1. Giải nén ZIP vào đường dẫn không quá dài, ví dụ `D:\ToolSEO_v184_Selenium`.
2. Chạy `BUILD_WINDOWS_APP.bat`. Script tìm Python 3.12 tại `%LOCALAPPDATA%\Programs\Python\Python312\python.exe`, dùng `windows_python_probe.py` để tránh lỗi dấu nháy `python -c` của các bản trước. Script tự tạo `.venv_win`, cài `requirements_win.txt`, chạy PyInstaller. Log lỗi: `BUILD_WINDOWS_DIAGNOSTICS.log`.
3. Khi thành công, chạy EXE tại `dist\Tool SEO Win v1842 GPT UI GG\Tool SEO Win v1842 GPT UI GG.exe`, hoặc `INSTALL_WINDOWS_APP.bat` để tạo shortcut desktop.
4. Có thể chạy từ source sau khi có `.venv_win` bằng `RUN_TOOL_SEO_WINDOWS.bat`.

## Bước 1 — Đăng nhập một lần trên từng AI User

Trong module **Gemini & Grok Checker**:

1. Giữ profile root mặc định: `%LOCALAPPDATA%\ToolSEO\AI_Profiles` (có thể chọn ổ D: nếu muốn).
2. Chọn `AI User 01` rồi nhấn **Mở user để đăng nhập Gemini/Grok**.
3. Chrome thường (không Selenium) mở 2 tab Gemini, Grok trong profile riêng: `...\AI_Profiles\User_01\Default`. Hãy đăng nhập thủ công vào hai trang; không bật Incognito.
4. Đóng toàn bộ cửa sổ Chrome của AI User vừa đăng nhập, sau đó nhấn **Đã đóng Chrome — Lưu phiên**. Khi Chrome đã đóng, profile sẵn sàng cho Selenium.
5. Lặp lại cho `AI User 02`...`AI User 10` nếu cần. Các user không cần cùng tài khoản, nhưng hãy tuân thủ giới hạn và điều khoản của từng nền tảng.

**Không mở Chrome bằng tay vào cùng thư mục AI User trong lúc Selenium đang dùng**. Không chạy 2 ChromeDriver song song trên cùng `User_01`.

Ví dụ cấu trúc:

```
%LOCALAPPDATA%\ToolSEO\AI_Profiles\
  User_01\Default\    # Gemini + Grok session 01
  User_02\Default\    # Gemini + Grok session 02
  User_03\Default\    # Gemini + Grok session 03
```

## Bước 2 — Excel, keyword trực tiếp trên UI và chạy kiểm tra

- Input Excel **chỉ bắt buộc có cột prompt** (ví dụ A=Prompt, từ dòng 2). Có thể giữ file mẫu cũ `samples\gemini_grok_checker\Mau_Input_Gemini_Grok.xlsx`, nhưng cột keyword B trong đó **không còn được dùng trong giao diện mới**.
- Mở nhóm **Keyword cần kiểm tra** và nhập trực tiếp từng keyword trong các ô, bấm `+` để thêm. Đây là danh sách chung cho mọi prompt trên cả Gemini và Grok, tương tự module GPT; giá trị được lưu vào thiết lập của tool cho lần sau.
- Trong **Thiết lập chạy** (giống GPT): **Check / prompt (1–100; mặc định 10)** gửi mỗi prompt N lần riêng trên *mỗi* nền tảng; **Tab / batch (1–10)** giữ nguyên cơ chế batch; **Loại URL ImgBB**: `Viewer (ibb.co)` hoặc `Direct image` (mặc định); **Upload overview** để đăng ảnh tổng lên ImgBB khi có key; **Khoanh đỏ ngày/giờ Windows** để bật/tắt khung đỏ trên taskbar thật. Nếu không chụp được taskbar, không tạo đồng hồ giả.
- Tick 1–10 AI User theo **thứ tự dự phòng**, chọn Gemini và/hoặc Grok, chọn số tab/batch 1–10. **User đầu tiên chạy liên tục qua các batch; chỉ khi Gemini/Grok xác nhận hết lượt mới chuyển sang user kế tiếp.** Gemini và Grok có hàng đợi giới hạn tách riêng và mỗi nền tảng bắt đầu từ user đầu tiên.
- Engine xử lý **toàn bộ prompt Gemini trước, sau đó mới xử lý Grok**. Mỗi batch gửi prompt vào toàn bộ N tab, rồi xác minh câu trả lời, khoanh keyword và chụp từng tab. Mỗi user một ChromeDriver tại một thời điểm, không có Chrome Incognito, không sao chép cookies/password.
- File đầu ra mở mặc định tại sheet **`Tong_hop`**: mỗi cặp **prompt × lần check** chiếm 1 hàng, cột **E = trạng thái Gemini**, **F = trạng thái Grok**; cột **U = Lần check**. Ví dụ 2 prompt × 10 check × 2 nền tảng = 40 lượt xử lý, 20 dòng `Tong_hop` (cộng header). Có thêm các cột số lần xuất hiện, ảnh local, ImgBB, nguồn, lỗi và Chrome User được tách riêng theo provider.
- Sheet **`Results`** giữ 20 cột đầu không đổi và thêm **U = Lần check** để lưu chi tiết từng prompt/provider/check và Resume. Chương trình lưu cả hai sheet nguyên tử sau từng kết quả; vẫn hỗ trợ tiếp tục từ checkpoint v18.4.1 thiếu sheet tổng hợp.
- Ảnh được lưu trong `Gemini_Grok_Screenshots`. Ảnh chuẩn ghép **thanh URL Chrome thật + WebDriver viewport thật + taskbar/giờ Windows thật nếu đang nhìn thấy**, dùng chung các hàm Win32 của module GPT. Dải tab/infobar Selenium không được đưa vào bằng chứng; không xóa bằng cách vẽ đè. Nếu Win32 không chụp được, lưu **`VIEWPORT_ONLY`** và ghi rõ trong Excel.
- Ảnh **overview** luôn tạo local theo từng nền tảng trong `Gemini_Grok_Overview` (chia trang, tối đa 20 ảnh/trang để tránh thiếu RAM); khi chọn **Upload overview**, link được xuất tại sheet **`Overview`**. Không có API key hoặc upload lỗi vẫn giữ ảnh local.
- Nếu dừng hoặc lỗi, chọn file kết quả trong **Resume Excel**. Số Check / prompt phải giống lần chạy đã tạo Excel (checkpoint cũ chỉ có 1 check nên chọn **1** khi Resume). Kết quả đã có ảnh xác minh sẽ được giữ nguyên; các dòng timeout/lỗi sẽ chạy lại. Keyword nhập trong UI phải khớp bản lần đầu để tránh resume nhầm dữ liệu.
- ImgBB tùy chọn; không có key vẫn lưu ảnh PNG local.

## Trạng thái & giới hạn quan trọng

- `Xuất hiện` / `Không xuất hiện`: chỉ kết luận khi nhận được một assistant/model message mới có nội dung ổn định theo heuristic và không thấy trạng thái đang tạo.
- `Giới hạn lượt`: nền tảng trả thông báo giới hạn rõ ràng. Tool lưu checkpoint, thu nốt các tab đã gửi và chỉ chuyển các prompt bị từ chối/chưa gửi sang user dự phòng kế tiếp. Nếu mọi user đều hết lượt, tool dừng và hỗ trợ Resume khi có lượt trở lại.
- `Timeout`, `Không xác định câu trả lời`, `Yêu cầu đăng nhập`, `Lỗi Chrome profile`, `Lỗi chụp ảnh`: **không tự kết luận keyword vắng mặt và không kích hoạt chuyển user**.
- Selenium chỉ dùng DOM selectors có đánh dấu câu trả lời của AI. Gemini/Grok thay đổi giao diện thường xuyên; nếu selector không còn đúng thì báo lỗi, không tự lấy toàn bộ body gây nhận nhầm keyword trong prompt. Nên thử bằng 1–2 dòng trên từng tài khoản trước khi kiểm tra hàng loạt.
- Trong khi chụp, dùng `document.documentElement.style.zoom = '75%'` tạm thời, sau đó phục hồi; đây **là CSS zoom, không phải Chrome Tabs Zoom API**. Keyword được khoanh từ DOM Range; text trải nhiều node có thể không khoanh hoàn chỉnh.
- **Ảnh bằng chứng**: ghép URL Chrome thật (Win32) với viewport Selenium chỉ chứa nội dung trang, thêm taskbar Windows thật nếu có. Dải thông báo Selenium nằm ngoài viewport nên không có trong ảnh. Khi Win32 lỗi, lưu viewport và ghi `VIEWPORT_ONLY` trong Excel; không giả mạo thanh địa chỉ hay đồng hồ.
- **Citation**: chỉ thu thập link trực tiếp trong DOM của câu trả lời; popup Sources, `+N` chưa được xử lý đầy đủ. Nếu có dấu nguồn mà không đọc được URL thì ghi `Cần xác minh nguồn`.
- Bản này **chưa được chạy nghiệm thu trực tiếp trên Windows hoặc với tài khoản Gemini/Grok thực**. Các kiểm thử hiện tại là offline/mock; xem `TEST_REPORT_WINDOWS_SELENIUM.md`.
- Khi đóng app lúc worker đang chạy, hệ điều hành có thể buộc dừng ChromeDriver đột ngột, nên ưu tiên nút **Dừng an toàn** để lưu checkpoint và giải phóng profile.

## Kiến trúc

- `features/gemini_grok_checker/profiles.py`: 10 profile cố định, Windows process lock, `webdriver.Chrome`.
- `features/gemini_grok_checker/dom_scripts.py`: selectors, extract answer/citation, highlight Range.
- `features/gemini_grok_checker/engine.py`: login, batches, Excel checkpoint 2 sheet, screenshot, ImgBB.
- `features/gemini_grok_checker/gpt_style_capture.py`: dùng lại Win32 capture GPT, ghép ảnh không có infobar.
- `features/gemini_grok_checker/page.py`: trang thứ năm PySide6.
- `app.py`: worker marker `--gemini-grok-worker`, không thay bốn đường chạy cũ.

## Chạy unit tests trong venv

```
.venv_win\Scripts\python.exe -m pip install pytest
.venv_win\Scripts\python.exe -m pytest -q tests
```
