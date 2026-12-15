# Tool SEO Windows v18.4.2 — Gemini & Grok UI giống GPT

Đây là mã nguồn Windows đầy đủ, giữ lại **đủ 5 module v18.4**, chỉ thay đổi màn hình Gemini/Grok và sự kiện giám sát của engine Gemini/Grok.

## Chạy trên Windows 64-bit

1. Giải nén ZIP vào một thư mục ngắn, ví dụ `D:\ToolSEO_v1842` (không chạy ngay trong ZIP).
2. Đảm bảo Chrome được cài và có Python 3.11–3.13 x64, nếu chưa có thì cài.
3. Nhấp đúp **`BUILD_WINDOWS_APP.bat`** để dựng ứng dụng. Script tạo `.venv_win`, cài package từ `requirements_win.txt`, build bằng PyInstaller và tự mở ứng dụng thành công. Nếu lỗi, xem `BUILD_WINDOWS_DIAGNOSTICS.log`.
4. EXE nằm tại `dist\Tool SEO Win v1842 GPT UI GG\Tool SEO Win v1842 GPT UI GG.exe` (luôn giữ nguyên cả thư mục `dist` của ứng dụng onedir).
5. Nếu muốn cài vào `AppData\Local\Programs` và tạo shortcut Desktop, chạy `INSTALL_WINDOWS_APP.bat` **sau khi build**.

## Sử dụng Gemini & Grok Checker

- **Dữ liệu đầu vào:** Chọn Excel prompt, workspace kết quả, tên sheet, dòng bắt đầu và cột Prompt. Keyword nhập trực tiếp trên UI như GPT, không cần cột keyword trong Excel.
- **Nền tảng:** Chọn Gemini, Grok hoặc cả hai.
- **Chrome — AI User:** Có 10 user chuyên dụng với dữ liệu đăng nhập riêng (`AI_Profiles\User_01...User_10`). Chọn user ở ô đăng nhập, bấm **Mở Chrome đăng nhập**, đăng nhập thủ công, đóng *toàn bộ Chrome của user đó*, rồi bấm **Đã đóng Chrome — Lưu phiên**.
- **User tham gia:** Mở danh sách; tick theo đúng thứ tự muốn chạy. Bên cạnh user hiện 1, 2, 3... là **thứ tự dự phòng khi chạm giới hạn**. User đầu chạy liên tục qua nhiều batch; chỉ chuyển User 2 nếu có thông báo hết lượt rõ ràng. Có **Chọn tất cả** / **Bỏ chọn**.
- **Tab / batch:** Mặc định 10, điều chỉnh từ 1 đến 10. Trong một batch: mở tab lần lượt, nhập/gửi prompt, sau đó thu câu trả lời và chụp từng tab. Không có 10 phiên Selenium song song độc lập.
- **Ảnh:** Engine zoom trang 75%, đánh dấu keyword nếu xuất hiện; nếu vắng mặt lưu ảnh phần đầu và cuối của câu trả lời. Ảnh luôn lưu local, tùy chọn upload ImgBB nếu nhập API key.
- **Kết quả:** Panel phải hiển thị số Đã xử lý/Xuất hiện/Không xuất hiện/Lỗi, progress bar, bảng kết quả theo thời gian thực và log. Nhấp đúp ô URL ảnh/link nguồn để mở.
- **Dừng:** Nút Dừng an toàn ghi cờ và giữ checkpoint. Chỉ hai trạng thái **Xuất hiện** / **Không xuất hiện** được tính là kết luận; timeout, lỗi đăng nhập, lỗi ảnh không bị biến thành **Không xuất hiện**.
- **Resume:** Trỏ ô `Resume Excel` vào file kết quả trước đó để chạy lại job chưa hoàn tất. File input và thứ tự hai nền tảng cần phù hợp với checkpoint cũ.

### Chú ý

- AI User 01–10 là profile chuyên dụng của module Gemini/Grok, **không phải Chrome Default hoặc Chrome MB hiện có**. Đây là mô hình đã có trong bản v18.4 Selenium; giao diện được đồng bộ với GPT nhưng engine không tự gắn vào phiên Chrome khác đang chạy.
- Tool không dùng Chrome ẩn danh và không can thiệp vượt qua hạn chế đăng nhập/automation của các nền tảng.
- Test tự động được chạy offline bằng fake browser; **chưa xác thực live Gemini/Grok trong máy Windows thật**, nên thay đổi DOM hoặc chính sách nền tảng có thể cần điều chỉnh.


## Bổ sung 05/11/2026 — Thiết lập chạy Gemini/Grok giống GPT

Trong module **Gemini & Grok**, mở **Thiết lập chạy** và thiết lập:

- **Check / prompt:** 1–100 (mặc định 10), mỗi check gửi một câu hỏi độc lập, không ghi đè check cũ.
- **Tab / batch:** 1–10 (mặc định 10); user hiện tại chạy liên tục, chỉ đổi user khi có thông báo hết lượt.
- **Loại URL ImgBB:** Viewer (ibb.co) hoặc Direct image (mặc định). Không có API key vẫn chụp local.
- **Upload overview:** nếu bật, đăng ảnh tổng lên ImgBB, cần API key; ảnh tổng vẫn lưu local khi tắt. Một ảnh tổng gồm tối đa 20 screenshot để giới hạn RAM.
- **Khoanh đỏ ngày/giờ Windows:** mặc định bật; nếu tắt vẫn ghép taskbar thật nhưng không vẽ khung đỏ. Nếu taskbar không chụp được thì bỏ taskbar.

**Output:** `Tong_hop` mỗi prompt × check là một dòng, Gemini (E) và Grok (F) cạnh nhau, `Lần check` (U); `Results` chứa chi tiết mỗi lượt; `Overview` chứa ảnh tổng local và link ImgBB. Resume với file cũ cần chọn Check / prompt = 1.
