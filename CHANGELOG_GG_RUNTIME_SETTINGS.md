# ToolSEO Windows v18.4.1 — Gemini/Grok Runtime Settings (05/11/2026)

## Phạm vi

Chỉ thay đổi `features/gemini_grok_checker/` và tài liệu/test liên quan. Bốn module cũ và luồng chuyển AI User khi hết lượt vẫn được giữ nguyên.

## Chức năng mới

1. Giao diện **Thiết lập chạy** dạng mở/đóng như GPT: `Check / prompt` (1–100, UI mặc định 10), `Tab / batch` (1–10), `Loại URL ImgBB` (Viewer / Direct), `Upload overview`, `Khoanh đỏ ngày/giờ Windows`. Cấu hình được lưu, khóa khi chạy và truyền thực tế xuống worker.
2. Mỗi check là lượt gửi prompt riêng biệt; ID và checkpoint theo `(dòng Excel, nền tảng, lần check)`. Giữ Gemini chạy hết trước Grok; profile đầu chạy qua nhiều batch, chỉ chuyển profile khi có xác nhận giới hạn.
3. Excel `Results`: giữ 20 cột cũ, thêm cột U `Lần check`. `Tong_hop`: 1 dòng cho mỗi `(prompt, check)`, cột E Gemini và cột F Grok; cột U phân biệt check. Hỗ trợ resume từ file 20 cột/1 check cũ với `Check / prompt = 1`; từ chối resume nếu danh sách job/check không khớp.
4. ImgBB: lưu URL direct (`data.url`) hoặc viewer (`data.url_viewer`) tùy UI, không thay loại URL khi không có key. Ảnh local luôn được lưu.
5. Tạo ảnh tổng local từ ảnh thật đã xác minh, theo provider và tối đa 20 ảnh/tệp. `Upload overview` bật => upload ImgBB nếu có key; không có key không tự nhận là đã upload. Sheet `Overview` lưu URL local/online và lỗi upload.
6. Capture GPT-style: checkbox ngày/giờ chỉ kiểm soát khung đỏ trên taskbar Windows thật; tắt không xóa taskbar. Không giả lập taskbar hoặc thời gian. Nếu Win32 không khả dụng thì fallback viewport, có marker trong Excel.
7. Live result table vẫn 7 cột như GPT; `Check` hiển thị `Gemini #1`, `Grok #1`, v.v.

## Kiểm thử và giới hạn

- Kiểm thử offline với Excel thực, ImgBB HTTP giả lập, Pillow, Chromium/Windows pixels giả lập: check nhiều lần, resume, summary 2 cột, quota failover, overview nhiều trang, lựa chọn URL và clock box.
- `python -m unittest discover -s tests -p '*.py'` chạy offline; kết quả báo cáo tại `verification/test-results-runtime.json`.
- Chưa nghiệm thu thực tế Chrome/Win32/PySide6/Gemini/Grok bằng tài khoản người dùng trên Windows. Không thay đổi hoặc vượt cơ chế hạn mức của nhà cung cấp.

## Cài đặt

Giải nén source rồi chạy `BUILD_WINDOWS_APP.bat` trên Windows x64. Bản ZIP chứa nguồn, không chứa EXE đã build hay dữ liệu đăng nhập.
