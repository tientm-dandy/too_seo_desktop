# PATCH: Giữ AI User đến khi xác nhận hết lượt (05/11/2026)

## Luồng mới

1. Tick AI User theo thứ tự ưu tiên, ví dụ `01, 02, 05`.
2. Bắt đầu Gemini trên **AI User 01**. Mọi batch liên tiếp vẫn dùng user này; không luân phiên tự động theo batch.
3. Khi giao diện Gemini hiển thị thông báo quota/message limit rõ ràng, giữ kết quả đã xác minh, thu nốt các prompt đã gửi, lưu từng dòng Excel, và chuyển **chỉ những prompt chưa gửi hoặc bị từ chối hết lượt** sang **AI User 02**. Sau đó tới AI User 05 nếu cần.
4. Sau khi hoàn thành Gemini, Grok bắt đầu từ AI User 01 và áp dụng tương tự (giới hạn riêng theo nền tảng).
5. Nếu mọi user đều bị giới hạn, dừng và lưu Excel để Resume. Không tự coi hết lượt là `Không xuất hiện`.
6. **Không** chuyển user khi gặp `Timeout`, lỗi mạng, lỗi DOM, lỗi ảnh, hoặc đăng nhập. Trường hợp gửi chưa xác minh tuyệt đối không gửi lại prompt tự động để tránh trùng.

## File sửa

- `features/gemini_grok_checker/engine.py`: trình lập lịch quota-based, xử lý batch an toàn, dùng lại một Selenium Chrome User qua nhiều batch, Resume ảnh đúng user gốc.
- `features/gemini_grok_checker/dom_scripts.py`: phát hiện thông báo hết lượt chỉ ở UI cảnh báo/thông báo, tránh đoạn trả lời AI trích dẫn chữ "usage limit".
- `features/gemini_grok_checker/quota_detection.py`: nhận dạng thông báo hạn mức Anh/Việt; không coi lỗi mạng là hạn mức.
- `features/gemini_grok_checker/page.py`: chỉnh giải thích chọn user, sự kiện chuyển user, trạng thái dừng do hết lượt.
- `app.py`: mô tả đúng cơ chế mới. Không thay đổi 4 engine module cũ.
- `tests/test_gg_quota_failover.py`, `tests/test_gg_quota_browser.py`: kiểm thử scheduler và DOM cảnh báo thực bằng Chromium fixture.

## Giới hạn kiểm thử

Chỉ có thể kiểm thử lập lịch mô phỏng và DOM Chromium trong môi trường này. Chưa xác minh trực tiếp UI quota hiện hành của tài khoản Gemini/Grok hoặc môi trường Windows/Selenium thật; các giao diện của nhà cung cấp có thể thay đổi. Khi không xác định được quota rõ ràng, tool **không** chuyển user để tránh xử lý sai dữ liệu.
