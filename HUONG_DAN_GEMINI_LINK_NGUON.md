# Gemini: lấy link nguồn theo cơ chế ChatGPT — 15/11/2026

## Cách dùng

Trong module Gemini, mở **Website lấy link nguồn** và nhập mỗi ô một domain hoặc URL, ví dụ `mbbank.com.vn`. Tool nhận cả domain chính và subdomain, không nhận domain giả chỉ chứa tên giống nhau.

Để trống danh sách sẽ thu thập tất cả link HTTP(S) ngoài Gemini từ HTML, tương tự module ChatGPT. Muốn kết quả tập trung vào website cần theo dõi thì nhập domain.

## Thay đổi

- Dùng chung `collect_source_url_candidates` với module ChatGPT: đọc HTML toàn trang sau khi câu trả lời hoàn tất, gồm dữ liệu HTML/JSON/JavaScript đã mã hóa, shadow root mở và iframe cùng origin đọc được.
- Không phụ thuộc riêng thẻ `a[href]` trong câu trả lời và không còn giới hạn cũ 80 link.
- Dùng cùng quy tắc chuẩn hóa domain và URL của ChatGPT. Ưu tiên URL đích khi gặp redirect; bỏ tham số tracking/fragment, giữ query nội dung như `id`, `page`, loại trùng và bỏ URL điều hướng Gemini/tài khoản Google.
- Danh sách website được lưu riêng trong cấu hình Gemini, khóa khi đang chạy và truyền xuống worker.
- Link tiếp tục đi vào cột Link nguồn hiện có của bảng tiến độ/Excel. Không đổi schema Excel hoặc luồng Resume, gửi prompt, kiểm tra keyword, chụp ảnh, upload hay đổi user.
- Chỉ nhánh Gemini gọi bộ mới. Không sửa mã ChatGPT; PER tiếp tục dùng bộ lấy citation cũ.

Quét toàn HTML không đồng nghĩa mọi URL thu được đều là citation hiển thị trong câu trả lời: khi không lọc website, HTML có thể chứa URL ngoài của tài nguyên hoặc nội dung khác. Đây là phạm vi quét hiện có của ChatGPT mà Gemini dùng lại. Tool không mở URL, không gọi mạng để xác minh link và không bấm popup Sources.

Resume vẫn giữ các lượt đã hoàn thành theo quy tắc hiện có. Bộ lấy link mới áp dụng cho lượt chạy mới hoặc lượt được chạy lại; không tự sửa link của các lượt đã hoàn tất trong file cũ. Thay đổi danh sách website không tự ép các lượt đã hoàn tất chạy lại.

## Kiểm thử

- 9 kiểm thử mới đạt: URL ẩn/mã hóa, domain/subdomain/domain giả, redirect, tracking và trùng URL, bỏ điều hướng nội bộ, trên 80 URL, DOM lỗi, phân nhánh riêng Gemini/PER và truyền cấu hình từ giao diện.
- 35 kiểm thử hồi quy: 33 đạt, 2 bỏ qua theo điều kiện có sẵn; kiểm tra Gemini stalled/resume, quota failover, Excel grouped, PER parity và link nguồn cũ.
- Tổng cộng 42 kiểm thử đạt, 2 bỏ qua. Chưa kiểm thử với phiên Gemini đăng nhập thật.

EXE mới: `dist/ToolSEO/ToolSEO.exe`. Bộ cài mới: `release/ToolSEO_v18.4.6_Setup.exe`.

Hoàn tất EXE/Setup ngày 17/11/2026, kèm tính năng ảnh backup ChatGPT.
