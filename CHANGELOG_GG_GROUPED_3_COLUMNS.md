# Gemini & Grok – Excel theo mẫu 3 cột cho mỗi nền tảng

- Sheet `Tong_hop` có 1 dòng cho mỗi prompt (không phải một dòng cho mỗi lượt check).
- Hai cột chung: `STT`, `Prompt`.
- Gemini: `URL ảnh`, `Trạng thái lần check`, `Link nguồn (theo 2 website)`.
- Grok: `URL ảnh`, `Trạng thái lần check`, `Link nguồn (theo 2 website)`.
- Mỗi ô liệt kê các lượt chạy theo thứ tự `1. ...`, `2. ...` và ngắt dòng.
- Link ảnh dùng URL ImgBB nếu có; nếu chưa upload thì hiển thị đường dẫn ảnh local hoặc `Không có ảnh`.
- Link nguồn dùng những URL trích xuất thực tế cho từng lượt, hoặc `Không có link`.
- Các lượt chưa chạy không giả lập kết quả.
- Sheet `Results` vẫn giữ dữ liệu chi tiết cho từng lần check để Resume; sheet `Tong_hop` được xây dựng lại từ `Results` khi Resume (tương thích định dạng tổng hợp cũ).
- Không thay đổi engine thu thập Gemini, Grok, chuyển Chrome User theo giới hạn hoặc tính keyword.

Kiểm thử được thực hiện với workbook giả lập và Resume; chưa kiểm thử thực tế các tài khoản Gemini/Grok trên Windows.
