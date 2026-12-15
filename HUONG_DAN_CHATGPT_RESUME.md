# ChatGPT — Resume Excel như Gemini (13/11/2026)

## Cách dùng

1. Chọn **Excel prompt**, keyword, website, số lần check và các Chrome user như lượt chạy gốc.
2. Tại **Resume Excel**, bấm **Chọn…** rồi chọn file Excel kết quả ChatGPT cần chạy tiếp.
3. Bấm **Bắt đầu**. Chọn file không tự khởi chạy.
4. Muốn chạy mới: xóa đường dẫn ở **Resume Excel**, rồi bấm **Bắt đầu**.

Giao diện có đúng hàng Resume Excel, ô đường dẫn, nút Chọn… và ghi chú như module Gemini. Không còn nút Resume chọn thư mục riêng. Đường dẫn được nhớ trong cấu hình của module ChatGPT; các ô cấu hình bị khóa khi đang chạy.

## Hành vi

- Lượt lỗi/chưa hoàn tất được gửi prompt mới; không mở lại chat cũ.
- Giữ lượt có trạng thái Xuất hiện/Không xuất hiện, không có lỗi và có URL ảnh hợp lệ về cấu trúc hoặc ảnh cục bộ đọc được.
- Không gửi yêu cầu mạng để kiểm tra ảnh trên Lightshot còn tồn tại hay không.
- Giữ nguyên thứ tự Prompt/Check, thay đúng kết quả cần chạy lại, ghi tiếp vào đúng Excel đã chọn.
- Nếu prompt, keyword, website hoặc số lần check không khớp checkpoint, từ chối Resume để tránh trộn dữ liệu.
- Tiếp tục áp dụng cơ chế đổi user khi limit đã sửa trước đó.

## Dữ liệu checkpoint

Excel tạo từ bản này chứa checkpoint trong sheet ẩn `_ChatGPT_Resume`. Có thể chép riêng hoặc đổi tên Excel rồi Resume, không bắt buộc mang theo JSON. Giữ thư mục ảnh nếu lượt đã hoàn tất chỉ có ảnh cục bộ.

Excel từ bản Resume trước được hỗ trợ nếu còn `resume.json` đúng tên Excel trong cùng thư mục. Sau khi chạy tiếp, Excel được bổ sung checkpoint bên trong. Excel rất cũ không có checkpoint và không có JSON đi kèm sẽ được báo không thể Resume; không suy đoán tiến độ từ các ô báo cáo.

Các ô báo cáo hiển thị được dựng từ checkpoint. Việc sửa thủ công các ô báo cáo không thay đổi trạng thái checkpoint. JSON vẫn được giữ làm bản ghi tiến độ dự phòng; giao diện dùng Excel được chọn làm nguồn Resume.

Excel được ghi bằng file tạm rồi thay thế, để lỗi ghi không làm mất bản Excel đã lưu trước đó. Nếu đang mở Excel trong ứng dụng khác gây khóa file, hãy đóng file đó trước khi chạy.

## Kiểm chứng

29 bài kiểm thử đạt, gồm 17 bài Resume/giao diện và 12 bài limit/đổi user. Đã kiểm tra Excel chép riêng/đổi tên, checkpoint Unicode dài, tương thích JSON cũ, sai cấu hình, lỗi ghi Excel, dừng giữa batch, không trùng Prompt/Check và tham số file truyền từ giao diện.

Đã render và kiểm tra giao diện Resume Excel. EXE được build lại từ source trong thư mục tool, kiểm tra worker --chatgpt-worker --help rồi cập nhật tại `dist/ToolSEO/ToolSEO.exe`. Source và EXE cũ được sao lưu trước khi thay.

Chưa chạy end-to-end với tài khoản ChatGPT thật.
