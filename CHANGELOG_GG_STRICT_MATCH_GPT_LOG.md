# Tool SEO – Bản vá Gemini / Grok: bảng GPT + keyword chính xác

## Tính năng được chỉnh sửa

1. Bảng monitor Gemini/Grok chuyển sang 7 cột giống GPT: `Search | Prompt | Check | Trạng thái | Keyword | URL ảnh | Link nguồn`. Cột Check hiển thị Gemini hoặc Grok. Search là số dòng sự kiện trong bảng, Prompt là dòng gốc trong Excel. Ảnh ưu tiên URL ImgBB nếu đã upload; nếu chưa, dùng đường dẫn ảnh local. Nhấp đúp vào URL ảnh/link nguồn để mở. Mỗi (dòng Excel, AI) được cập nhật trên cùng một dòng khi nhận sự kiện mới. Chrome User, số lần xuất hiện, ảnh local, ImgBB, trạng thái ảnh và lỗi vẫn lưu trong sheet chi tiết `Results` và các cột tương ứng của `Tong_hop`.
2. Keyword matching **phân biệt chữ hoa/chữ thường**: `MB`, `mb`, `Mb` là 3 keyword khác nhau. Không tìm chuỗi con: `MB` không xuất hiện trong `combank`, `Techcombank`, `MBBank`, `MB123`, `xMB`, `MB_`. Ký tự ngăn cách như dấu cách, dấu câu, gạch nối được xem là biên từ; `MB` trong `MB-Bank` là một từ độc lập.
3. Kết quả đếm, trạng thái `Xuất hiện` / `Không xuất hiện` và khoanh đỏ ảnh đều sử dụng đúng một thuật toán DOM (`HIGHLIGHT_JS`). Keyword có nhiều từ hoặc đi qua nhiều thẻ inline vẫn được định vị. Unicode NFC giữ việc chuẩn hóa các chuỗi có dấu tương đương, **không** chuyển chữ hoa thành chữ thường.
4. Danh sách keyword nhập trong UI giữ các biến thể chữ hoa khác nhau (`MB` / `mb`) thay vì gộp như trước; vẫn loại trùng các biến thể Unicode NFC tương đương.

## Những phần giữ nguyên

- Chạy Gemini hết trước rồi đến Grok, 1–10 tab, luân phiên AI User, xác minh câu trả lời hoàn tất, chụp/ghép ảnh GPT style, zoom, ImgBB và checkpoint/Resume.
- Không chỉnh sửa engine của ChatGPT, Redirect 301, Slug URL Mapping hoặc FAQ DOCX.
- Giữ nguyên cấu trúc và số cột file Excel ở bản trước (không sửa định dạng checkpoint).

## Đã kiểm tra

- `python -m compileall` các source chính: đạt.
- `python -m unittest discover -s tests -p 'test_gg*.py'`: **58 tests, 45 passed, 13 skipped, 0 failures**, bao gồm 9 tests tập trung kiểm tra keyword/UI/Excel. Các bài bị skip cần Selenium/Chrome và các fixture live trên Windows.
- Các bài đối chiếu JS/Python chạy trong Node.js với DOM mô phỏng: case-sensitive, Unicode boundary, NFC/NFD, HTML inline, và không khớp tên ngân hàng khác.
- Chưa kiểm thử live Gemini/Grok đăng nhập bằng Chrome Windows hay giao diện PySide6 trên máy Windows trong môi trường hiện tại.

## Lưu ý với dữ liệu đã xuất

Các kết quả đã lưu bằng bản cũ **không tự thay đổi**. Nếu file checkpoint cũ có các trường hợp nhận diện sai, hãy tạo lượt chạy mới với bản vá này thay vì chỉ Resume (Resume giữ kết quả đã xác minh trước đó).
