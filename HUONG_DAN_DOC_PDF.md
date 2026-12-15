# ToolSEO v18.4.6 — Module DOC / DOCX → PDF

Đây là module mới được tích hợp từ script `to_pdf.py` người dùng cung cấp. Những module cũ vẫn có trong ứng dụng.

## Yêu cầu

- **Windows 10/11 x64**.
- Máy **đã cài Microsoft Word bản desktop** và Word hoạt động bình thường, có bản quyền phù hợp. Microsoft Word không được đóng gói theo ứng dụng.
- Python 3.12 (khuyến nghị) nếu chạy mã nguồn. `pywin32` được thêm vào `requirements_win.txt`; build EXE bằng `BUILD_WINDOWS_APP.bat` để đóng gói thư viện này.

## Cách sử dụng

1. Chạy ToolSEO và chọn **DOC / DOCX → PDF** ở thanh bên.
2. Chọn **Thư mục Word** (các file `.doc` / `.docx`).
3. Chọn **Thư mục PDF** (nếu để mặc định sẽ là thư mục bên cạnh nguồn, tên `<tên thư mục>_PDF_OUTPUT`).
4. Chọn **Quét cả thư mục con** nếu có thư mục lồng nhau.
5. Chọn **Ghi đè PDF nếu đã tồn tại** nếu muốn chuyển lại PDF cùng tên; để tắt sẽ bỏ qua PDF đã tồn tại.
6. Nhấn **Bắt đầu chuyển PDF**. Theo dõi tiến độ và thông báo theo từng file trong giao diện.
7. Chọn **Mở thư mục PDF** để lấy kết quả.

## Cơ chế

- Tài liệu Word được mở chỉ đọc; không chỉnh sửa DOC / DOCX nguồn.
- Mỗi file được xuất ra PDF tạm, rồi chuyển sang tên đích sau khi tạo thành công. Nếu xuất thất bại thì file đích cũ được giữ nguyên.
- Giữ nguyên cấu trúc thư mục con. Ví dụ `Word/ThuMucA/test.docx` → `PDF/ThuMucA/test.pdf`.
- Nếu cùng thư mục có `test.doc` và `test.docx`, kết quả sẽ là `test_doc.pdf` và `test_docx.pdf` để tránh trùng.
- Các file Word tạm bắt đầu bằng `~$` được bỏ qua.
- Nếu file lỗi, module ghi lỗi và tiếp tục các file còn lại; hiển thị tổng số Thành công / Bỏ qua / Lỗi.
- Nút **Dừng sau file hiện tại** không ngắt Word khi đang xuất một file, mà dừng trước file kế tiếp; những file đã hoàn thành được giữ lại.
- Khi đóng ToolSEO lúc module đang chạy, ứng dụng hỏi xác nhận và chờ worker dừng an toàn. Không nên buộc kết thúc ứng dụng bằng Task Manager khi Word đang xuất.

## Xử lý lỗi thường gặp

- `No module named win32com` hoặc `pythoncom`: chạy `pip install -r requirements_win.txt` trong môi trường Python của tool, rồi build lại EXE.
- `Invalid class string`, `Word.Application` hoặc `server execution failed`: kiểm tra Microsoft Word đã cài và kích hoạt; thử mở Word thủ công một lần, xử lý cửa sổ yêu cầu đăng nhập/kích hoạt.
- Lỗi file có password, file hỏng hoặc Word Protected View: xem nhật ký của file đó; file nguồn được giữ nguyên.
- EXE chỉ được đóng gói trên Windows. Bộ mã nguồn này có các bài kiểm thử giả lập COM chạy offline, nhưng không thể khẳng định chuyển đổi Word thực tế nếu chưa chạy trên máy Windows có Office.

## CLI độc lập (cũng dùng được để kiểm tra module)

```powershell
.\.venv_win\Scripts\python.exe -m features.doc_pdf_converter.engine --input "D:\\tool_seo\\pdf\\input" --output "D:\\tool_seo\\pdf\\PDF_OUTPUT" --recursive
```

Muốn ghi đè PDF cũ: thêm `--overwrite`.

## Kiểm thử

```powershell
.\.venv_win\Scripts\python.exe -m unittest discover -s tests -p "test_doc_pdf_converter.py" -v
```
