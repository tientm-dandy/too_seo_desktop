# ToolSEO v18.4.6 — FAQ DOCX: batch 100 tài liệu / 1.000 ảnh, cache tự dọn

## 1. Tính năng trong bản này

- Tải ảnh **ibb.co/prnt.sc** qua tối đa `MAX_WORKERS` worker (mặc định 2) dùng `requests.Session` **riêng cho mỗi worker** và **tái sử dụng xuyên suốt tất cả DOCX**. Tránh tạo mới session/TCP connection mỗi ảnh; đóng toàn bộ kết nối khi job kết thúc.
- Các request tới cùng nhà cung cấp vẫn dùng chung `RequestGovernor`; có giãn cách tối thiểu và tuân thủ `Retry-After` nếu máy chủ trả HTTP 429/503. Không tự vượt CAPTCHA, không đổi IP/proxy, không xoay tài khoản.
- Cache `.faq_image_cache` đặt trong thư mục Output, mặc định tối đa **1024 MB**, loại bớt file cũ khi vượt ngưỡng. Cache xác thực dữ liệu ảnh, tránh ghi file hỏng.
- **Mới: tự xóa cache** sau khi **toàn bộ DOCX tạo thành công, không lỗi, không tạm dừng**, mặc định bật. Chỉ xóa các file `.img` / `.faq_*.tmp` do tool tạo, rồi xóa thư mục nếu trống. File `.docx`, `*_doc_result.xlsx`, input và các tệp không liên quan được giữ nguyên.
- Khi **Timeout, 429, CAPTCHA/403, mất kết nối hoặc nhấn Dừng**: giữ cache để Resume thay vì tải lại ảnh. Nếu có nhiều ảnh liên tiếp lỗi mạng/5xx sau retry, tạm dừng để hạn chế gửi hàng trăm yêu cầu thất bại.
- Resume theo `*_doc_result.xlsx`, kiểm tra nội dung đã thành công/đúng mẫu trước khi bỏ qua.

## 2. Thiết lập khuyến nghị cho ~100 DOCX / 1.000 ảnh

| Thiết lập trên giao diện | Khuyến nghị |
|---|---|
| Tải song song | 1–2 (bắt đầu 2, giảm xuống 1 nếu có lỗi) |
| Retry / ảnh | 2 |
| Retry vòng lỗi | 1 |
| Delay retry | 2–4 giây |
| Giãn mỗi request | 1–2 giây (tuân theo giới hạn nguồn ảnh) |
| Lưu cache ảnh | **Bật** |
| Giới hạn cache | **1024 MB**, điều chỉnh theo ổ đĩa |
| Tự xóa cache khi hoàn tất | **Bật** |
| Resume DOCX | **Bật** |

**Lưu ý tốc độ**: Mỗi ảnh thường cần ít nhất 2 HTTP GET (trang chia sẻ và ảnh thật), vì vậy 1.000 ảnh khác nhau thường tạo ít nhất 2.000 request. Với giãn 1 giây tới cùng nhà cung cấp, chỉ riêng thời gian giãn có thể xấp xỉ 33 phút; số thực tế còn tùy mạng, tốc độ máy chủ và thời gian dựng DOCX. Không có mức tốc độ bảo đảm hoặc hạn mức 1.000 ảnh công bố từ ibb.co/prnt.sc.

## 3. Quy tắc xóa cache

- 100/100 DOCX thành công: sau khi ghi Excel kết quả, đóng kết nối, xóa cache ảnh và in `ĐÃ DỌN CACHE`.
- Tạm dừng ở DOCX 22/100: **KHÔNG xóa cache**; giữ ảnh đã tải, những DOCX đã hoàn tất, Excel result. Lần kế tiếp dùng `Resume` để xử lý các job còn lại.
- Hoàn thành 99/100, còn 1 DOCX lỗi: **KHÔNG xóa cache** để có thể sửa dữ liệu và chạy tiếp. Chỉ sau khi 100% thành công mới tự xóa.
- Muốn giữ cache sau khi tạo đủ: bỏ chọn `Tự xóa cache ảnh sau khi tất cả DOCX hoàn thành`.
- Có thể xuất hiện các tệp log và Excel kết quả trong Output; đây **không phải cache ảnh**, không bị xóa.

## 4. CLI

```powershell
python app.py --faq-docx-worker "D:\\data\\input.xlsx" "D:\\data\\template.docx" "D:\\data\\output" --max-workers 2 --request-interval 1 --cache-max-mb 1024
```

Các tùy chọn:
- `--keep-image-cache` giữ cache ngay cả khi toàn bộ DOCX thành công.
- `--cache-max-mb 1024` giới hạn cache trên đĩa.
- `--no-image-cache` tắt hoàn toàn cache.
- `--no-resume` tạo lại các DOCX đã hoàn tất.

## 5. Kiểm thử đã chạy

- `python -m unittest tests.test_faq_image_reliability tests.test_faq_1000_images -q`: **12/12 đạt**.
- Bài thử chịu tải offline: **100 DOCX** (mỗi DOCX 10 ảnh, 1.000 ảnh riêng biệt), **2.000 request HTTP giả lập**, **không quá 2 session**, xuất đủ **100 DOCX**, lưu Excel đầy đủ, tự xóa cache sau thành công; chạy lại qua Resume **0 HTTP request**.
- Các bài test khác: stop, 429/Retry-After, 403/CAPTCHA, timeout liên tiếp, cache file hỏng, dọn cache không xóa file lạ, Resume khi tạm dừng, giữ đúng template.
- **Chưa kiểm chứng** mạng thực tế tới ibb.co/prnt.sc, tương thích EXE/Windows và chính sách giới hạn của các dịch vụ. Các tính năng này không thể bảo đảm máy chủ chấp nhận đủ 1.000 lần tải trong một lần chạy.
