# ToolSEO v18.4.6 — Sửa lỗi tải ảnh FAQ DOCX Generator

## Vấn đề từ phiên bản cũ

Trong `features/faq_docx_generator/engine.py`, mỗi ảnh ibb.co/prnt.sc cần tải HTML trang chia sẻ để lấy URL trực tiếp, rồi tải file ảnh. Mỗi DOCX 10 ảnh thường tương đương tối thiểu khoảng 20 HTTP request (chưa tính redirect và retry). Với 5 worker và nhiều lớp retry (HTTPAdapter + retry ảnh + retry vòng), sau khoảng 22 DOCX có thể đã phát sinh hàng trăm request; tốc độ cao có thể góp phần gây HTTP 429, timeout hoặc trang xác minh. Không có chứng cứ cho một ngưỡng chính xác 22 DOCX của dịch vụ. Cũng có thể do URL ảnh hết hạn, chất lượng mạng hoặc dịch vụ thay đổi.

## Những thay đổi trong bản này

1. **Điều tiết tốc độ theo nhà cung cấp**: tất cả worker chia sẻ một bộ giới hạn số request, bao gồm cả trang ibb.co và CDN i.ibb.co. Mặc định khoảng cách tối thiểu 1 giây giữa các request đến cùng nhà cung cấp. Với prnt.sc, Lightshot CDN dùng chung nhóm.
2. **Tôn trọng HTTP 429 và Retry-After**: nếu máy chủ yêu cầu chờ, toàn bộ worker áp dụng cooldown chung. Nếu phải chờ quá 90 giây hoặc bị giới hạn lặp lại, job được tạm dừng an toàn thay vì gửi thêm request. Không có proxy/đổi IP/vượt CAPTCHA.
3. **Giảm retry trùng lặp**: bỏ retry ngầm trong HTTPAdapter (0 lần), mặc định 2 lần/ảnh và 1 vòng ảnh lỗi, retry có kiểm soát. Tái sử dụng URL ảnh trực tiếp ở các lần retry trong cùng một lượt.
4. **Cache ảnh hợp lệ trên đĩa**: thư mục `OUTPUT/.faq_image_cache`; mỗi URL chia sẻ chỉ cần tải thành công một lần trong 30 ngày. Cache được xác thực bằng Pillow; file cache hỏng tự bỏ và tải lại. Cache chỉ lưu ảnh tải thành công và không sửa file DOCX gốc.
5. **Resume DOCX**: nếu có file Excel `_doc_result.xlsx` của lần chạy trước, tool kiểm tra title, link, file DOCX tồn tại/đúng dạng ZIP và template không mới hơn trước khi bỏ qua job thành công. Lưu đường dẫn output đã có, không tạo `_1` cho kết quả đã hoàn tất.
6. **Dừng từ UI an toàn**: nút Dừng tạo marker; engine dừng tải mới, lưu Excel kết quả rồi thoát. Với rate-limit, trả mã 3 và sự kiện `paused` để báo trạng thái. Nếu ứng dụng bị tắt cưỡng bức thì không thể bảo đảm dừng an toàn.
7. **Ghi kết quả an toàn**: File DOCX và Excel kết quả được ghi qua file tạm cùng ổ đĩa, sau đó thay bằng thao tác atomic để hạn chế tệp dở dang.
8. **Phân biệt 403/CAPTCHA và 429/5xx**: không tiếp tục gửi retry vô ích khi URL bị từ chối truy cập hoặc yêu cầu xác minh.

## Thiết lập giao diện khuyến nghị

- **Tải song song**: 1 hoặc 2. Với nhà cung cấp hay giới hạn, bắt đầu bằng 1.
- **Retry/ảnh**: 2.
- **Retry vòng lỗi**: 1.
- **Delay retry**: 2–4 giây.
- **Giãn mỗi request**: 1–2 giây. Nếu gặp rate-limit tiếp, tăng giãn và chỉ tiếp tục khi nguồn ảnh cho phép.
- **Lưu cache ảnh**: Bật.
- **Resume DOCX**: Bật.

**Quan trọng nếu đã chạy tới DOCX thứ 22:** giữ nguyên file Excel input, file kết quả `*_doc_result.xlsx`, đường dẫn output và file template. Nếu `*_doc_result.xlsx` không còn, hệ thống không thể xác minh an toàn các DOCX cũ từ tên file đơn thuần. Giữ lại ảnh đã tải/các DOCX cũ; không cần xóa kết quả. Không để Excel kết quả đang mở trong Microsoft Excel khi chạy để tránh lỗi file lock.

## CLI

```powershell
python app.py --faq-docx-worker "D:\\data\\input.xlsx" "D:\\data\\template.docx" "D:\\data\\output" --max-workers 2 --per-image-retry 2 --failed-round-retry 1 --retry-delay 2 --request-interval 1
```

Tham số bổ sung: `--max-rate-limit-wait 90`, `--no-image-cache`, `--no-resume`, `--stop-file <duong_dan>`.

## Khi gặp lỗi

- `CACHE HIT`: sử dụng ảnh tải trước đó; không phát sinh HTTP mới cho ảnh này.
- `RATE_LIMIT` / `TẠM DỪNG`: dịch vụ đang hạn chế truy cập. Đọc `Retry-After` nếu có; đợi dịch vụ cho phép rồi chạy lại. Tool giữ DOCX trước đó và cache thành công.
- `ACCESS_DENIED` / `CAPTCHA`: cần xác minh truy cập hợp lệ theo hướng dẫn nhà cung cấp, không cố tự động vượt hạn chế.
- `HTTP 404`: link ảnh không tồn tại hoặc bị xóa. Cần thay link trong Excel.
- `Timeout`: có thể do mạng hoặc dịch vụ ảnh chậm; thử 1 worker, timeout chỉ là dấu hiệu kỹ thuật, không tự đồng nghĩa với rate-limit.

## Kiểm thử và giới hạn xác minh

- 8 bài test mới chạy đạt trong môi trường Linux: cache, retry-after, pacing, stop marker, ghi/đọc ảnh, tạo DOCX bằng template thật (network giả lập), Resume và HTTP 429 tạm dừng rồi tiếp tục.
- **Chưa thử với ibb.co/prnt.sc thật**, chưa chạy UI PySide6 hoặc build Windows EXE tại môi trường này. Không cam kết sẽ không còn giới hạn do phía dịch vụ chủ động áp dụng.
- Nếu người dùng có ảnh gốc trên ổ đĩa, bước cải thiện tiếp theo là hỗ trợ ảnh local/offline, giảm phụ thuộc bên thứ ba.
