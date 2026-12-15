# Tải ảnh Lightshot từ Excel ChatGPT — 18/11/2026

Mở module **Tải ảnh Lightshot** ở thanh bên.

1. Chọn Excel đầu ra của module ChatGPT (.xlsx hoặc .xlsm).
2. Chọn thư mục lưu ảnh.
3. Chọn **Sheet**, **Cột prompt**, **Cột link ảnh**. Mỗi cột hiển thị chữ A/B/C kèm tiêu đề. Tool gợi ý theo tên cột, có thể đổi tùy ý.
4. Chọn **Đọc từ dòng**: mặc định 2 nếu dòng 1 là tiêu đề; chọn 1 nếu không có tiêu đề.
5. Bấm **Bắt đầu tải ảnh**. Tool chỉ đọc link ở cột đã chọn.
6. Bấm **Mở thư mục ảnh** để xem kết quả. Có thể chọn **Dừng sau ảnh hiện tại**.

Hỗ trợ trang Lightshot (prnt.sc/prntscr), ImgBB và URL ảnh trực tiếp. Không cần checkpoint Resume hoặc tên tiêu đề cố định: chọn đúng cột prompt và cột link ảnh. Tool nhớ lựa chọn cuối cho cùng file Excel. Link có đánh số nhiều dòng trong cùng ô, hyperlink và công thức HYPERLINK đều được đọc; công thức không được thực thi.

Mỗi lượt tải mới tạo thư mục `Anh_ChatGPT_<thời gian>`, bên trong:

```
001_Tên prompt A/
    Tên prompt A_001_001.png
    Tên prompt A_002_002.jpg
002_Tên prompt B/
    Tên prompt B_001_001.png
ket_qua_tai_anh.csv
```

Tên thư mục gồm số dòng prompt và tên prompt. Tên ảnh gồm tên prompt, số check, thứ tự link trong ô. Giữ tiếng Việt; tên quá dài được rút gọn, ký tự không hợp lệ trên Windows được thay bằng dấu gạch dưới. Số dòng và thứ tự giúp tránh trùng kể cả hai prompt giống nhau. Đuôi file theo định dạng ảnh thật. Nút Bắt đầu tải ảnh tạo thư mục mới; Resume và tải lại lỗi dùng lại thư mục đã chọn, giữ ảnh thành công.

CSV lưu prompt, số check, link, đường dẫn file và lỗi. Link hỏng được ghi lỗi và chuyển link tiếp theo; HTTP 403/429 dừng đợt tải để tránh tiếp tục gửi yêu cầu khi bị chặn/giới hạn. Chỉ lưu dữ liệu đã kiểm tra là ảnh; không lưu trang lỗi HTML thành PNG. Giới hạn mỗi ảnh/trang là 25 MB.

Prompt không có URL trực tuyến được báo trong CSV; ảnh backup cục bộ vốn có không được tải lại từ Internet. File Excel gốc không bị sửa. Tab chưa xử lý sau khi dừng được thể hiện bằng số mục còn lại trên giao diện.

Kiểm thử dùng dữ liệu mô phỏng; chưa xác minh tải hàng loạt từ bộ link thực tế của người dùng.

## Ví dụ file Untitled spreadsheet.xlsx

Chọn Sheet1, cột prompt A — Câu hỏi, cột link ảnh B — ChatGPT, đọc từ dòng 2. Đã kiểm tra đọc được 200 prompt và 1.816 URL ảnh; 4 prompt không có URL. Chưa tải các link thực tế trong file này.

Kiểm thử bản chọn cột: 18 bài đạt, 11 kiểm tra module đóng gói đạt và thử tải ảnh bằng EXE với máy chủ cục bộ đạt. File Excel người dùng không bị sửa.


## Resume và tải lại riêng ảnh lỗi

Trong mục **Tiếp tục lượt tải / tải lại ảnh lỗi**, chọn đúng thư mục `Anh_ChatGPT_...` của lượt trước:

- **Resume: tiếp tục ảnh còn thiếu / lỗi**: tải các mục chưa xử lý, các link lỗi và ảnh đã tải nhưng bị xóa/hỏng.
- **Chỉ tải lại ảnh lỗi**: chỉ thử lại mục đã có trạng thái Lỗi, gồm ảnh thiếu/hỏng được phát hiện khi kiểm tra; không xử lý mục Chờ tải.

Cả hai nút đều giữ ảnh thành công còn nguyên vẹn, cập nhật cùng thư mục, không tạo bản tải trùng. Mỗi ảnh tải lại vẫn áp dụng retry kết nối/timeout/5xx tối đa 3 lần. Không tự lặp vô hạn: muốn thử thêm đợt, bấm nút tải lại lỗi. HTTP 403/429 vẫn dừng đợt; có thể tiếp tục sau khi dịch vụ cho phép.

Lượt tải mới lưu `resume_download.json` tự động trước/sau từng ảnh và cập nhật CSV kết quả. Checkpoint giữ danh sách link, prompt, cột gốc, trạng thái, đường dẫn ảnh tương đối, SHA-256 và lịch sử các lần thử. Có thể chuyển nguyên thư mục sang vị trí khác và Resume mà không cần Excel gốc. Không xóa checkpoint hoặc tách các thư mục ảnh ra khỏi thư mục lượt tải. Một thư mục chỉ cho một tiến trình tải chạy đồng thời.

**Lượt tải bằng bản cũ chưa có checkpoint:** chọn lại Excel, sheet, cột prompt, cột link ảnh và dòng bắt đầu giống lượt cũ. Sau đó chọn thư mục chứa `ket_qua_tai_anh.csv`, bấm Resume hoặc tải lại lỗi. Tool đối chiếu CSV với Excel trước khi nhập tiến độ; không khớp sẽ báo lỗi. Ảnh cũ hợp lệ được giữ. CSV cũ không đủ để khôi phục những mục chưa được ghi, vì vậy cần Excel gốc.

Ảnh hỏng/thiếu được tải lại. Ảnh mới vừa ghi xong trước khi chương trình bị ngắt được xác minh và nhận lại từ checkpoint, tránh tải lần nữa. Lịch sử lỗi cũ vẫn nằm trong checkpoint sau khi retry thành công; CSV thể hiện trạng thái mới nhất.

Kiểm thử: 29 bài đạt; 11 kiểm tra bản đóng gói đạt. EXE đã thử tải mới → gặp link lỗi → tải lại riêng link lỗi → Resume bỏ qua toàn bộ ảnh thành công bằng máy chủ cục bộ. Chưa chạy hàng loạt trên link thực tế của người dùng.


## Tách không có link và lỗi tải — 25/11/2026

Thanh kết quả hiển thị **Đã tải · Không có link · Lỗi tải · Còn**.

- **Không có link**: ô Excel không có URL ảnh có thể đọc. Không gửi yêu cầu tải, không tính là lỗi mạng và không tính vào số mục đang chờ.
- **Lỗi tải**: có URL nhưng tải thất bại, ví dụ 404, timeout, bị chặn/giới hạn, dữ liệu không phải ảnh hoặc lỗi ghi file.
- Log có ba tab **Tất cả**, **Không có link**, **Lỗi tải**, cho biết prompt, dòng Excel, URL và nguyên nhân. Khi kết thúc, hai tab phân loại phản ánh trạng thái hiện tại trong checkpoint.
- CSV và checkpoint dùng trạng thái riêng **Không có link**. Resume checkpoint/CSV cũ sẽ tự phân loại lại các mục từng ghi Lỗi nhưng URL rỗng. Nút tải lại lỗi không thử những mục không có link. Nếu bổ sung URL vào Excel, chạy lượt tải mới từ file đã sửa.

Ảnh minh họa giao diện trong `verification/lightshot_categories_ui.png` dùng số liệu mô phỏng. Kiểm thử bản này: 47 đạt, 2 bỏ qua, 10 kiểm tra module đóng gói đạt và kiểm tra EXE với máy chủ cục bộ đạt.
