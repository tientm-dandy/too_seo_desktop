# PER – file Excel 6 cột và nút Gửi tự động (10/11/2026)

## Bảng đầu ra

Đã đọc được tab PER từ tài liệu Google Sheets được người dùng cung cấp (`gid=289003005`).

Mỗi file Excel đầu ra (`Perplexity_*.xlsx`) **chỉ có một sheet `PER` với đúng 6 cột**:

1. STT
2. Prompt
3. PER - URL ảnh
4. PER - Trạng thái lần check
5. PER - Link nguồn
6. PER - Từ khóa bắt được

Mỗi prompt một hàng; nhiều lượt check được đánh số 1., 2., ... trong một ô, giữ nguyên số thứ tự theo `check_index`. Lỗi/timeout vẫn được lưu rõ trạng thái, không giả kết quả “Không xuất hiện”.

Dữ liệu nội bộ `Results`, `Tong_hop`, `Overview`, `BANK_DETAIL`, `_PER_CONFIG` được giữ **trong checkpoint riêng** tại `Perplexity_<timestamp>_Images/PER_checkpoint.xlsx`, không nằm trong file báo cáo 6 cột. Ảnh lưu cùng thư mục `_Images`. Resume từ file Excel 6 cột và tự tìm checkpoint đúng tên; nếu Resume file full workbook PER của bản hotfix trước, tool tự sao chép checkpoint cũ sang thư mục `_Images` và đổi report về 6 cột. Không gửi lại lượt `SUBMISSION_UNCERTAIN` nếu chưa được xác minh là chưa gửi.

File báo cáo được xuất tự động ngay khi khởi chạy, sau mỗi kết quả và ở cuối lượt chạy, dùng ghi tạm rồi thay thế để hạn chế file hỏng khi bị dừng. Trường văn bản luôn được lưu kiểu chuỗi, không chạy công thức từ prompt/URL.

## Tự động tìm và bấm Gửi

- PER dùng JS tìm nút gửi khả dụng và nằm **trong phạm vi composer** (dựa trên nhãn Send/Submit/Gửi, `type=submit`, icon mũi tên lên và vị trí gần ô nhập). Selenium `button.click()` tự động thao tác; khi element bị tái tạo React có thể tìm lại và sử dụng JS click.
- Nếu nút chưa sẵn sàng, tool tự dò lại trong thời gian giới hạn. **Không dùng `Keys.ENTER` fallback** vì dễ chỉ xuống dòng mà không gửi.
- Sau click phải có tín hiệu gửi thật (URL `/search/`, user message, answer mới hoặc generating), không đánh dấu `SUBMITTED` khi chỉ nhập được chữ vào ô.
- Không tìm thấy nút sẽ ghi `SEND_BUTTON_NOT_FOUND` và `NOT_SENT` để Resume có thể thử lại. Nếu đã click nhưng không rõ trạng thái thì dừng ở `SUBMISSION_UNCERTAIN`, không tự resend để tránh lặp.
- Chỉ xử lý lần lượt các tab; không vòng quét tab khác. Tái sử dụng tab Chrome khởi động.

## Kiểm thử mô phỏng

Chạy `py -3.12 tools\verify_per_send_isolated.py`, `py -3.12 tools\verify_per_sequential_isolated.py` và `py -3.12 tools\verify_per_report_isolated.py`.

Bộ test gồm trường hợp nút Gửi hoạt động, nút có nhưng không thực sự gửi, nút bị thiếu (không dùng Enter), xác minh trạng thái gửi, 3 tab xử lý tuần tự, xuất báo cáo 6 cột, số thứ tự hai lần check, checkpoint riêng và Resume.

## Giới hạn

Chưa kiểm thử end-to-end trên phiên Perplexity thật của người dùng; selector DOM có thể cần cập nhật nếu Perplexity đổi cấu trúc. Chưa tạo EXE trên Windows trong môi trường này. Đây là source có sẵn script build Windows.
