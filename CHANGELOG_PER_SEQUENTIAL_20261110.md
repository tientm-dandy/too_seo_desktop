# PER – sửa lỗi gửi prompt và xử lý tuần tự từng tab (10/11/2026)

## Lý do sửa

Ảnh người dùng cho thấy Perplexity có prompt nằm trong ô nhập nhưng **chưa được gửi**, đồng thời Chrome mở thêm một tab Perplexity không cần thiết. Luồng cũ dùng `box.send_keys(Keys.ENTER)` rồi đánh dấu `SUBMITTED` ngay mà không xác nhận hành động gửi. Scheduler cũ gửi prompt trên toàn bộ tab trước, sau đó lặp qua mọi tab 0,3 giây/lượt để theo dõi.

## Thay đổi

- `features/perplexity_checker/adapter.py`: nhập nội dung, tìm nút **Gửi/Send/Submit** đúng vùng composer và click trực tiếp; chỉ fallback Enter nếu giao diện không tìm thấy nút. Xác nhận đã gửi qua URL `/search/`, thông điệp người dùng, phản hồi mới hoặc trạng thái đang tạo câu trả lời. Nếu prompt còn nguyên tại trang chủ thì được phép click lại một lần; nếu không rõ đã gửi hay chưa thì **không gửi lại**. Thêm `SEND_NOT_CONFIRMED` và `SUBMISSION_UNCERTAIN`.
- `features/perplexity_checker/gemini_flow.py`: giữ lại tab đầu tiên của Chrome làm **tab số 1**, dọn tab khôi phục thừa; chạy **tuần tự** từng tab trong batch. Trình tự mỗi tab: vào trang chủ → xác minh đăng nhập → nhập prompt → bấm gửi/xác minh → đợi một tab hiện tại → nhận diện kết quả → chụp/ImgBB → ghi Excel → sang tab kế tiếp. Không scan qua tất cả tab, không gửi hàng loạt trước. Các tab phụ đóng khi kết thúc batch.
- Resume đọc URL hội thoại trực tiếp trên tab hiện có, không tạo tab tạm. Preserve URL/checkpoint khi gặp lỗi gửi; chỉ cho phép tự thử lại nếu chứng minh được chưa gửi.
- `features/perplexity_checker/page.py`: tooltip và trạng thái PER phản ánh xử lý tuần tự.
- Phần Gemini/Grok/GPT không thay đổi.

## Giới hạn và hành vi an toàn

- Vẫn phải polling **tab hiện tại** với khoảng nghỉ 0,7 giây để nhận biết câu trả lời đã hoàn tất. Không còn polling vòng tròn qua nhiều tab.
- Nếu Perplexity thay đổi DOM khiến không tìm thấy nút gửi/không xác nhận được, tool ghi lỗi thay vì đánh dấu sai "Đã gửi". `SEND_NOT_CONFIRMED` có thể chạy lại bằng Resume; `SUBMISSION_UNCERTAIN` không tự gửi lại để tránh trùng.
- Khi gặp CAPTCHA/hạn mức/truy cập bị chặn, tool dừng theo chính sách PER hiện có; không luân chuyển user để vượt giới hạn.
- Chưa kiểm chứng live trên tài khoản Perplexity của người dùng; selector có thể phải cập nhật nếu UI đổi. Không thể tạo Windows EXE trong môi trường kiểm tra hiện tại; dùng script build Windows có sẵn.

## Cách kiểm thử

Chạy từ thư mục source:

```bat
py -3.12 tools\verify_per_send_isolated.py
py -3.12 tools\verify_per_sequential_isolated.py
```

Hai script mô phỏng không yêu cầu Selenium/Chrome; kiểm thử thao tác gửi, trạng thái thất bại, tuần tự tab và dọn tab. Sau đó thử thật với 2 prompt, 1 lần/prompt và 2 tab/batch, xác minh mỗi prompt đã được gửi trước khi tạo tab tiếp theo, rồi mới tăng số tab.

Để build bản Windows, dùng `BUILD_WINDOWS_PORTABLE_ONEFILE.bat` hoặc script build đang sử dụng.
