# Rà soát đổi Chrome user khi ChatGPT bị limit — 13/11/2026

Đã sửa trực tiếp source của module ChatGPT và đóng gói lại EXE.

## Cơ chế đã kiểm tra

- Chạy theo đúng thứ tự user đã chọn, không tự đổi thứ tự profile.
- Khi xác nhận limit, đóng phiên hiện tại và chuyển sang user tiếp theo. Không gửi lại trên user đã limit trong cùng vòng chạy.
- Gửi lại đúng Prompt/Check đang bị gián đoạn. Nếu limit lúc mở batch, xử lý lại phần chưa có kết quả; nếu limit giữa batch, giữ các check đã ghi và đưa phần còn lại vào batch mới.
- User chưa đăng nhập được bỏ qua; user không khởi động được có số lần thử giới hạn rồi chuyển tiếp.
- Khi hết danh sách, dừng và giữ checkpoint để Resume; không tự quay vòng lại user đầu tiên. Resume là phiên chạy mới và bắt đầu từ thứ tự user được chọn lúc Resume.

## Lỗi đã sửa

1. Bộ phát hiện cũ đọc toàn bộ body, có thể nhận nhầm từ “message limit”, “rate limit”, “hãy thử lại sau” trong prompt/câu trả lời là tài khoản bị limit. Bộ mới loại nội dung hội thoại, ô nhập, lịch sử/sidebar và phần ẩn; chỉ xét giao diện dịch vụ trên domain ChatGPT. Lỗi đọc DOM không còn rơi về đọc body không giới hạn phạm vi.
2. Câu báo lỗi chung “hãy thử lại sau” không còn đủ để xác nhận limit. Cần dấu hiệu quota cụ thể. Rate limit của dịch vụ upload không còn tự được coi là quota ChatGPT qua tên lỗi chung.
3. Lỗi đóng tab sau khi xử lý xong không còn che mất kết quả hoặc tín hiệu limit vừa nhận.
4. Nếu bị ngắt khi thử user mới, driver do luồng retry sở hữu được đóng. Driver chỉ được giữ lại khi đã bàn giao thành công cho vòng chạy chính.
5. Bỏ lần khởi động lại Chrome thừa sau lần thử runtime cuối cùng.

## Kiểm thử

- 31 bài tự động đạt: 12 bài chuyển user/nhận diện limit, 11 bài resume/giao diện và 8 bài link nguồn.
- 10 tình huống DOM trên Chrome headless thực tế với trang HTML cục bộ đạt: nội dung assistant/user, ô nhập, sidebar, phần ẩn, alert bao hội thoại, banner thật, màn hình quota, aria-label và domain khác ChatGPT.
- Các bài chuyển tài khoản dùng driver giả lập; chưa thử với tài khoản ChatGPT thật đang hết quota.
- EXE được build lại từ source trong thư mục tool và kiểm tra worker --chatgpt-worker --help trước khi thay bản đang có.

Bản cũ được giữ trong các thư mục backup_chatgpt_limit_* / backup_chatgpt_limit_exe_*.
Chạy EXE mới tại dist/ToolSEO/ToolSEO.exe.
