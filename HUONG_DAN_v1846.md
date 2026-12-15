# Tool SEO v18.4.6 — Grok và Gemini riêng

## Cách dùng

1. Dừng an toàn bản cũ và đóng Tool SEO.
2. Giải nén toàn bộ gói, mở `Tool SEO v1846 Separate AI.exe`. Giữ `_internal` cạnh exe.
3. Chọn **Grok Checker** hoặc **Gemini Checker** trong menu. Bốn module cũ được giữ nguyên.
4. Các thiết lập cũ được dùng làm giá trị ban đầu; từ lúc lưu, mỗi module có thiết lập riêng. Chọn lại Resume Excel của đúng dịch vụ.

## Phân tích và thay đổi

- Trước đây Gemini/Grok cùng trang thiết lập và cùng cờ dừng. Nay mỗi trang có runner, thiết lập, cờ dừng/đăng nhập, tiến độ và tên Excel riêng. Hai trang dùng chung phần xử lý để giữ cùng quy tắc bắt từ khóa/chụp ảnh.
- Tìm và nhập vào composer được thử lại khi DOM thay phần tử, tối đa ba lần trước khi gửi. Trạng thái SUBMITTING được lưu vào Excel trước click Send. Lỗi sau khi thử gửi chuyển sang SUBMISSION_UNCERTAIN; không tự click lại hoặc nhấn Enter lần nữa.
- Mỗi lượt có Job ID, tab, thời gian gửi, URL, trạng thái và bằng chứng chẩn đoán trong sheet Results. Nội dung tạm được lưu định kỳ trong lúc chờ.
- Xác minh thông thường cần câu trả lời mới, ổn định và tín hiệu kết thúc. Dự phòng cần ổn định ít nhất 30 giây, composer sẵn sàng và trống, không sinh, không busy, không có tool đang chạy theo tín hiệu DOM nhận diện được, không lỗi/quota.
- ANSWER_PENDING ghi lý do chưa xác minh và các thông số. Timeout không được đổi thành Không xuất hiện.
- Resume các lượt đã gửi hoặc chưa rõ trạng thái sẽ mở URL bằng AI User gốc, xác minh câu hỏi, rồi quan sát lại. Không gửi lại prompt. Thiếu URL thì giữ Chưa xác minh để kiểm tra thủ công. Lượt có bằng chứng NOT_SENT hoặc bị từ chối quota được phép thử gửi.
- Dừng giữa batch lưu dữ liệu của tất cả tab đã gửi. Nếu không lưu được checkpoint, giữ cửa sổ để tránh mất dữ liệu. Tab chưa rõ đã gửi nhưng chưa có URL hội thoại cũng được giữ để kiểm tra.
- Quota ghi thông báo thực tế. Yêu cầu dừng qua nút UI ghi nguồn, thời điểm và đường dẫn cờ dừng.
- Log phân biệt số prompt và số lượt check: 43 prompt × 3 check = 129 lượt.

## Ảnh và Excel

Một ảnh mỗi lượt: cố gắng chứa câu hỏi và từ khóa, giảm zoom không dưới 75%; vẫn không vừa thì ưu tiên từ khóa. Không có từ khóa thì ưu tiên câu hỏi. Tắt khoanh vẫn giữ việc căn tới từ khóa. Excel của từng dịch vụ có cột từ khóa bắt được, link ảnh và link nguồn.

## Profile và Resume cũ

Các profile đã đăng nhập được dùng lại, không sao chép cookie hoặc đổi tài khoản. Mỗi trang lưu lựa chọn AI User riêng. Khóa ImgBB đã lưu được dùng lại từ kho thông tin đăng nhập chung. Nếu hai trang cùng chọn một profile vật lý, khóa profile sẽ ngăn chạy đồng thời; chọn user khác để chạy đồng thời.

File Resume phải có cùng dữ liệu đầu vào, số lượt check và dịch vụ. File cũ chứa cả hai dịch vụ chưa được tự động tách; không sửa/xóa dữ liệu của dịch vụ còn lại. File cũ có lượt timeout nhưng thiếu URL không được tự gửi lại.

## Kiểm chứng và giới hạn

- Bộ kiểm thử cũ: 97 bài, 79 đạt, 18 bài Chrome tùy chọn không chạy trong lượt unit test.
- Bộ kiểm thử mới: 10 bài; gồm bốn cấu hình 1×1, 1×3, 5×3, 43×3 bằng driver mô phỏng; tách lỗi từng lượt, Resume không gửi lại, giữ partial answer, dừng giữa batch và lỗi ghi checkpoint.
- Chrome thật với HTML cục bộ: DOM bị thay khi focus/khi nhập và lỗi ngay sau click Send; cả ba tình huống chỉ gửi một lần và xác minh được câu trả lời.
- Kiểm tra Qt: hai trang, thiết lập riêng và worker định tuyến đúng dịch vụ.
- Self-test bản exe và trợ giúp cả hai worker đã qua.

Chưa chạy trên tài khoản Gemini/Grok thực tế, chưa gửi 129 lượt lên dịch vụ. Các tín hiệu DOM vẫn cần kiểm chứng với giao diện tài khoản đang dùng. Khi gặp vấn đề, gửi log ANSWER_PENDING, Job ID và Runtime evidence trong Results. Không sửa các cột checkpoint để ép một lượt thành Không xuất hiện.
