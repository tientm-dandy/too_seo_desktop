# ToolSEO – Gemini/Grok frozen answer + fresh Resume fix (10/11/2026)

**Áp dụng cho module Gemini/Grok. Không đổi logic PER, GPT, redirect và các module khác.**

## 1. Gemini đứng ở ANSWER_PENDING, generating=true, busy=true

- Bộ đếm `stable_seconds` bây giờ phản ánh **thời gian nội dung không đổi**, không bị reset liên tục chỉ vì cờ `generating` hoặc `busy`.
- Nếu chính câu trả lời hiển thị hành động Sao chép hoàn tất, ô nhập đã sẵn sàng/rỗng và văn bản ổn định từ 8 giây, chấp nhận hoàn tất ngay cả khi cờ loading toàn trang bị kẹt.
- Nếu nội dung đóng băng từ 60 giây, chưa có xác nhận hoàn tất nhưng giao diện vẫn báo đang xử lý, kết thúc check này dưới trạng thái `Timeout` với mã `GENERATION_STALLED`. **Không ghi “Không xuất hiện”, không chụp/đếm từ khóa từ câu trả lời chưa hoàn chỉnh.**
- Với `GENERATION_STALLED`, không lặp lại 60 giây quan sát cùng tab; qua check kế tiếp. Các timeout khác vẫn giữ retry quan sát có giới hạn như trước.

## 2. Resume = chạy lại từ đầu trong cuộc hội thoại mới

- Khi chọn Resume Excel: chỉ giữ nguyên lượt đã có `Xuất hiện`/`Không xuất hiện` **và ảnh local hợp lệ + trạng thái ảnh xác minh + không còn lỗi lưu trong Results**.
- Mọi lượt khác (`Timeout`, `ANSWER_INCOMPLETE`, `Chưa xác minh`, dừng nửa chừng, chụp ảnh lỗi/thiếu, không gửi) được **gửi lại prompt từ URL trang mới**, không truy cập URL chat cũ.
- Trước khi gửi prompt, xóa các dữ liệu tạm, URL chat cũ, câu trả lời cũ, keyword/ảnh cũ khỏi dòng cần chạy lại để tránh trộn dữ liệu. Không đổi các dòng đã hoàn tất và có ảnh hợp lệ.
- Ghi lại trạng thái/URL/lỗi cũ ở file `<tên_xlsx>_resume_history.jsonl` trong cùng thư mục output để đối chiếu; file này **không** phải kết quả báo cáo.
- Cơ chế xuất Excel của Gemini/Grok vẫn giữ nguyên, trong khi PER tiếp tục dùng file kết quả 1 sheet 6 cột như bản trước.

## 3. Xác minh

- Offline regression: stable timer, hoàn tất có nút Copy khi busy bị kẹt, stream frozen timeout, không retry lại tab frozen, Resume mở URL mới và thay dữ liệu cũ.
- Chưa được kiểm tra trực tiếp trên tài khoản Gemini/Grok đang đăng nhập của người dùng. Các selector của giao diện live có thể thay đổi.

## Cách dùng

1. Sao lưu Excel kết quả cũ. Giải nén **toàn bộ** ZIP mới vào thư mục riêng.
2. Build Windows qua `BUILD_WINDOWS_PORTABLE_ONEFILE.bat` (nếu đang dùng EXE cũ thì phải build lại).
3. Chọn Excel kết quả đã có trong **Resume Excel**, giữ nguyên file input/cột prompt/keyword/số lần check và chọn AI User.
4. Tool chạy lại **chỉ những lượt thiếu hoặc lỗi** bằng câu hỏi mới; những lượt có kết quả và ảnh hợp lệ không bị gửi lại.
