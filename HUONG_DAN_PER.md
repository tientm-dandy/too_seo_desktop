# Hướng dẫn PER v2 — giao diện và kết quả theo Gemini

Bản hiện tại thay thế luồng PER v1 bằng giao diện, screenshot, ImgBB và Excel dùng chung trực tiếp với Gemini. PER vẫn đăng nhập bằng Chrome profile lâu dài, không Incognito. Source trên ổ D không bị ghi đè.

## Sử dụng

1. Mở `ToolSEO.exe` → **Perplexity (PER)**.
2. Trong phần Chrome, chọn **Đăng nhập user** → **Mở Chrome đăng nhập**. Đăng nhập Perplexity thủ công, đóng Chrome của user đó, rồi bấm **Đã đóng Chrome — Lưu phiên**. Lặp lại với từng user cần dùng.
3. Mở **User tham gia** và tick nhiều AI User theo thứ tự mong muốn. Có chọn tất cả/bỏ chọn như Gemini. Ô Đăng nhập user chỉ chọn user để mở Chrome đăng nhập; danh sách tick mới quyết định user tham gia chạy.
4. Chọn Excel, sheet, cột prompt, dòng đầu; nhập keyword trực tiếp như Gemini. Chọn số lần/prompt và 1–10 tab/batch.
5. Mở phần ImgBB và nhập API key. Có thể hiện/ẩn key và lưu bằng Windows Credential Manager theo cơ chế Gemini. Key được truyền cho worker bằng biến môi trường, không đưa vào command line hoặc Excel.
6. Chọn **Viewer (ibb.co)** hoặc **Direct image**, **Upload overview**, **Khoanh đỏ từ khóa**, **Khoanh đỏ ngày/giờ Windows**.
7. Bấm Bắt đầu. Ảnh chụp xong được upload lên ImgBB ngay, sau đó ghi link vào Excel và bảng kết quả. Không có API key thì vẫn lưu ảnh local như Gemini.

User được phân công theo batch đã định trước: ví dụ chọn user 1, 2 thì batch lần lượt dùng 1 → 2 → 1. Chỉ một Chrome/profile hoạt động tại một thời điểm, các tab trong batch cùng dùng profile đó. Gặp CAPTCHA/quota/access block thì dừng, không đổi user để vượt giới hạn. Không mở đồng thời Gemini/PER cùng một AI User.

## Screenshot giống Gemini

PER gọi trực tiếp `gemini_grok_checker.engine.capture`, `smart_capture`, `gpt_style_capture`:

- Cố gắng lấy cả câu hỏi và keyword; giảm zoom đến 75%, nếu không vừa thì ưu tiên keyword.
- Không có keyword: ưu tiên câu hỏi đã gửi.
- Thanh URL Chrome thật + viewport trang + taskbar Windows thật nếu chụp được; tùy chọn khoanh ngày giờ và keyword hoạt động như Gemini.
- Khi không lấy được taskbar/URL, dùng fallback hiện có của Gemini và ghi loại ảnh trong Results. Không tạo ngày giờ giả.
- Khôi phục zoom, scroll và overlay sau khi chụp; kiểm tra hình ảnh trước khi lưu/upload.
- Dùng ảnh đơn bằng chứng theo Gemini, không dùng cơ chế ảnh dài riêng của PER v1.
- Overview dùng cùng bộ ghép thumbnail, tối đa 20 ảnh/trang. Tích Upload overview để upload; nếu không tích thì lưu local.

## Excel và Resume

- **Tong_hop**: sáu cột `STT`, `Prompt`, `PER - URL ảnh`, `PER - Trạng thái lần check`, `PER - Link nguồn`, `PER - Từ khóa bắt được`. Mỗi prompt một hàng, các lượt đánh số trong ô như Gemini.
- **Results**: đúng 27 cột của Gemini, gồm Chrome user, keyword/count, câu trả lời, ảnh local/ImgBB, loại ảnh, lỗi, thời gian, lần check và runtime checkpoint.
- **Overview**: ảnh tổng hợp và link ImgBB. **BANK_DETAIL** bổ sung tên ngân hàng từ từ điển; không thay cấu trúc bảng chính.
- Thư mục `<tên workbook>_Images` giữ ảnh gốc. `<tên workbook>_Overview` giữ overview, tách riêng từng lần chạy.

Chọn workbook trong **Resume Excel** để tiếp tục. Giữ nguyên input, số lần, thứ tự user, profile root, số tab, kiểu URL và tùy chọn highlight/clock của checkpoint. Kết quả xác minh không gửi lại. Upload lỗi giữ ảnh local và keyword; Resume thử lại upload thiếu mà không gửi lại prompt. Nếu còn thiếu ảnh, PER chỉ mở lại URL hội thoại đã lưu để xác minh và chụp; không gửi lại lượt chưa rõ đã gửi hay chưa.

**Checkpoint SQLite/Excel của PER v1 không tương thích v2.** Bắt đầu lần chạy mới để dùng định dạng Gemini; tool không tự sửa/xóa dữ liệu cũ.

## Build và kiểm thử

Không thêm dependency. Chạy source bằng `python app.py`. Build portable với `BUILD_WINDOWS_PORTABLE_ONEFILE.bat`; giữ build installer/shortcut cũ. Bản bàn giao là portable Windows EXE.

Đã kiểm thử Chrome thật trên fixture cục bộ với 2 prompt × 3 lần, 2 tab/batch và 2 user; screenshot, upload giả lập và Resume. Chưa chạy end-to-end với tài khoản Perplexity thật hoặc upload live bằng API key ImgBB của bạn. Xem BAO_CAO_PER.md và verification để biết chi tiết.

Các file engine.py/checkpoint.py/capture.py/gpt_matcher.py trong thư mục PER là phần v1 giữ lại phục vụ đối chiếu/regression; worker desktop hiện chạy **gemini_flow.py** và giao diện mới kế thừa **GeminiGrokCheckerPage**.

## Cập nhật 10/11/2026 – gửi nút mũi tên và chạy tuần tự

Phiên bản vá mới dùng **tab Chrome đầu tiên làm tab 1**, không mở tab Perplexity thừa. Với `Tab/batch=10`, tool lần lượt xử lý tab 1 cho đến khi có kết quả/timeout và lưu ảnh/Excel, sau đó mới mở và xử lý tab 2, tiếp tục đến tab 10. Không còn vừa gửi nhiều tab vừa quét tất cả tab để xem câu trả lời nào hoàn tất. Chỉ kiểm tra định kỳ trên **tab hiện tại**.

Sau khi nhập prompt, PER ưu tiên click **nút Gửi** (mũi tên hướng lên). Tool xác nhận hành động gửi trước khi lưu trạng thái `SUBMITTED`. Nếu prompt vẫn nằm trong ô nhập, có thể click lại có giới hạn; nếu không xác định đã gửi hay chưa thì dừng gửi thêm cho lượt đó để tránh trùng. Các lỗi `SEND_NOT_CONFIRMED` (chưa gửi) và `SUBMISSION_UNCERTAIN` (không rõ đã gửi) được phân biệt trong Excel/Resume.

Xem `CHANGELOG_PER_SEQUENTIAL_20261110.md` và các script `tools/verify_per_*_isolated.py` để xem chi tiết và kiểm thử. Chưa xác nhận bằng phiên Perplexity live của người dùng.
