# Báo cáo PER v2 — theo module Gemini

## Thay đổi theo yêu cầu mới

- UI kế thừa trực tiếp GeminiGrokCheckerPage: nhiều user, thứ tự tick, chọn/bỏ tất cả, đăng nhập từng user, API key ImgBB, Viewer/Direct, upload overview, khoanh keyword/ngày giờ, Resume Excel.
- Capture gọi trực tiếp engine.capture → smart_capture → gpt_style_capture của Gemini. Giữ lựa chọn ảnh đơn, căn prompt/keyword đến 75%, taskbar Windows thật và fallback của Gemini.
- Upload gọi trực tiếp upload_imgbb của Gemini sau mỗi ảnh; link Viewer/Direct được đưa vào Tong_hop và Results; upload overview dùng cùng generator.
- Excel dùng subclass mỏng của ExcelCheckpoint Gemini, giữ nguyên 27 cột Results và sáu cột Tong_hop. PER chỉ bổ sung nhãn, metadata kiểm tra cấu hình và BANK_DETAIL.
- Multi-user được phân công round-robin theo batch trước khi chạy; không chuyển tài khoản để né quota. Checkpoint lưu user và từng lần check.
- Lỗi upload giữ ảnh local, Resume chỉ upload thiếu, không gửi lại prompt. Overview đã hoàn tất được tái sử dụng khi Resume không có ảnh mới.
- GPT engine không đổi; Gemini/Grok giữ hành vi mặc định. Shared code chỉ thêm provider UI PER, tham số capture script tùy chọn và danh sách provider/thư mục overview tùy chọn.

## Kiểm thử

| Nhóm | Kết quả | Log |
|---|---|---|
| Regression Windows | 149 PASS, 0 FAIL, 0 ERROR, 31 SKIP / 180 test | per-regression.json / per-regression.log |
| PER parity, Chrome thật trên fixture | 8 PASS | per-parity-chrome.log |
| UI Windows thật | Đã mở đủ các trang và kiểm tra bố cục mới | PER_GEMINI_UI.png và các ảnh OPTIONS/USERS nếu có |
| Build Windows portable | PASS | per-build-gemini-final.log |
| EXE self-test / PER worker help | PASS, cả hai exit 0 | per-frozen-v2-selftest.log / per-frozen-v2-worker.log |

Các suite chồng lặp, không cộng số lượng. Test Chrome mới nhất gồm 2 prompt × 3 lượt, 2 tab/batch, hai user; đúng 6 kết quả và link ảnh, Resume không mở browser/gửi lại. ImgBB là mock HTTP/call, kiểm tra Viewer/Direct, key trong POST, lỗi upload giữ ảnh, retry upload và overview.

Lần fixture đầu lấy được loại ảnh GPT_STYLE_URL_VIEWPORT_TASKBAR_CLOCK; lần fixture sau nhận GPT_STYLE_URL_VIEWPORT (fallback của Gemini khi không chụp được taskbar). Không báo taskbar luôn sẵn có. Loại ảnh được ghi rõ trong Results và per-gemini-capture-modes.json. Ảnh fixture chứa dữ liệu kiểm thử, không phải câu trả lời live.

## Chưa xác minh live

- Perplexity end-to-end bằng tài khoản đăng nhập thực: NOT_TESTED.
- Upload tới ImgBB bằng API key của người dùng: NOT_TESTED; không dùng key thật trong kiểm thử.
- Hạn mức Free/tải lớn 10 tab/hàng trăm prompt: NOT_TESTED.
- Installer Setup/Desktop shortcut cài thực tế: NOT_TESTED; source/build cũ giữ nguyên.

Các log/ảnh mang tên per-tests-signed-in, per-build-signed-in, PER_ACCOUNT_UI và live guest là lịch sử v1, không dùng làm bằng chứng tính năng mới. Hướng dẫn hiện hành là HUONG_DAN_PER.md. Dùng file Excel kết quả mới: checkpoint PER v1 không được chuyển đổi tự động.
