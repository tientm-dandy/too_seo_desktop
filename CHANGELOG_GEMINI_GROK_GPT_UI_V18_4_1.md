# CHANGELOG — v18.4.1 Gemini / Grok GPT-style UI

## Giao diện
- Thay màn hình Gemini/Grok dọc bằng splitter 2 panel, cho kéo độ rộng như GPT Keyword Checker: cấu hình bên trái, bảng kết quả/tiến độ/log bên phải.
- Chrome AI User: chọn theo thứ tự tick (hiển thị thứ tự 1..10), danh sách thu gọn/mở rộng, Chọn tất cả/Bỏ chọn.
- Dùng các thành phần và phong cách thống nhất với GPT: PathPicker, StatCard, nhóm cấu hình thu gọn, nút Bắt đầu/Dừng, nút Mở output/Excel.
- Mặc định 10 tab/batch khi lần đầu dùng; các thiết lập cũ lưu trong QSettings vẫn được giữ.
- Thêm trường chọn sheet, dòng/cột dữ liệu, Resume Excel, chọn Gemini/Grok, ImgBB key ẩn/hiện và tùy chọn lưu key an toàn.
- 4 thẻ thống kê, progress bar, bảng kết quả trực tiếp. Nhấp đúp URL ảnh/source để mở.

## Engine & kết quả
- Bổ sung sự kiện tiến trình định dạng `UI_EVENT` (started/batch/sent/result/summary) in từ worker. UI cập nhật từ kết quả đã ghi vào Excel, tránh hiển thị trạng thái ảo.
- Tối ưu thống kê bằng Counter trên checkpoint. Kết luận xác minh vẫn chỉ là `Xuất hiện`/`Không xuất hiện`. Lỗi và timeout giữ nguyên để retry.
- **Không thay đổi** logic mở tab/gửi N prompt trước rồi chụp từng tab; không thay đổi đăng nhập profile độc lập, lựa chọn provider, lưu ảnh, thứ tự và cấu trúc file Excel, hoặc bốn module khác.
- Tên EXE/shortcut chuyển sang v18.4.1 để không trùng tên bản cũ.

## Kiểm chứng
- Python compileall: OK.
- Toàn bộ 30 bài test offline: OK.
- Không chạy live trên Windows/Chrome, không kiểm chứng giao diện Qt trong máy hiện tại vì PySide6 không có sẵn; cần test thực tế trên Windows để xác nhận phần DOM/dịch vụ.
