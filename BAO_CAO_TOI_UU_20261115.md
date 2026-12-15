# Gỡ Grok và làm nhẹ thư mục ToolSEO — 15/11/2026

## Kết quả

- Gỡ `features/grok_checker`, mục Grok trên giao diện và hidden import trong cả ba spec build Windows.
- Worker Grok bị từ chối trước khi mở trình duyệt; worker dùng chung mặc định Gemini và không nhận provider Grok.
- Giữ nguyên thứ tự tám module còn lại. Tên thư mục `gemini_grok_checker` vẫn được giữ vì Gemini/PER dùng chung; không đổi tên đường dẫn, schema Excel, dữ liệu profile hay checkpoint.
- Đã build lại EXE và Setup. EXE: `dist/ToolSEO/ToolSEO.exe`. Bộ cài: `release/ToolSEO_v18.4.6_Setup.exe`.

## Dung lượng

| | MiB |
|---|---:|
| Trước tối ưu | 1063.6 |
| Sau tối ưu | 716.2 |
| Giảm ròng | 347.3 (32.7%) |

Đã xóa 371,8 MiB file sinh ra: các backup cũ, build trung gian, bytecode cache và `_internal` dư bên cạnh EXE một file. Giảm ròng thấp hơn vì Setup mới đóng gói toàn bộ EXE mới và lớn hơn Setup cũ. Danh sách xóa nằm ở `verification/cleanup_20261115.json`.

Đã kiểm tra toàn bộ các thư mục. Giữ `.venv_win` cùng thư viện nghiệp vụ để không làm hỏng chạy source, build và các module hiện có. Giữ assets, mẫu, test, công cụ build, hướng dẫn và dữ liệu kiểm chứng. Không dọn tài khoản Chrome, dữ liệu đầu vào/kết quả hoặc cấu hình trong thư mục người dùng. Không giảm timeout, số lần retry, số tab hay chất lượng ảnh để đổi lấy dung lượng.

Tối ưu này giảm dung lượng thư mục phân phối/phát triển; không khẳng định tăng tốc xử lý hoặc giảm RAM của từng engine.

## Kiểm chứng

- Trước sửa: 223 tests; sau sửa: 227 tests. Sau sửa có 191 đạt, 28 bỏ qua, 8 lỗi/thất bại có sẵn giống hệt trước sửa. Không có lỗi kiểm thử mới. Bốn bài thêm kiểm tra registry, worker, mặc định Gemini và spec không đóng gói Grok.
- 10 kiểm tra EXE/worker đạt: self-test, GPT keyword, ChatGPT, FAQ, slug, redirect, Word/PDF, Gemini, worker dùng chung và PER.
- EXE cuối ở thư mục tool trả code 2 khi gọi `--grok-worker`; không cần `_internal` cũ. PYZ không chứa package riêng `features.grok_checker`.
- 57 file Python của các module còn lại/core/ui được đối chiếu SHA-256 và giữ nguyên so với trước đợt sửa này. Hai file dùng chung chỉ đổi lựa chọn provider/điểm vào; không sửa luồng check, link nguồn, screenshot, upload hoặc Resume.
- Setup được biên dịch thành công bằng Inno Setup hiện có; chưa chạy cài đặt lên máy để tránh thay đổi bản người dùng đang cài. Chưa chạy end-to-end với tài khoản thật.

Chi tiết: `verification/optimization_tests_20261115.json`, `optimization_frozen_20261115.json`, `optimization_validation_20261115.json` và `optimization_source_changes_20261115.json`.
