# Tool SEO Mac M5 v18.4 – sửa Keyword Checker không lấy được link nguồn

## Nguyên nhân xác nhận trong mã nguồn v18.3

1. `process_job()` chỉ gọi bộ quét nguồn khi có ít nhất một domain trong danh sách “Website lấy link nguồn”. UI lại mô tả trường này là **tùy chọn**. Vì vậy nếu để trống, mọi kết quả nguồn đều rỗng.
2. Bộ đọc `data-assistant-sources-payload` cũ quét **toàn bộ tài liệu**, có nguy cơ lẫn nguồn từ câu trả lời trước. Logic định vị câu trả lời cũng có thể chọn sai một `article` chứa câu hỏi người dùng.
3. ChatGPT có thể trình bày citation trong nút “Sources/Nguồn” và bảng nổi; chưa phải lúc nào link cũng là `<a href>` trực tiếp tại thời điểm câu trả lời mới hoàn tất.

## Những thay đổi

- `engine/gpt_checker_v33.py`: luôn quét nguồn dù danh sách domain trống; vẫn lọc đúng hostname khi người dùng chọn domain; giữ nguyên cột Excel và luồng hình ảnh.
- `engine/source_links.py` (mới): quét nguồn đúng assistant turn; đọc payload JSON nhiều tầng, href/data-href/data-url; thử mở các nút citation/Sources (giới hạn 6) và đóng overlay; retry ngắn để đợi UI render; ghi log chẩn đoán `answer/prompt/citation_buttons/payloads`.
- `features/keyword_checker/page.py`: mô tả rõ trường domain để trống nghĩa là lấy tất cả website.
- `tests/`: các bài kiểm thử việc lọc domain, subdomain, redirect wrappers, URL tracking, citation popup và tách biệt hai câu trả lời.

## Cách dùng

- **Tất cả website:** để trống trường “Website lấy link nguồn”.
- **Chỉ một hoặc một số website:** nhập `mbbank.com.vn`, `fpt.ai`, ... Mỗi giá trị một mục; tool chỉ lưu URL đúng domain hoặc subdomain.
- Sau một lượt kiểm tra, xem `Link nguồn` trên bảng hoặc cột D trong file Excel.
- Log sẽ cho biết `x khớp / y URL được đọc`. Nếu `0/0`, ChatGPT chưa hiển thị nguồn khả dụng trong DOM hoặc cấu trúc giao diện khác với các trường hợp được hỗ trợ. Nếu `0/y`, có thể website được chọn không khớp nguồn mà ChatGPT trích dẫn.

## Không thay đổi

- 4 module, icon mèo, cơ chế chụp Chrome thật trên macOS, ImgBB, số lần chạy và file mẫu.
- Redirect 301 RAM Safe, HTTP Helper 1.4.1 và kết quả Excel 7 cột của Redirect.

## Giới hạn kiểm thử

- Đã kiểm tra Python unit tests và JavaScript DOM mô phỏng. Chưa chạy E2E trên ChatGPT UI thật trong Chrome Mac M5 của người dùng. Cấu trúc citation trên ChatGPT có thể thay đổi; không được cam kết bắt được nguồn khi UI không cung cấp URL.
