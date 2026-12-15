# ChatGPT: giữ ảnh backup trên máy — 17/11/2026

Từ bản này, ChatGPT giữ bản PNG gốc đã chụp trước khi upload lên Lightshot. Upload thành công không xóa ảnh hoặc thư mục prompt. Link Lightshot và các cột kết quả Excel vẫn hoạt động như cũ.

## Thư mục ảnh

Ảnh nằm trong **Workspace** chọn trên giao diện:

```text
<Workspace>/output/GPT_Search_Result_<thời gian>/
  GPT_Search_Result_<thời gian>.xlsx
  resume.json
  images/
    prompt_001_<nội dung prompt>/
      check_01_search_001_...png
      check_02_search_002_...png
    prompt_002_<nội dung prompt>/
      check_01_search_...png
```

- Mỗi prompt theo số thứ tự có một thư mục con, kể cả khi hai prompt có cùng nội dung.
- Các lần check và lần chạy lại giữ các file riêng, tên có thời gian tới microsecond để tránh ghi đè.
- Ảnh của lượt lỗi cũng được giữ nếu chụp được; upload lỗi vẫn giữ ảnh như trước.
- Đường dẫn ảnh được giữ trong checkpoint JSON và checkpoint ẩn trong Excel. Resume trong cùng thư mục tiếp tục lưu vào thư mục prompt tương ứng.
- Ảnh tổng hợp lỗi vẫn chỉ dùng ảnh không có URL upload; không tự tạo collage khổng lồ từ toàn bộ ảnh backup đã upload thành công.

Đây là lưu trực tiếp ảnh gốc trên máy, không phải tải lại qua Lightshot. Các ảnh của những lượt chạy cũ đã bị xóa bởi bản trước không được tự khôi phục.

Để mang backup sang máy khác, chép toàn bộ thư mục lượt chạy (Excel cùng `images`), không chỉ riêng Excel. Ảnh được giữ lâu dài, không có lịch tự dọn.

Bấm **Mở folder kết quả** trong ChatGPT để mở thư mục lượt chạy. Giao diện và log có chỉ dẫn vị trí ảnh theo prompt.

## Bản cập nhật đi kèm

Hoàn tất cập nhật lấy link nguồn Gemini như ChatGPT: dùng bộ quét HTML toàn trang, có danh sách website riêng cho Gemini, chuẩn hóa và loại trùng URL. Xem `HUONG_DAN_GEMINI_LINK_NGUON.md`.

EXE: `dist/ToolSEO/ToolSEO.exe`. Setup: `release/ToolSEO_v18.4.6_Setup.exe`.

Kiểm thử mô phỏng kiểm tra lưu PNG thật, phân thư mục, không ghi đè, upload thành công/lỗi, ảnh lỗi và checkpoint; không gửi prompt hoặc upload tới tài khoản thật.
