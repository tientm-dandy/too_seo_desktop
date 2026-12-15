# Changelog — Windows v18.4 + Selenium Multi-Profile Gemini/Grok

- Dựa trên source 4 module v18.4; ChatGPT GPT checker, FAQ, Slug, Redirect HTTP Helper và asset icon mèo giữ nguyên engine.
- **Thay hoàn toàn** module 5 HTTP Helper/Device ID Gemini/Grok thử nghiệm trước đó bằng Selenium chạy profile cố định `User_01..User_10`.
- Không extension mới, không Chrome profile cá nhân, không cache/copy session, không incognito.
- Nút đăng nhập từng profile bằng Chrome thường (không WebDriver), đóng Chrome rồi Selenium tiếp tục dùng chính profile đó. Tránh lỗi đăng nhập trong cửa sổ automation.
- Chạy theo batch 1–10 tab; mở tất cả tab, gửi lần lượt, chờ/chụp tuần tự và luân phiên user theo batch.
- Phân biệt rõ kết luận keyword và lỗi/timeout; không đọc prompt như answer; chờ answer ổn định.
- Khoanh đỏ bằng DOM Range, CSS zoom 75% tạm thời, chụp cửa sổ Chrome thật khi xác minh được hoặc viewport dự phòng có ghi rõ.
- Lưu XLSX atomic sau từng lượt; resume tự loại kết quả đã xác minh; giữ thứ tự file gốc.
- Link nguồn trong DOM câu trả lời và cờ `Cần xác minh nguồn`; ImgBB tùy chọn.
- Build Windows dùng Python probe `.py` riêng, dựa trên script Windows trước đó tránh lỗi PowerShell `python -c`.

**Chưa nghiệm thu chạy thật trên Windows**. Test offline/mock và giới hạn được ghi trong README và báo cáo.
