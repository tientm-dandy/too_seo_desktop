# v18.4.2 — 05/11/2026

## Gemini/Grok

- `features/gemini_grok_checker/profiles.py`: scheduler provider-first; user rotation xuyên batch; sửa lock Windows để kiểm tra kích thước file thay vì đọc byte đã bị khóa; timeout Selenium hữu hạn.
- `features/gemini_grok_checker/engine.py`: giữ thứ tự Excel, Gemini trước Grok, gửi tất cả tab trước thu thập; xác minh nội dung đã nhập; không fallback Enter sau click lỗi; chờ assistant turn mới bằng identity, text ổn định và tín hiệu hoàn tất độc lập; retry quan sát cùng tab tối đa hai lượt; retry chụp hai lượt; retry khởi tạo driver hai lượt.
- `engine.py`: tách keyword/ảnh; lưu số lần từng keyword và URL; kiểm tra decode/kích thước/ảnh trắng; tên ảnh duy nhất, ghi ảnh nguyên tử; ImgBB lỗi không mất local; Resume chỉ chụp lại trên profile gốc; lỗi ghi checkpoint dừng scheduler; các chuỗi Excel được ghi dạng text.
- `features/gemini_grok_checker/dom_scripts.py`: adapter riêng Gemini/Grok, stream text hợp nhất qua inline tags/link và ranh giới block; Unicode NFC/NFD; loại prompt/UI/hidden khỏi vùng đếm; DOM Range overlay không sửa nội dung AI; bù ancestor CSS zoom, vẽ lại theo scroll/resize.
- `features/gemini_grok_checker/smart_capture.py` (mới): định danh HWND qua nonce tạm thời; đọc native DPI và DPR; zoom hiệu dụng tối thiểu 75%; layout ổn định; ưu tiên keyword; kiểm tra bị che và lệch overlay; khôi phục zoom/scroll.
- `engine.py`: kích hoạt cửa sổ trước khi căn ảnh, không restore cửa sổ đang maximized giữa phép đo và capture. Lỗi này được phát hiện trong smoke test Gemini thật và xác nhận sửa bằng Resume ảnh.
- `features/gemini_grok_checker/page.py`: tiến độ từng nền tảng, batch/tab, cột local/ImgBB/ảnh riêng; giữ cấu trúc UI v18.4.1 và chọn 10 user.

## Windows và các module khác

- `core/app_paths.py`, `core/chrome_profile_cache.py`, `features/redirect_checker/profile_manager.py`, `profile_selection.py`: bỏ đường dẫn nền tảng cũ; fallback Windows AppData.
- `engine/gpt_checker_v33.py`, `features/keyword_checker/page.py`, `features/redirect_checker/page.py`: bỏ nhánh/UI dành riêng nền tảng cũ, giữ nhánh Windows. Escape phần trăm trong argparse help GPT.
- `features/redirect_checker/engine.py`, `http_core.py`, `output_sort.py`: sửa mô tả/thông báo Windows, giữ nguyên flow HTTP Helper.
- `core/process_runner.py`: giải mã UTF-8 tăng dần qua nhiều chunk, đọc nốt output trước finished.
- `app.py`: self-test tài nguyên `.ico` thay `.icns`, cấu hình stdio khi self-test.
- `ui/main_window.py`: nhãn v18.4.2; giữ icon mèo PNG/ICO.
- `BUILD_WINDOWS_APP.bat`, `RUN_TOOL_SEO_WINDOWS.bat`: bật UTF-8; build có chế độ không tương tác; tên EXE mới.
- `INSTALL_WINDOWS_APP.ps1`, `ToolSEO_Windows_v184_Selenium_GG.spec`: thư mục v1842, đủ năm module; loại Selenium Manager binary ngoài Windows khỏi dữ liệu đóng gói.
- Giữ nguyên bộ mẫu Excel/DOCX đầu vào. `requirements_win.txt` giữ các khoảng tương thích; bổ sung lock phiên bản build thực tế.

## Thành phần đã xóa

`BUILD_MAC_APP.command`, `INSTALL_MAC_APP.command`, `RUN_TOOL_SEO_MAC.command`, `GENERATE_MAC_ICON.py`, `requirements_mac.txt`, `README_MAC.md`, `FIX_PYSIDE6_MAC_M5.md`, `core/mac_capture.py`, `assets/cat_icon.icns`, `.toolseo_mac_version`.
Xóa tài liệu chỉ phục vụ bản cũ: `CHANGELOG_CAT_ICON_V18_3.md`, `CHANGELOG_ICON_V18_2.md`, `CHANGELOG_OPTIMIZATION.md`, `AUTO_SETUP_FIX.md`. Tài liệu lịch sử source-link dùng chung được giữ với tên nền tảng trung lập.

## Test / bàn giao

- Cập nhật `tests/test_gg_selenium_multi_profiles.py` để yêu cầu ảnh hợp lệ.
- Thêm `tests/test_gg_regressions.py`, `tests/test_gg_dom_chrome.py`, `tests/test_windows_workers.py`.
- Thêm `tools/run_tests.py`, `tools/live_smoke.py`, `tools/package_release.py`, `tools/verify_frozen.py` và hướng dẫn/báo cáo v18.4.2.
- Bộ ZIP không chứa môi trường ảo, cache, Chrome profile, API key hoặc dữ liệu tài khoản. Ảnh và URL smoke test riêng của tài khoản được giữ tại workspace, không đưa vào ZIP phân phối.
