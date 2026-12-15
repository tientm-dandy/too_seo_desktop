# PER v2: file thay đổi

## File gốc sửa

- BUILD_WINDOWS_DIAGNOSTICS.log
- ToolSEO_Windows_INSTALLER.spec
- ToolSEO_Windows_ONEFILE.spec
- ToolSEO_Windows_v184_Selenium_GG.spec
- app.py
- features/gemini_grok_checker/engine.py
- features/gemini_grok_checker/page.py
- features/gemini_grok_checker/profiles.py
- verification/frozen_installer/results.json
- verification/frozen_installer/self-test.log

## File mới

- BAO_CAO_PER.md
- CHANGED_FILES.md
- HUONG_DAN_PER.md
- features/perplexity_checker/__init__.py
- features/perplexity_checker/adapter.py
- features/perplexity_checker/banks.py
- features/perplexity_checker/capture.py
- features/perplexity_checker/checkpoint.py
- features/perplexity_checker/engine.py
- features/perplexity_checker/gemini_flow.py
- features/perplexity_checker/gpt_matcher.py
- features/perplexity_checker/login.py
- features/perplexity_checker/page.py
- tests/test_per_gemini_parity.py
- tests/test_perplexity.py
- tools/generate_per_matcher.py
- tools/test_per_windows.py
- verification/PER_ACCOUNT_UI.png
- verification/PER_GEMINI_CAPTURE_FIXTURE.png
- verification/PER_GEMINI_IMGBB.png
- verification/PER_GEMINI_OPTIONS.png
- verification/PER_GEMINI_UI.png
- verification/PER_GEMINI_USERS.png
- verification/PER_LIVE_AUTH_REQUIRED.png
- verification/PER_LIVE_HOME.png
- verification/per-build-final.log
- verification/per-build-gemini-final.log
- verification/per-build-gemini-v2.log
- verification/per-build-signed-in.log
- verification/per-build.log
- verification/per-frozen-selftest.log
- verification/per-frozen-v2-selftest.log
- verification/per-frozen-v2-worker.log
- verification/per-gemini-capture-modes.json
- verification/per-parity-chrome.log
- verification/per-parity-unit.log
- verification/per-profile-unit.log
- verification/per-regression.json
- verification/per-regression.log
- verification/per-tests-signed-in.log
- verification/per-tests.log
- verification/per-ui.json
- verification/test-results.json
- verification/test-results.log

GPT engine không đổi. Không đóng gói môi trường .venv, build/dist/release, cache hoặc bản source lồng nhau.

## Hotfix 10/11/2026 – tuần tự PER, gửi prompt có xác nhận

- `features/perplexity_checker/adapter.py`
- `features/perplexity_checker/gemini_flow.py`
- `features/perplexity_checker/page.py`
- `HUONG_DAN_PER.md`
- `CHANGELOG_PER_SEQUENTIAL_20261110.md` (mới)
- `tools/verify_per_send_isolated.py` (mới)
- `tools/verify_per_sequential_isolated.py` (mới)

## Điều chỉnh theo mẫu Google Sheets PER 6 cột – 10/11/2026

- `features/perplexity_checker/gemini_flow.py`: checkpoint riêng trong `_Images`, xuất một workbook báo cáo 6 cột, tự Resume, hỗ trợ di chuyển checkpoint cũ.
- `features/perplexity_checker/adapter.py`: chỉ dùng auto-detect và click nút Send; không còn fallback Enter.
- `features/perplexity_checker/page.py`: tooltip, hướng dẫn Resume và quy tắc khớp của PER.
- `tools/verify_per_send_isolated.py`: bổ sung case không tìm thấy nút.
- `tools/verify_per_report_isolated.py`: mới, test workbook 6 cột và Resume.
- `CHANGELOG_PER_6COL_AUTO_SEND_20261110.md`: mới.

## Gemini/Grok – khắc phục câu trả lời kẹt và Resume từ đầu (10/11/2026)

- `features/gemini_grok_checker/engine.py`: bộ đếm ổn định không phụ thuộc generating/busy, timeout khi stream đứng, nhận diện Copy của câu trả lời, Resume thực hiện câu hỏi mới và reset dữ liệu cũ từng lượt.
- `features/gemini_grok_checker/page.py`: thông báo rõ Resume tạo cuộc hội thoại mới.
- `tests/test_gg_regressions.py`: cập nhật mong đợi với cơ chế Resume mới.
- `tests/test_gg_stall_fresh_resume_20261110.py`: 5 kiểm thử hồi quy bổ sung.
- `CHANGELOG_GEMINI_STALL_FRESH_RESUME_20261110.md`: hướng dẫn thay đổi.
