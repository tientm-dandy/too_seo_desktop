from __future__ import annotations

import os
import sys


def _configure_worker_stdio() -> None:
    """Keep worker logging usable in both source mode and PyInstaller --windowed."""
    worker_log_path = os.environ.get("GPT_TOOL_WORKER_LOG_FILE", "").strip()
    log_stream = None

    if worker_log_path:
        try:
            from pathlib import Path

            path = Path(worker_log_path)
            path.parent.mkdir(parents=True, exist_ok=True)
            log_stream = path.open("a", encoding="utf-8", buffering=1)
        except Exception:
            log_stream = None

    class _Tee:
        def __init__(self, *streams):
            self.streams = [stream for stream in streams if stream is not None]

        def write(self, text):
            for stream in self.streams:
                try:
                    stream.write(text)
                    stream.flush()
                except Exception:
                    pass
            return len(text)

        def flush(self):
            for stream in self.streams:
                try:
                    stream.flush()
                except Exception:
                    pass

        def isatty(self):
            return False

    # Reconfigure the ORIGINAL console streams before wrapping them in _Tee.
    # Windows subprocesses may inherit cp1252 even when log files are UTF-8.
    for original_stream in (sys.stdout, sys.stderr):
        try:
            original_stream.reconfigure(encoding="utf-8", errors="backslashreplace",
                                        line_buffering=True, write_through=True)
        except (AttributeError, OSError, ValueError):
            pass

    original_stdout = sys.stdout
    original_stderr = sys.stderr

    if log_stream is not None:
        sys.stdout = _Tee(original_stdout, log_stream)
        sys.stderr = _Tee(original_stderr, log_stream)
    else:
        # PyInstaller --windowed can provide no stdout/stderr. Keep print() safe.
        if sys.stdout is None:
            sys.stdout = open(os.devnull, "w", encoding="utf-8")
        if sys.stderr is None:
            sys.stderr = sys.stdout

    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(line_buffering=True, write_through=True)
        except Exception:
            pass


def run_engine_worker() -> int:
    _configure_worker_stdio()
    print("Module Keyword Checker đã được gỡ khỏi ToolSEO.")
    return 2


def run_faq_docx_worker() -> int:
    """Hidden FAQ DOCX Generator worker mode."""
    _configure_worker_stdio()

    from features.faq_docx_generator import engine

    # Remove internal marker; engine.main receives only its own CLI arguments.
    worker_args = sys.argv[2:]
    try:
        return int(engine.main(worker_args))
    except Exception as exc:
        print()
        print("=" * 72)
        print("LỖI CHƯƠNG TRÌNH")
        print("=" * 72)
        print(str(exc))
        print()
        engine.emit_event("fatal_error", error=str(exc))
        return 2


def run_slug_map_worker() -> int:
    """Hidden Slug URL Mapping worker; same subprocess/log model as FAQ."""
    _configure_worker_stdio()

    from features.slug_url_mapping import engine

    # Drop our internal worker marker from the argument list.
    return int(engine.main(sys.argv[2:]))


def run_redirect_worker() -> int:
    """Hidden LRT Redirect Checker v9 worker mode."""
    _configure_worker_stdio()
    from features.redirect_checker import engine
    return int(engine.main(sys.argv[2:]))


def run_gemini_grok_worker() -> int:
    """Standalone fifth module. The four v18.4 worker paths remain unchanged."""
    _configure_worker_stdio()
    from features.gemini_grok_checker import engine
    return int(engine.main(sys.argv[2:]))


def run_doc_pdf_worker() -> int:
    """Hidden Microsoft Word DOC/DOCX to PDF worker."""
    _configure_worker_stdio()
    from features.doc_pdf_converter import engine
    return int(engine.main(sys.argv[2:]))


def run_ui() -> int:
    from PySide6.QtGui import QIcon
    from PySide6.QtWidgets import QApplication, QStyleFactory

    from core.app_paths import resource_path
    from core.feature_registry import FeatureRegistry, FeatureSpec
    from features.faq_docx_generator.page import FaqDocxGeneratorPage
    from features.chatgpt_checker.page import ChatGPTCheckerPage
    from features.slug_url_mapping.page import SlugMappingPage
    from features.redirect_checker.page import RedirectCheckerPage
    from features.gemini_checker.page import GeminiCheckerPage
    from features.perplexity_checker.page import PerplexityCheckerPage
    from features.doc_pdf_converter.page import DocPdfConverterPage
    from features.lightshot_downloader.page import LightshotDownloaderPage
    from ui.main_window import MainWindow
    from ui.styles import APP_STYLESHEET

    app = QApplication(sys.argv)

    # Fusion gives Qt-owned control geometry instead of mixing native Windows
    # painting metrics with stylesheet metrics. This keeps arrow/drop-down
    # hit-boxes aligned at fractional Windows DPI scales such as 125%.
    fusion = QStyleFactory.create("Fusion")
    if fusion is not None:
        app.setStyle(fusion)

    app.setApplicationName("Tool SEO")
    app.setApplicationVersion("1.4")
    app.setOrganizationName("LocalTools")
    icon_path = resource_path("assets/cat_icon.png")
    if icon_path.exists():
        app.setWindowIcon(QIcon(str(icon_path)))

    # Use explicit arrow PNGs instead of relying on the platform/native style.
    arrow_up = resource_path("assets/arrow_up.png").resolve().as_posix()
    arrow_down = resource_path("assets/arrow_down.png").resolve().as_posix()
    stylesheet = (
        APP_STYLESHEET
        .replace("__ARROW_UP__", f'"{arrow_up}"')
        .replace("__ARROW_DOWN__", f'"{arrow_down}"')
    )
    app.setStyleSheet(stylesheet)

    registry = FeatureRegistry()
    registry.register(FeatureSpec(feature_id="chatgpt_checker", title="ChatGPT", description="MB, link MB và ảnh câu hỏi–trả lời trên Lightshot", factory=ChatGPTCheckerPage))
    registry.register(
        FeatureSpec(
            feature_id="faq_docx_generator",
            title="FAQ DOCX Generator",
            description="Tạo hàng loạt DOCX từ Excel, template và ảnh ibb.co/prnt.sc.",
            factory=FaqDocxGeneratorPage,
        )
    )

    registry.register(
        FeatureSpec(
            feature_id="slug_url_mapping",
            title="Slug URL Mapping",
            description="Map URL cũ sang URL mới qua slug Level 1 / Level 2 và xuất QA toàn bộ.",
            factory=SlugMappingPage,
        )
    )

    registry.register(
        FeatureSpec(
            feature_id="redirect_checker",
            title="Redirect 301 Checker",
            description="Kiểm tra chuyển hướng URL hàng loạt bằng Chrome + Link Redirect Trace.",
            factory=RedirectCheckerPage,
        )
    )

    for provider, factory in (('gemini', GeminiCheckerPage),):
        registry.register(FeatureSpec(feature_id=f'{provider}_checker',
            title=f'{provider.title()} Checker',
            description=f'Kiểm tra {provider.title()} với thiết lập, tiến độ và Excel riêng.', factory=factory))

    registry.register(
        FeatureSpec(
            feature_id="doc_pdf_converter",
            title="DOC / DOCX → PDF",
            description="Chuyển đổi Word sang PDF hàng loạt bằng Microsoft Word; có tiến độ và nhật ký lỗi.",
            factory=DocPdfConverterPage,
        )
    )

    registry.register(FeatureSpec(feature_id="perplexity_checker", title="Perplexity (PER)",
        description="Perplexity đăng nhập tài khoản: keyword, screenshot, Excel và Resume.", factory=PerplexityCheckerPage))

    registry.register(FeatureSpec(feature_id="lightshot_downloader", title="Tải ảnh Lightshot",
        description="Tải ảnh từ Excel ChatGPT, chia thư mục và đặt tên theo prompt.", factory=LightshotDownloaderPage))

    window = MainWindow(registry)
    window.show()

    # Desktop/Start Menu shortcuts and installation are managed only by
    # ToolSEO_Setup.exe (Inno Setup); never create them without user consent.
    # This also keeps worker and self-test entry points side-effect free.

    return app.exec()


def run_self_test() -> int:
    """Validate frozen Qt imports before installing a new Windows EXE."""
    _configure_worker_stdio()
    from PySide6 import QtCore, QtGui, QtWidgets
    from core.app_paths import resource_path
    from features.faq_docx_generator.page import FaqDocxGeneratorPage
    from features.chatgpt_checker.page import ChatGPTCheckerPage
    from features.slug_url_mapping.page import SlugMappingPage
    from features.redirect_checker.page import RedirectCheckerPage
    from features.gemini_checker.page import GeminiCheckerPage
    from features.perplexity_checker.page import PerplexityCheckerPage
    from features.doc_pdf_converter.page import DocPdfConverterPage
    from features.lightshot_downloader.page import LightshotDownloaderPage
    for rel in ("assets/cat_icon.png", "assets/cat_icon.ico", "chrome_mb_http_helper/manifest.json"):
        if not resource_path(rel).is_file():
            raise FileNotFoundError(f"Missing bundled resource: {rel}")
    print("SELF-TEST OK: PySide6, eight pages and bundled resources")
    return 0


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--lightshot-worker":
        _configure_worker_stdio()
        from features.lightshot_downloader.engine import main
        raise SystemExit(main(sys.argv[2:]))
    if len(sys.argv)>1 and sys.argv[1]=="--chatgpt-worker":
        _configure_worker_stdio()
        from features.chatgpt_checker import engine
        sys.argv=[sys.argv[0],*sys.argv[2:]]
        raise SystemExit(engine.main())
    if len(sys.argv) > 1 and sys.argv[1] == "--self-test":
        raise SystemExit(run_self_test())
    if len(sys.argv) > 1 and sys.argv[1] == "--perplexity-worker":
        _configure_worker_stdio()
        from features.perplexity_checker.gemini_flow import main
        raise SystemExit(main(sys.argv[2:]))
    if len(sys.argv) > 1 and sys.argv[1] == "--engine-worker":
        raise SystemExit(run_engine_worker())
    if len(sys.argv) > 1 and sys.argv[1] == "--faq-docx-worker":
        raise SystemExit(run_faq_docx_worker())
    if len(sys.argv) > 1 and sys.argv[1] == "--slug-map-worker":
        raise SystemExit(run_slug_map_worker())
    if len(sys.argv) > 1 and sys.argv[1] == "--doc-pdf-worker":
        raise SystemExit(run_doc_pdf_worker())
    if len(sys.argv) > 1 and sys.argv[1] == "--redirect-worker":
        raise SystemExit(run_redirect_worker())
    if len(sys.argv) > 1 and sys.argv[1] == "--grok-worker":
        _configure_worker_stdio()
        print("Module Grok đã được gỡ khỏi ToolSEO.")
        raise SystemExit(2)
    if len(sys.argv) > 1 and sys.argv[1] == "--gemini-worker":
        provider = sys.argv[1][2:].removesuffix('-worker')
        sys.argv.extend(['--providers', provider])
        raise SystemExit(run_gemini_grok_worker())
    if len(sys.argv) > 1 and sys.argv[1] == "--gemini-grok-worker":
        raise SystemExit(run_gemini_grok_worker())
    raise SystemExit(run_ui())
