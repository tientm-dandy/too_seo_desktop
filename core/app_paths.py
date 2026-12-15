from __future__ import annotations

import os
import sys
from pathlib import Path


APP_NAME = "GPT Keyword Checker"
ORG_NAME = "LocalTools"


def project_root() -> Path:
    """Return source root during development, or executable directory when frozen."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def default_workspace() -> Path:
    """Use Documents when possible so results are easy to find and writable."""
    home = Path.home()
    documents = home / "Documents"
    base = documents if documents.exists() else home
    return base / "Tool_SEO"


def default_chrome_user_data_dir() -> Path | None:
    local_app_data = os.getenv("LOCALAPPDATA", "").strip()
    if not local_app_data:
        return None
    path = Path(local_app_data) / "Google" / "Chrome" / "User Data"
    return path if path.exists() else None


def resource_path(relative_path: str) -> Path:
    """Resolve bundled/static resources in source mode and PyInstaller mode."""
    if getattr(sys, "_MEIPASS", None):
        return Path(sys._MEIPASS) / relative_path
    return project_root() / relative_path


def extension_install_dir() -> Path:
    """Return a selectable Chrome extension folder, copying it out of frozen EXE only when needed."""
    source = resource_path("chrome_mb_http_helper")
    if not (source / "manifest.json").is_file():
        raise FileNotFoundError(f"Không tìm thấy Chrome HTTP Helper: {source}")
    if not getattr(sys, "frozen", False):
        return source
    import shutil
    target = default_workspace() / "Chrome_HTTP_Helper"
    source_manifest = (source / "manifest.json").read_bytes()
    target_manifest = target / "manifest.json"
    if not target_manifest.exists() or target_manifest.read_bytes() != source_manifest:
        if target.exists():
            shutil.rmtree(target)
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copytree(source, target)
    return target


def ai_extension_install_dir() -> Path:
    """Expose the fifth-module extension without replacing v18.4 HTTP Helper."""
    source = resource_path("chrome_ai_helper")
    if not (source / "manifest.json").is_file():
        raise FileNotFoundError(f"Không tìm thấy Chrome Gemini/Grok Helper: {source}")
    if not getattr(sys, "frozen", False):
        return source
    import shutil
    target = default_workspace() / "Chrome_Gemini_Grok_Helper"
    source_manifest = (source / "manifest.json").read_bytes()
    target_manifest = target / "manifest.json"
    if not target_manifest.is_file() or target_manifest.read_bytes() != source_manifest:
        if target.exists():
            shutil.rmtree(target)
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copytree(source, target)
    return target
