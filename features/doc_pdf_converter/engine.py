"""Convert DOC/DOCX to PDF with Microsoft Word, based on the supplied to_pdf.py.

The conversion runs as an independent worker so an Office failure does not freeze
ToolSEO's Qt interface. No files in the source directory are modified.
"""
from __future__ import annotations

import argparse
from collections import Counter
from dataclasses import dataclass
import json
import os
from pathlib import Path
import sys
import time
import uuid
from typing import Callable

EVENT_PREFIX = "@@TOOLSEO_DOC_PDF@@"
SUPPORTED_SUFFIXES = frozenset({".doc", ".docx"})


def emit_event(event: str, **kwargs) -> None:
    print(EVENT_PREFIX + json.dumps({"event": event, **kwargs}, ensure_ascii=False), flush=True)


@dataclass(frozen=True)
class ConversionItem:
    source: Path
    destination: Path


@dataclass(frozen=True)
class ConversionStats:
    total: int = 0
    converted: int = 0
    skipped: int = 0
    failed: int = 0
    processed: int = 0
    stopped: bool = False


def find_documents(input_dir: Path, recursive: bool) -> list[Path]:
    """Find Word files, excluding Word's transient ~$ lock files."""
    candidates = input_dir.rglob("*") if recursive else input_dir.glob("*")
    return sorted(
        (path for path in candidates
         if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
         and not path.name.startswith("~$")),
        key=lambda path: str(path.relative_to(input_dir)).casefold(),
    )


def make_plan(input_dir: Path, output_dir: Path, recursive: bool) -> list[ConversionItem]:
    """Keep relative directories; disambiguate same-stem .doc and .docx.

    e.g. report.doc + report.docx -> report_doc.pdf + report_docx.pdf.
    Without a collision, use the intuitive report.docx -> report.pdf.
    """
    sources = find_documents(input_dir, recursive)
    base_keys = [str(path.relative_to(input_dir).with_suffix('.pdf')).casefold() for path in sources]
    counts = Counter(base_keys)
    reserved: set[str] = set()
    result: list[ConversionItem] = []

    for source, base_key in zip(sources, base_keys):
        relative = source.relative_to(input_dir)
        base = relative.with_suffix('.pdf')
        if counts[base_key] > 1:
            base = base.with_name(f"{relative.stem}_{relative.suffix[1:].lower()}.pdf")
        candidate = base
        suffix_number = 2
        while str(candidate).casefold() in reserved:
            candidate = base.with_name(f"{base.stem}_{suffix_number}.pdf")
            suffix_number += 1
        reserved.add(str(candidate).casefold())
        result.append(ConversionItem(source=source, destination=output_dir / candidate))
    return result


def _stop_requested(marker: Path | None) -> bool:
    return bool(marker is not None and marker.exists())


def _finish(stats: dict, stopped: bool = False) -> ConversionStats:
    result = ConversionStats(**stats, stopped=stopped)
    emit_event('finished', **result.__dict__)
    print(
        f"KẾT QUẢ: {result.converted} thành công, {result.skipped} bỏ qua, "
        f"{result.failed} lỗi / {result.total} file" + (" (ĐÃ DỪNG)" if stopped else ""),
        flush=True,
    )
    return result


def convert_directory(
    input_dir: Path | str,
    output_dir: Path | str,
    *,
    recursive: bool = True,
    overwrite: bool = False,
    stop_marker: Path | str | None = None,
    on_event: Callable[..., None] | None = None,
) -> ConversionStats:
    """Batch conversion; per-document errors do not abort the whole batch.

    Calls pythoncom.CoInitialize and Word DispatchEx in the *worker* process,
    never on the GUI thread. The temporary PDF is atomically moved into place
    only after Word exported it successfully.
    """
    src = Path(input_dir).expanduser().resolve()
    dest = Path(output_dir).expanduser().resolve()
    marker = Path(stop_marker) if stop_marker else None
    if not src.is_dir():
        raise ValueError(f"Không tìm thấy thư mục DOC/DOCX: {src}")
    if dest.exists() and not dest.is_dir():
        raise ValueError(f"Đích PDF không phải thư mục: {dest}")
    dest.mkdir(parents=True, exist_ok=True)

    plan = make_plan(src, dest, recursive)
    stats = {"total": len(plan), "converted": 0, "skipped": 0, "failed": 0, "processed": 0}
    notify = on_event or emit_event
    notify('started', total=len(plan), input_dir=str(src), output_dir=str(dest))
    print(f"Nguồn: {src}\nPDF: {dest}\nTìm thấy {len(plan)} tệp Word.", flush=True)

    if _stop_requested(marker):
        return _finish(stats, stopped=True)
    if not plan:
        return _finish(stats)

    def report(item: ConversionItem, state: str, message: str = "") -> None:
        stats["processed"] += 1
        stats[{"success": "converted", "skipped": "skipped", "error": "failed"}[state]] += 1
        notify('progress', index=stats['processed'], **stats,
               status=state, name=item.source.name,
               source=str(item.source), output=str(item.destination), message=message)
        lead = {"success": "THÀNH CÔNG", "skipped": "BỎ QUA", "error": "LỖI"}[state]
        print(f"[{stats['processed']}/{stats['total']}] {lead}: {item.source.name}"
              + (f" — {message}" if message else ""), flush=True)

    # Skip files before starting Word. Word is only started if conversions remain.
    pending = []
    for item in plan:
        if item.destination.is_file() and not overwrite:
            report(item, "skipped", "PDF đã tồn tại")
        else:
            pending.append(item)

    if not pending or _stop_requested(marker):
        return _finish(stats, stopped=_stop_requested(marker))

    if os.name != 'nt':
        raise RuntimeError('Chuyển DOC/DOCX bằng Microsoft Word yêu cầu Windows.')

    # Lazy imports allow offline plan/argument unit tests on non-Windows systems.
    import pythoncom  # type: ignore[import-not-found]
    import win32com.client as win32  # type: ignore[import-not-found]

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32.DispatchEx('Word.Application')
        word.Visible = False
        word.DisplayAlerts = 0
        # Disable document macros in an automated Word instance.
        try:
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        except Exception:
            pass
        for item in pending:
            if _stop_requested(marker):
                return _finish(stats, stopped=True)
            item.destination.parent.mkdir(parents=True, exist_ok=True)
            document = None
            # Use a temp target to avoid leaving corrupt partial PDFs on errors.
            temp_pdf = item.destination.parent / f".{item.destination.stem}.{uuid.uuid4().hex}.tmp.pdf"
            try:
                document = word.Documents.Open(
                    FileName=str(item.source),
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    ConfirmConversions=False,
                    UpdateLinks=0,
                )
                document.ExportAsFixedFormat(
                    OutputFileName=str(temp_pdf),
                    ExportFormat=17,  # wdExportFormatPDF
                    OpenAfterExport=False,
                )
                # Release Word's handle to the source before committing the PDF.
                document.Close(SaveChanges=False)
                document = None
                if not temp_pdf.is_file() or temp_pdf.stat().st_size == 0:
                    raise RuntimeError('Word không xuất được PDF hợp lệ (file rỗng/không tồn tại).')
                if item.destination.exists() and not overwrite:
                    report(item, 'skipped', 'PDF vừa được tạo bởi tiến trình khác')
                else:
                    os.replace(temp_pdf, item.destination)
                    report(item, 'success')
            except Exception as exc:
                report(item, 'error', f'{type(exc).__name__}: {exc}')
            finally:
                if document is not None:
                    try:
                        document.Close(SaveChanges=False)
                    except Exception:
                        pass
                try:
                    temp_pdf.unlink(missing_ok=True)
                except OSError:
                    pass
        return _finish(stats)
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception as exc:
                print(f"CẢNH BÁO: Không đóng được Word tự động: {exc}", flush=True)
        pythoncom.CoUninitialize()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='ToolSEO: Word DOC/DOCX to PDF')
    parser.add_argument('--input', required=True, help='Thư mục chứa DOC/DOCX')
    parser.add_argument('--output', required=True, help='Thư mục PDF đầu ra')
    parser.add_argument('--recursive', action='store_true', help='Quét thư mục con')
    parser.add_argument('--overwrite', action='store_true', help='Ghi đè PDF đã tồn tại')
    parser.add_argument('--stop-marker', default='', help='File đánh dấu yêu cầu dừng an toàn')
    args = parser.parse_args(argv)
    started = time.monotonic()
    try:
        result = convert_directory(args.input, args.output, recursive=args.recursive,
                                   overwrite=args.overwrite, stop_marker=args.stop_marker or None)
        print(f"Thời gian xử lý: {time.monotonic()-started:.1f}s", flush=True)
        return 130 if result.stopped else (1 if result.failed else 0)
    except Exception as exc:
        message = f"{type(exc).__name__}: {exc}"
        emit_event('error', message=message)
        print(f"LỖI CHUYỂN PDF: {message}", file=sys.stderr, flush=True)
        return 2


if __name__ == '__main__':
    raise SystemExit(main())
