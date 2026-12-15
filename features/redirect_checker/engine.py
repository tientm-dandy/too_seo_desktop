"""UI-facing worker for the original LRT Redirect Checker v9.

Keeps its HTML hop parser and browser/CDP logic untouched, while providing
per-run paths, incremental saves, stoppable batches and explicit 301 QA.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

EVENT_PREFIX = "__LRT_EVENT__"
RESULT_HEADERS = ["STT", "Link", "Final URL", "Final Status", "Chain", "Trạng thái", "Note"]
METADATA_SHEET = "_LRT_Internal"


def emit_event(event: str, **payload) -> None:
    print(EVENT_PREFIX + json.dumps({"event": event, **payload}, ensure_ascii=False), flush=True)


def unique_output_path(output_dir: Path, input_file: Path, tag: str | None = None) -> Path:
    """Never overwrite results from an earlier run."""
    output_dir = Path(output_dir)
    tag = tag or datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    stem = re.sub(r"[^\w.-]+", "_", input_file.stem, flags=re.UNICODE).strip("._") or "input"
    base = f"lrt_redirect_{stem}_{tag}"
    candidate = output_dir / (base + ".xlsx")
    counter = 2
    while candidate.exists():
        candidate = output_dir / f"{base}_{counter}.xlsx"
        counter += 1
    return candidate


def comparable_url(raw: str) -> str:
    """Compare destinations conservatively: preserve path, query and hostname."""
    value = str(raw or "").strip()
    if not value:
        return ""
    try:
        p = urlsplit(value)
        if p.scheme.lower() not in ("http", "https") or not p.hostname:
            return value.rstrip("/")
        hostname = p.hostname.lower()
        if ":" in hostname and not hostname.startswith("["):
            hostname = f"[{hostname}]"
        default_port = (p.scheme.lower() == "http" and p.port == 80) or (
            p.scheme.lower() == "https" and p.port == 443
        )
        port = f":{p.port}" if p.port and not default_port else ""
        netloc = hostname + port
        if p.username is not None:
            auth = p.username + (":" + p.password if p.password is not None else "")
            netloc = auth + "@" + netloc
        path = p.path.rstrip("/") or "/"
        return urlunsplit((p.scheme.lower(), netloc, path, p.query, ""))
    except (ValueError, TypeError):
        return value.rstrip("/")


def analyze_301(final_status: str, chain: str, expected_url: str = "", final_url: str = "") -> tuple[str, str, str]:
    """Return (has_301, quality, destination_match). Never equate plain 200 with 301."""
    codes = re.findall(r"(?<!\d)(?:META|[1-5]\d{2})(?!\d)", str(chain or ""), re.I)
    codes = [x.upper() for x in codes]
    has_301 = "301" in codes
    status = str(final_status or "").strip().upper()
    if status != "200":
        verdict = "Đích chưa trả về 200 / lỗi kiểm tra"
    elif not has_301:
        verdict = "Không có bước HTTP 301"
    else:
        verdict = "Đạt: 301 → 200"

    match = "Không kiểm tra"
    if expected_url:
        if not final_url:
            match = "Không xác định"
        elif comparable_url(final_url) == comparable_url(expected_url):
            match = "Khớp"
        else:
            match = "Không khớp"
        if match == "Không khớp" and verdict.startswith("Đạt"):
            verdict = "301 → 200 nhưng sai URL đích"
    return "Có" if has_301 else "Không", verdict, match


def build_result(core, source_url: str, final_url: str, final_status: str,
                 chain: str, expected: str = "", warnings=(), failed: bool = False) -> tuple[list, bool]:
    """Đúng 7 cột; lỗi đọc LRT phải tách khỏi lỗi redirect HTTP.

    Chỉ "Rồi" nếu LRT xác minh được và URL nguồn thực hiện HTTP 301
    (hop đầu) tới trang cuối 200; so khớp URL kỳ vọng khi đã cung cấp.
    """
    code = str(final_status or "").strip().upper()
    values = [x.strip().upper() for x in re.split(r"\s*(?:→|->)\s*", str(chain or "")) if x.strip()]
    warnings = [str(x).strip() for x in (warnings or []) if str(x).strip()]
    if code == "INVALID URL":
        status, note = "Có vấn đề", "URL không hợp lệ"
    elif warnings or failed or not code or not values or not str(final_url or "").strip() or values[-1] != code:
        status = "Cần xác minh LRT"
        note = "Cần xác minh LRT"
        if warnings:
            note += ": " + "; ".join(warnings[:2])[:210]
        elif failed:
            note += ": Lỗi khi đọc popup hoặc Chrome"
        else:
            note += ": Thiếu Final URL / Status / Chain hoặc dữ liệu không khớp"
    else:
        issues = []
        # Use the actual HTTP statuses, not the old v9 classify() that
        # deliberately accepts any 200 or the new v10 classify() whose
        # final_url argument can be missing from legacy module adapters.
        error_codes = list(dict.fromkeys(re.findall(r"(?<!\d)([45]\d{2})(?!\d)", str(chain or ""))))
        if re.fullmatch(r"[45]\d{2}", code) and code not in error_codes:
            error_codes.append(code)
        for error_code in error_codes:
            issues.append(f"Trả về {error_code}")
        if code == "200" and (not values or values[0] != "301"):
            issues.append("Không có bước HTTP 301")
        if code == "200" and any(x in {"META", "302", "303", "307", "308"} for x in values[:-1]):
            issues.append("Có bước redirect không phải HTTP 301")
        if code != "200" and not error_codes:
            issues.append("Final Status = " + code)
        if expected and comparable_url(final_url) != comparable_url(expected):
            issues.append("URL đích không khớp")
        status = "Có vấn đề" if issues else "Rồi"
        note = "; ".join(dict.fromkeys(issues))
    return [source_url, final_url, final_status, chain, status, note], status == "Rồi"


def write_row(ws, values: list) -> None:
    """Append precisely seven output columns in the user's LRT v9 format."""
    if len(values) != len(RESULT_HEADERS):
        raise ValueError(f"Sai số cột kết quả: {len(values)} (phải là 7).")
    row_idx = ws.max_row + 1
    for col, value in enumerate(values, 1):
        cell = ws.cell(row_idx, col, value)
        if col in (2, 3, 5, 7):
            cell.alignment = Alignment(vertical="top", wrap_text=(col in (5, 7)))
        if col == 6 and value == "Có vấn đề":
            cell.fill = PatternFill("solid", fgColor="FCE8E6")
        if col == 6 and value == "Cần xác minh LRT":
            cell.fill = PatternFill("solid", fgColor="FFF1DD")
        if col == 7 and value:
            cell.fill = PatternFill("solid", fgColor="FFF1DD")


def setup_visible_sheet(ws) -> None:
    """Match the sample workbook (A:G only, one-row header, frozen header)."""
    for col, title in enumerate(RESULT_HEADERS, 1):
        c = ws.cell(1, col, title)
        c.font = Font(bold=True)
    for col, width in {"A": 10, "B": 70, "C": 70, "D": 16, "E": 40,
                       "F": 18, "G": 38}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(1, ws.max_row)}"


def add_metadata(workbook, tasks: list[tuple[int, str, str]],
                 input_rows: dict[int, int]) -> None:
    """Very-hidden resume manifest: *visible* output remains exactly A:G.

    Track the entire input mapping, not only completed URLs, so row insertions
    and destination edits cannot silently corrupt a resumed batch.
    """
    if METADATA_SHEET in workbook.sheetnames:
        del workbook[METADATA_SHEET]
    meta = workbook.create_sheet(METADATA_SHEET)
    meta.append(["STT", "URL nguồn", "URL đích kỳ vọng", "Hàng nguồn"])
    for stt, url, expected in tasks:
        meta.append([stt, url, expected, input_rows[stt]])
    meta.sheet_state = "veryHidden"


def get_metadata(workbook) -> dict[int, tuple[str, str, int]] | None:
    if METADATA_SHEET not in workbook.sheetnames:
        return None
    ws = workbook[METADATA_SHEET]
    found = {}
    for stt, url, expected, origin in ws.iter_rows(min_row=2, max_col=4, values_only=True):
        if stt is None:
            continue
        stt = int(stt)
        if stt in found:
            raise ValueError(f"Dữ liệu ẩn trùng STT {stt}.")
        found[stt] = (str(url or ""), str(expected or ""), int(origin))
    return found


def existing_quality(ws) -> tuple[int, int]:
    good = bad = 0
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value is None:
            continue
        if ws.cell(row, 6).value == "Rồi" and not ws.cell(row, 7).value:
            good += 1
        else:
            bad += 1
    return good, bad


def run_batch(
    input_file: Path,
    output_dir: Path,
    *,
    start_row: int = 1,
    url_column: int = 1,
    expected_column: int = 0,
    profile_dir: Path | None = None,
    stop_file: Path | None = None,
    save_every: int = 5,
    core=None,
    resume_output: Path | None = None,
    parallel_workers: int = 1,
    selected_profile_keys: list[str] | None = None,
    execution_mode: str = "windows",
    stt_column: int = 0,
    chrome_hwnd: int = 0,
    lrt_hotkey: str = "ctrl+shift+y",
    navigate_wait: float = 3.5,
    http_launch_gap_seconds: float = 0,
) -> dict:
    """Scan the input and export a new XLSX. `core` is injectable for tests."""
    if core is None:
        from . import http_core as core
    source = Path(input_file).expanduser().resolve()
    output_dir = Path(output_dir).expanduser().resolve()
    if not source.is_file() or source.suffix.lower() != ".xlsx":
        raise ValueError(f"Không tìm thấy file Excel .xlsx: {source}")
    if start_row < 1 or url_column < 1 or expected_column < 0 or stt_column < 0:
        raise ValueError("Hàng bắt đầu / cột URL không hợp lệ.")
    if not isinstance(parallel_workers, int) or not 1 <= parallel_workers <= 10:
        raise ValueError("Số Chrome đồng thời phải là số nguyên từ 1 đến 10.")
    if execution_mode != "mb_extension":
        raise ValueError("Module này sử dụng HTTP Helper trong Chrome đang mở; chọn chế độ HTTP Helper.")
    if stt_column and (stt_column == url_column or stt_column == expected_column):
        raise ValueError("Cột STT phải khác cột URL cũ và URL đích kỳ vọng.")
    # Explicitly chosen Chrome users are never replaced by automatic fallback.
    selected_choices = None
    if selected_profile_keys is not None:
        from .profile_selection import select_profile_choices
        required_profiles = 1 if execution_mode in ("tabs", "attached", "mb_extension") else parallel_workers
        if len(selected_profile_keys) != required_profiles:
            raise ValueError(
                f"Phải tích đúng số profile: chế độ {execution_mode} yêu cầu {required_profiles} profile, "
                f"nhưng đã tích {len(selected_profile_keys)}."
            )
        selected_choices = select_profile_choices(selected_profile_keys, profile_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    if profile_dir is not None:
        core.PROFILE_ROOT = Path(profile_dir).expanduser().absolute()
    core.DEBUG_DIR = output_dir / "lrt_debug"


    input_wb = load_workbook(source, read_only=False, data_only=False)
    try:
        sheet = input_wb.active
        tasks = []
        input_rows = {}
        for row_number in range(start_row, sheet.max_row + 1):
            raw = core.get_url_from_cell(sheet.cell(row_number, url_column))
            if not raw:
                continue
            expected = ""
            if expected_column:
                expected = core.get_url_from_cell(sheet.cell(row_number, expected_column)) or ""
                if expected:
                    expected = core.normalize_input_url(expected)
            if stt_column:
                stt_raw = sheet.cell(row_number, stt_column).value
                if isinstance(stt_raw, bool) or stt_raw is None:
                    raise ValueError(f"STT trống/không hợp lệ ở hàng {row_number}.")
                try:
                    stt = int(stt_raw)
                except (ValueError, TypeError, OverflowError) as exc:
                    raise ValueError(f"STT không phải số nguyên ở hàng {row_number}: {stt_raw!r}") from exc
                if str(stt_raw).strip() != str(stt) and not (isinstance(stt_raw, float) and stt_raw.is_integer()):
                    raise ValueError(f"STT không phải số nguyên ở hàng {row_number}: {stt_raw!r}")
                if stt <= 0:
                    raise ValueError(f"STT ở hàng {row_number} phải lớn hơn 0.")
                if stt in input_rows:
                    raise ValueError(f"STT {stt} bị trùng ở hàng {input_rows[stt]} và {row_number}.")
            else:
                stt = len(tasks) + 1  # Tự đánh STT nếu đầu vào không có cột STT.
            tasks.append((stt, core.normalize_input_url(raw), expected))
            input_rows[stt] = row_number
    finally:
        input_wb.close()

    if not tasks:
        raise ValueError("Không có URL trong cột đã chọn. Hãy kiểm tra file và hàng bắt đầu.")

    if resume_output is not None:
        resume_output = Path(resume_output).expanduser().resolve()
        if not resume_output.is_file() or resume_output.suffix.lower() != ".xlsx":
            raise ValueError("File kết quả để tiếp tục không tồn tại.")
        core.OUTPUT_FILE = str(resume_output)
        output_wb = load_workbook(resume_output)
        if "LRT Redirect Check" not in output_wb.sheetnames:
            output_wb.close()
            raise ValueError("File tiếp tục không phải kết quả của LRT Redirect Checker.")
        output_ws = output_wb["LRT Redirect Check"]
        if [output_ws.cell(1, i).value for i in range(1, 8)] != RESULT_HEADERS:
            output_wb.close()
            raise ValueError("7 cột đầu của file tiếp tục không đúng mẫu LRT.")
    else:
        core.OUTPUT_FILE = str(unique_output_path(output_dir, source))
        output_wb, output_ws = core.create_output()
        # Always keep our output contract independent of future v9 changes.
        if [output_ws.cell(1, i).value for i in range(1, 8)] != RESULT_HEADERS:
            output_wb.close()
            raise ValueError("Header của LRT gốc không tương thích mẫu 7 cột.")
        add_metadata(output_wb, tasks, input_rows)

    # Backward compatibility: safely migrate old 11-column batch checkpoints.
    metadata = get_metadata(output_wb)
    legacy_rows = output_ws.max_column >= 11 and [output_ws.cell(1, i).value for i in range(8, 12)] == [
        "Có 301?", "Đánh giá 301", "URL đích kỳ vọng", "Khớp URL đích?",
    ]
    task_by_stt = {stt: (url, expected) for stt, url, expected in tasks}
    source_to_stt = {row: stt for stt, row in input_rows.items()}
    if metadata is not None:
        wanted = {stt: (url, expected, input_rows[stt]) for stt, url, expected in tasks}
        if metadata != wanted:
            output_wb.close()
            raise ValueError("Excel nguồn hoặc URL đích đã thay đổi so với file kết quả. Hãy chạy mới.")
    elif resume_output is not None:
        if expected_column and not legacy_rows:
            output_wb.close()
            raise ValueError("File 7 cột cũ không lưu mapping URL đích. Không thể chạy tiếp an toàn khi chọn URL kỳ vọng; hãy chạy mới.")
        # Legacy files may use physical Excel row numbers as STT. Require URL
        # match before converting those identifiers to the new 1..N scheme.
        mapped = set()
        for row in range(2, output_ws.max_row + 1):
            raw_stt = output_ws.cell(row, 1).value
            if raw_stt is None:
                continue
            try:
                old_stt = int(raw_stt)
            except (ValueError, TypeError):
                output_wb.close()
                raise ValueError(f"STT không hợp lệ tại dòng {row}.")
            old_url = str(output_ws.cell(row, 2).value or "")
            stt = old_stt if old_stt in task_by_stt and task_by_stt[old_stt][0] == old_url else source_to_stt.get(old_stt)
            if stt not in task_by_stt or task_by_stt[stt][0] != old_url or stt in mapped:
                output_wb.close()
                raise ValueError(f"Dòng {old_stt} không khớp Excel nguồn hoặc bị trùng; không thể chạy tiếp.")
            if legacy_rows and str(output_ws.cell(row, 10).value or "") != task_by_stt[stt][1]:
                output_wb.close()
                raise ValueError(f"URL đích tại dòng {old_stt} đã thay đổi; không thể chạy tiếp.")
            mapped.add(stt)
            output_ws.cell(row, 1).value = stt
        add_metadata(output_wb, tasks, input_rows)
    if legacy_rows:
        # Compact the existing sheet in place, keeping rows, notes and styles.
        # Re-evaluate old QA so a direct 200 never remains erroneously 'Rồi'.
        for row in range(2, output_ws.max_row + 1):
            if output_ws.cell(row, 1).value is None:
                continue
            stt = int(output_ws.cell(row, 1).value)
            source_url = str(output_ws.cell(row, 2).value or "")
            final_url = str(output_ws.cell(row, 3).value or "")
            final_status = str(output_ws.cell(row, 4).value or "")
            chain = str(output_ws.cell(row, 5).value or "")
            expected = task_by_stt[stt][1]
            warnings = ["trace"] if output_ws.cell(row, 9).value == "Cần xác minh trace LRT" else []
            fields, _ = build_result(core, source_url, final_url, final_status, chain, expected, warnings)
            for col, value in enumerate(fields, 2):
                output_ws.cell(row, col).value = value
        output_ws.delete_cols(8, output_ws.max_column - 7)
    # Remove unknown trailing QA columns too, preserving exact visible A:G.
    elif output_ws.max_column > 7:
        output_ws.delete_cols(8, output_ws.max_column - 7)
    setup_visible_sheet(output_ws)

    existing = {}
    for row in range(2, output_ws.max_row + 1):
        raw_stt = output_ws.cell(row, 1).value
        if raw_stt is None:
            continue
        try:
            stt = int(raw_stt)
        except (ValueError, TypeError):
            output_wb.close()
            raise ValueError(f"STT không hợp lệ tại dòng {row}.")
        if stt in existing:
            output_wb.close()
            raise ValueError(f"File kết quả trùng STT {stt} - không thể tiếp tục an toàn.")
        if stt not in task_by_stt or str(output_ws.cell(row, 2).value or "") != task_by_stt[stt][0]:
            output_wb.close()
            raise ValueError(f"STT {stt} đã thay đổi URL nguồn; hãy chạy mới.")
        existing[stt] = True

    # Retry unresolved LRT checks on RESUME; remove stale rows before scanning.
    # Existing completed/HTTP-error rows are kept; unverified rows will be
    # regenerated in-place through normal 7-column writer and re-sorted.
    unresolved_rows = [row for row in range(2, output_ws.max_row + 1)
                       if str(output_ws.cell(row, 6).value or "").strip() in {"Cần xác minh LRT", "Cần xác minh HTTP"}]
    for row in reversed(unresolved_rows):
        stt = int(output_ws.cell(row, 1).value)
        existing.pop(stt, None)
        output_ws.delete_rows(row, 1)
    output_wb.save(core.OUTPUT_FILE)

    total = len(tasks)
    pending_tasks = [(stt, url, expected) for stt, url, expected in tasks if stt not in existing]
    scanned = len(existing)
    good, bad = existing_quality(output_ws)
    errors = 0
    if execution_mode == "mb_extension":
        from .mb_http_runner import run_mb_http_batch
        try:
            return run_mb_http_batch(
                core=core, tasks=tasks, pending_tasks=pending_tasks,
                output_wb=output_wb, output_ws=output_ws,
                stop_file=stop_file, max_tabs=parallel_workers,
                total=total, scanned=scanned, good=good, bad=bad,
                errors=errors, selected_choices=selected_choices,
                launch_gap_seconds=http_launch_gap_seconds,
            )
        finally:
            output_wb.close()
    raise RuntimeError("HTTP Helper chưa trả về kết quả (chế độ Mac).")


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="LRT Redirect Checker - Tool SEO")
    parser.add_argument("input", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--start-row", type=int, default=1)
    parser.add_argument("--url-column", type=int, default=1)
    parser.add_argument("--expected-column", type=int, default=0)
    parser.add_argument("--stt-column", type=int, default=0)
    parser.add_argument("--execution-mode", choices=["mb_extension"], default="mb_extension")
    parser.add_argument("--chrome-hwnd", type=int, default=0)
    parser.add_argument("--lrt-hotkey", default="ctrl+shift+y")
    parser.add_argument("--navigate-wait", type=float, default=3.5)
    parser.add_argument("--http-launch-gap-seconds", type=float, default=0.0,
                        help="Chế độ HTTP Helper: giãn cách bắt đầu URL mới (0 để mở đồng thời)")
    parser.add_argument("--profile-dir", type=Path)
    parser.add_argument("--stop-file", type=Path)
    parser.add_argument("--resume-output", type=Path)
    parser.add_argument("--selected-profiles", default=None,
                        help="Danh sách key profile đã tích, ngăn cách dấu phẩy")
    parser.add_argument("--parallel-workers", type=int, default=1, choices=range(1, 11),
                        metavar="{1..10}", help="Số Chrome đồng thời: 1 đến 10")
    args = parser.parse_args(argv)
    try:
        report = run_batch(
            args.input, args.output_dir, start_row=args.start_row,
            url_column=args.url_column, expected_column=args.expected_column,
            profile_dir=args.profile_dir, stop_file=args.stop_file,
            resume_output=args.resume_output, parallel_workers=args.parallel_workers,
            selected_profile_keys=(args.selected_profiles.split(',')
                                   if args.selected_profiles is not None else None),
            execution_mode=args.execution_mode, stt_column=args.stt_column,
            chrome_hwnd=args.chrome_hwnd, lrt_hotkey=args.lrt_hotkey,
            navigate_wait=args.navigate_wait,
            http_launch_gap_seconds=args.http_launch_gap_seconds,
        )
        return 3 if report.get("setup_required") else (2 if report.get("incomplete") else 0)
    except Exception as exc:
        emit_event("error", message=str(exc))
        import traceback
        traceback.print_exc()
        return 2


if __name__ == "__main__":
    sys.exit(main())
