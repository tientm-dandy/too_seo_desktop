"""Durable per-check progress, independent of browser and workbook lifetime."""
from dataclasses import asdict
import json
import os
from pathlib import Path
import tempfile
from zipfile import BadZipFile
from openpyxl import load_workbook
from urllib.parse import urlparse


def successful(result):
    if result.status not in {"Xuất hiện", "Không xuất hiện"} or result.error:
        return False
    url = urlparse(str(result.image_url or ""))
    if url.scheme in {"http", "https"} and url.hostname and url.path.strip("/"):
        return True
    if result.screenshot_path:
        try:
            from PIL import Image
            with Image.open(result.screenshot_path) as picture:
                picture.verify()
            return True
        except (OSError, ValueError):
            pass
    return False


CHECKPOINT_SHEET = "_ChatGPT_Resume"


def save_workbook(workbook, output_path):
    """Commit visible report and its embedded checkpoint together."""
    state = getattr(workbook, "_gpt_resume_state", None)
    if state is not None:
        from .rate_assurance import write_report_sheets
        write_report_sheets(workbook, state)
        if CHECKPOINT_SHEET in workbook.sheetnames:
            del workbook[CHECKPOINT_SHEET]
        sheet = workbook.create_sheet(CHECKPOINT_SHEET)
        sheet.sheet_state = "veryHidden"
        payload = json.dumps(state.payload(), ensure_ascii=False, default=str)
        for offset in range(0, len(payload), 30000):
            cell = sheet.cell(offset // 30000 + 1, 1, payload[offset:offset + 30000])
            cell.data_type = "s"
    output_path = Path(output_path)
    fd, temporary = tempfile.mkstemp(prefix=".gpt-excel-", suffix=".xlsx", dir=output_path.parent)
    os.close(fd)
    try:
        workbook.save(temporary)
        os.replace(temporary, output_path)
    finally:
        Path(temporary).unlink(missing_ok=True)


class RunState:
    def __init__(self, directory, config, excel_name, results=None):
        self.directory = Path(directory).resolve()
        self.config = config
        self.excel_name = excel_name
        self.results = results if results is not None else []
        self.assurance = None
        self.history = []

    def payload(self):
        return {"version": 1, "config": self.config, "excel_name": self.excel_name,
                "results": [asdict(r) for r in self.results],
                "assurance": self.assurance, "history": self.history}

    def save(self):
        self.directory.mkdir(parents=True, exist_ok=True)
        payload = self.payload()
        fd, temporary = tempfile.mkstemp(prefix=".resume-", suffix=".tmp", dir=self.directory)
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as stream:
                json.dump(payload, stream, ensure_ascii=False,
                          default=lambda value: str(value) if isinstance(value, Path) else value)
                stream.flush()
                os.fsync(stream.fileno())
            os.replace(temporary, self.directory / "resume.json")
        finally:
            Path(temporary).unlink(missing_ok=True)

    @classmethod
    def load(cls, directory, expected_config=None, result_type=None):
        selected = Path(directory).expanduser().resolve()
        directory = selected.parent if selected.suffix.lower() == ".xlsx" else selected
        try:
            if selected.suffix.lower() == ".xlsx":
                if not selected.is_file():
                    raise ValueError("Không tìm thấy Resume Excel.")
                book = load_workbook(selected, read_only=True, data_only=False)
                try:
                    if CHECKPOINT_SHEET in book.sheetnames:
                        data = json.loads("".join(str(row[0] or "") for row in
                            book[CHECKPOINT_SHEET].iter_rows(min_col=1, max_col=1, values_only=True)))
                    else:
                        # Compatibility with the previous JSON-based release.
                        data = json.loads((directory / "resume.json").read_text(encoding="utf-8"))
                        if data.get("excel_name") != selected.name:
                            raise ValueError("Checkpoint không thuộc Excel đã chọn.")
                finally:
                    book.close()
                data["excel_name"] = selected.name
            else:
                data = json.loads((directory / "resume.json").read_text(encoding="utf-8"))
            if data["version"] != 1:
                raise ValueError("Phiên bản checkpoint không được hỗ trợ.")
            config = data["config"]
            for key in ("prompts", "keywords", "domains"):
                if not isinstance(config[key], list) or not all(isinstance(v, str) for v in config[key]):
                    raise ValueError("Danh sách cấu hình không hợp lệ.")
            if not config["prompts"] or not config["keywords"]:
                raise ValueError("Checkpoint thiếu prompt/keyword.")
            checks = config["checks_per_prompt"]
            if type(checks) is not int or checks < 1:
                raise ValueError("Số lần check không hợp lệ.")
            if expected_config is not None and config != expected_config:
                raise ValueError("Prompt, keyword, website hoặc số lần check khác lượt chạy gốc.")
            excel = data["excel_name"]
            if not isinstance(excel, str) or Path(excel).name != excel or not excel.endswith(".xlsx"):
                raise ValueError("Tên file Excel không hợp lệ.")
            if result_type is None:
                from .engine import SearchResult
                result_type = SearchResult
            results = []
            seen = set()
            for raw in data["results"]:
                row = dict(raw)
                index = row["index"]
                if type(index) is not int or not 1 <= index <= len(config["prompts"]) * checks or index in seen:
                    raise ValueError("Chỉ số check bị trùng hoặc không hợp lệ.")
                prompt_index, check_index = divmod(index - 1, checks)
                if (row["prompt_index"] != prompt_index + 1 or row["check_index"] != check_index + 1
                        or row["prompt"] != config["prompts"][prompt_index]
                        or row["keywords"] != config["keywords"]):
                    raise ValueError("Kết quả không khớp prompt/check gốc.")
                if row.get("screenshot_path"):
                    row["screenshot_path"] = Path(row["screenshot_path"])
                results.append(result_type(**row))
                seen.add(index)
            state = cls(directory, config, excel, sorted(results, key=lambda r: r.index))
            state.assurance = data.get('assurance')
            state.history = data.get('history', [])
            if (state.assurance is not None and not isinstance(state.assurance, dict)) or not isinstance(state.history, list):
                raise ValueError('Lịch sử đảm bảo tỷ lệ không hợp lệ.')
            return state
        except (OSError, ValueError, TypeError, KeyError, AttributeError, BadZipFile) as error:
            raise ValueError(f"Không đọc được checkpoint Resume (Excel cần dữ liệu checkpoint hoặc resume.json đi kèm đúng file): {error}") from error
