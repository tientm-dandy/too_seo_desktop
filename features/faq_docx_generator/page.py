from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import project_root, resource_path
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore


EVENT_PREFIX = "@@FAQ_EVENT@@"


class PathPicker(QWidget):
    def __init__(
        self,
        mode: str,
        file_filter: str = "",
        sample_path: str | None = None,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.mode = mode
        self.file_filter = file_filter
        self.sample_path = sample_path
        self.edit = QLineEdit()
        self.button = QPushButton("Chọn…")
        self.button.setFixedWidth(80)
        self.button.clicked.connect(self._browse)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        layout.addWidget(self.edit, 1)
        layout.addWidget(self.button)

        self.sample_button: QPushButton | None = None
        if self.sample_path:
            self.sample_button = QPushButton("Mẫu")
            self.sample_button.setObjectName("SampleButton")
            self.sample_button.setFixedWidth(48)
            self.sample_button.setToolTip("Mở file mẫu")
            self.sample_button.clicked.connect(self._open_sample)
            layout.addWidget(self.sample_button)

    def text(self) -> str:
        return self.edit.text().strip()

    def setText(self, value: str) -> None:
        self.edit.setText(value)

    def _browse(self) -> None:
        initial = self.text() or str(Path.home())
        if self.mode == "dir":
            value = QFileDialog.getExistingDirectory(self, "Chọn thư mục", initial)
        else:
            value, _ = QFileDialog.getOpenFileName(
                self, "Chọn file", initial, self.file_filter
            )
        if value:
            self.edit.setText(value)

    def _open_sample(self) -> None:
        if not self.sample_path:
            return
        sample = resource_path(self.sample_path)
        if not sample.exists():
            QMessageBox.warning(self, "Không tìm thấy file mẫu", f"Không tìm thấy:\n{sample}")
            return
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(sample))):
            QMessageBox.warning(self, "Không mở được file mẫu", f"Không thể mở:\n{sample}")


class FaqDocxGeneratorPage(QWidget):
    """GUI wrapper for create_faq_docs_from_excel_final.py logic."""

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.settings = SettingsStore()
        self.runner = EngineProcessRunner(self)
        self.latest_result_excel: Path | None = None
        self.output_dir: Path | None = None
        self.total_jobs = 0
        self.completed_jobs = 0
        self.ok_count = 0
        self.error_count = 0
        self._finished_event_seen = False
        self._paused = False
        self._stop_marker: Path | None = None

        self._log_file_path: Path | None = None
        self._log_offset = 0
        self._log_buffer = b""
        self._file_log_mode = False
        self._poll_timer = QTimer(self)
        self._poll_timer.setInterval(150)
        self._poll_timer.timeout.connect(self._poll_worker_log)

        self._build_ui()
        self._connect_runner()
        self._load_settings()
        self._update_buttons()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 18)
        root.setSpacing(12)

        title_row = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel("FAQ DOCX Generator")
        title.setObjectName("PageTitle")
        subtitle = QLabel(
            "Tạo hàng loạt file FAQ ChatGPT DOCX từ Excel, template Word và link ảnh ibb.co/prnt.sc."
        )
        subtitle.setObjectName("MutedText")
        title_box.addWidget(title)
        title_box.addWidget(subtitle)
        title_row.addLayout(title_box, 1)
        self.status_label = QLabel("Sẵn sàng")
        self.status_label.setObjectName("StatusPill")
        title_row.addWidget(self.status_label, 0, Qt.AlignTop)
        root.addLayout(title_row)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        splitter.addWidget(self._build_settings_panel())
        splitter.addWidget(self._build_monitor_panel())
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([450, 780])
        root.addWidget(splitter, 1)

    def _build_settings_panel(self) -> QWidget:
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(10)

        self.files_group = QGroupBox("Dữ liệu đầu vào")
        form = QFormLayout(self.files_group)
        self.excel_picker = PathPicker(
            "file",
            "Excel (*.xlsx *.xlsm)",
            "samples/faq_docx_generator/Mau_Input_FAQ.xlsx",
        )
        self.template_picker = PathPicker(
            "file",
            "Word template (*.docx)",
            "samples/faq_docx_generator/Mau_Template_FAQ.docx",
        )
        self.output_picker = PathPicker("dir")
        form.addRow("Excel", self.excel_picker)
        form.addRow("Template DOCX", self.template_picker)
        form.addRow("Output", self.output_picker)
        layout.addWidget(self.files_group)

        self.options_group = QGroupBox("Thiết lập xử lý")
        options = QFormLayout(self.options_group)

        self.workers_spin = QSpinBox()
        self.workers_spin.setRange(1, 5)
        self.workers_spin.setValue(2)
        self.workers_spin.setToolTip("Số ảnh tải đồng thời trong mỗi job.")

        self.per_retry_spin = QSpinBox()
        self.per_retry_spin.setRange(1, 10)
        self.per_retry_spin.setValue(2)
        self.per_retry_spin.setToolTip("Số lần thử tải lại cho từng ảnh bị lỗi.")

        self.failed_round_spin = QSpinBox()
        self.failed_round_spin.setRange(0, 10)
        self.failed_round_spin.setValue(1)
        self.failed_round_spin.setToolTip(
            "Sau vòng tải chính, thử lại riêng nhóm ảnh vẫn lỗi bao nhiêu vòng."
        )

        self.retry_delay_spin = QSpinBox()
        self.retry_delay_spin.setRange(0, 60)
        self.retry_delay_spin.setValue(2)
        self.retry_delay_spin.setSuffix(" s")
        self.retry_delay_spin.setToolTip(
            "Thời gian chờ cơ sở giữa các lần retry. Lần retry sau có thể chờ lâu hơn."
        )

        self.exact_count_checkbox = QCheckBox(
            "Bắt buộc số link = số vị trí ảnh trong template"
        )
        self.exact_count_checkbox.setChecked(True)
        self.exact_count_checkbox.setToolTip(
            "Bật: mỗi dòng Excel phải có đúng số link bằng số ảnh mẫu trong DOCX. "
            "Tắt: cho phép ít link hơn và chỉ thay các ảnh đầu tiên."
        )

        self.request_interval_spin = QSpinBox()
        self.request_interval_spin.setRange(0, 30)
        self.request_interval_spin.setValue(1)
        self.request_interval_spin.setSuffix(" s")
        self.request_interval_spin.setToolTip(
            "Khoảng cách tối thiểu giữa các request đến ibb.co/prnt.sc; "
            "1–2 giây an toàn hơn khi gặp giới hạn."
        )

        self.cache_checkbox = QCheckBox("Lưu cache ảnh: không tải lại ảnh đã có")
        self.cache_checkbox.setChecked(True)
        self.cleanup_cache_checkbox = QCheckBox("Tự xóa cache ảnh sau khi tất cả DOCX hoàn thành")
        self.cleanup_cache_checkbox.setChecked(True)
        self.cleanup_cache_checkbox.setToolTip(
            "Xóa ảnh tạm khi toàn bộ DOCX tạo thành công. "
            "Nếu dừng/Timeout/429 hoặc có DOCX lỗi, giữ cache để Resume."
        )
        self.cache_max_spin = QSpinBox()
        self.cache_max_spin.setRange(64, 16384)
        self.cache_max_spin.setValue(1024)
        self.cache_max_spin.setSuffix(" MB")
        self.cache_max_spin.setToolTip("Giới hạn dung lượng cache trên đĩa; ảnh cũ được xóa dần khi đạt ngưỡng.")
        self.resume_checkbox = QCheckBox("Resume: bỏ qua DOCX đã tạo thành công")
        self.resume_checkbox.setChecked(True)

        options.addRow("Tải song song", self.workers_spin)
        options.addRow("Retry / ảnh", self.per_retry_spin)
        options.addRow("Retry vòng lỗi", self.failed_round_spin)
        options.addRow("Delay retry", self.retry_delay_spin)
        options.addRow("Giãn mỗi request", self.request_interval_spin)
        options.addRow("", self.cache_checkbox)
        options.addRow("Giới hạn cache", self.cache_max_spin)
        options.addRow("", self.cleanup_cache_checkbox)
        options.addRow("", self.resume_checkbox)
        options.addRow("", self.exact_count_checkbox)
        layout.addWidget(self.options_group)

        note = QLabel(
            "Excel: dòng 1 = tiêu đề cột; dữ liệu luôn bắt đầu từ dòng 2. "
            "Cột A = tiêu đề file; cột B = danh sách link ibb.co/prnt.sc. "
            "Kết quả được ghi vào cột C/D/E của file *_doc_result.xlsx; input gốc không bị ghi đè."
        )
        note.setObjectName("MutedText")
        note.setWordWrap(True)
        layout.addWidget(note)

        buttons = QHBoxLayout()
        self.start_button = QPushButton("▶  Bắt đầu")
        self.start_button.setObjectName("PrimaryButton")
        self.start_button.setMinimumHeight(42)
        self.start_button.clicked.connect(self.start_run)
        self.stop_button = QPushButton("■  Dừng")
        self.stop_button.setMinimumHeight(38)
        self.stop_button.clicked.connect(self.stop_run)
        buttons.addWidget(self.start_button, 2)
        buttons.addWidget(self.stop_button, 1)
        layout.addLayout(buttons)

        open_row = QHBoxLayout()
        self.open_output_button = QPushButton("Mở output")
        self.open_result_button = QPushButton("Mở Excel kết quả")
        self.open_output_button.clicked.connect(self.open_output)
        self.open_result_button.clicked.connect(self.open_result_excel)
        open_row.addWidget(self.open_output_button)
        open_row.addWidget(self.open_result_button)
        layout.addLayout(open_row)

        layout.addStretch(1)
        return panel

    def _build_monitor_panel(self) -> QWidget:
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(8, 0, 0, 0)
        layout.setSpacing(10)

        summary = QHBoxLayout()
        self.total_label = QLabel("Job: 0")
        self.ok_label = QLabel("OK: 0")
        self.error_label = QLabel("Lỗi: 0")
        for label in (self.total_label, self.ok_label, self.error_label):
            label.setObjectName("StatusPill")
            summary.addWidget(label)
        summary.addStretch(1)
        layout.addLayout(summary)

        self.progress = QProgressBar()
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.progress.setFormat("0 / 0")
        layout.addWidget(self.progress)

        self.current_label = QLabel("Chưa chạy")
        self.current_label.setObjectName("MutedText")
        layout.addWidget(self.current_label)

        self.result_table = QTableWidget(0, 6)
        self.result_table.setHorizontalHeaderLabels(
            ["Job", "Dòng", "Tiêu đề", "Link", "Trạng thái", "DOCX"]
        )
        self.result_table.setAlternatingRowColors(True)
        self.result_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.result_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.result_table.verticalHeader().setVisible(False)
        header = self.result_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.Stretch)
        header.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.Stretch)
        self.result_table.doubleClicked.connect(self._open_selected_docx)
        layout.addWidget(self.result_table, 3)

        log_group = QGroupBox("Log")
        log_layout = QVBoxLayout(log_group)
        self.log_edit = QPlainTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setMaximumBlockCount(5000)
        log_layout.addWidget(self.log_edit)
        layout.addWidget(log_group, 2)
        return panel

    def _connect_runner(self) -> None:
        self.runner.output_line.connect(self._handle_output_line)
        self.runner.started.connect(self._on_process_started)
        self.runner.finished.connect(self._on_process_finished)

    @staticmethod
    def _as_bool(value, default: bool) -> bool:
        if value is None:
            return default
        return str(value).lower() in {"1", "true", "yes", "on"}

    def _load_settings(self) -> None:
        default_output = Path.home() / "Documents" / "FAQ_ChatGPT_Docs"
        self.excel_picker.setText(str(self.settings.value("faq_excel", "") or ""))
        self.template_picker.setText(str(self.settings.value("faq_template", "") or ""))
        self.output_picker.setText(
            str(self.settings.value("faq_output", str(default_output)) or default_output)
        )
        self.workers_spin.setValue(int(self.settings.value("faq_workers", 2)))
        self.per_retry_spin.setValue(int(self.settings.value("faq_per_retry", 2)))
        self.failed_round_spin.setValue(int(self.settings.value("faq_failed_round", 1)))
        self.retry_delay_spin.setValue(int(self.settings.value("faq_retry_delay", 2)))
        self.exact_count_checkbox.setChecked(
            self._as_bool(self.settings.value("faq_exact_count", True), True)
        )
        self.request_interval_spin.setValue(int(self.settings.value("faq_request_interval", 1)))
        self.cache_checkbox.setChecked(self._as_bool(self.settings.value("faq_image_cache", True), True))
        self.cleanup_cache_checkbox.setChecked(self._as_bool(self.settings.value("faq_clear_cache_success", True), True))
        self.cache_max_spin.setValue(int(self.settings.value("faq_cache_max_mb", 1024)))
        self.resume_checkbox.setChecked(self._as_bool(self.settings.value("faq_resume", True), True))

    def _save_settings(self) -> None:
        self.settings.set_value("faq_excel", self.excel_picker.text())
        self.settings.set_value("faq_template", self.template_picker.text())
        self.settings.set_value("faq_output", self.output_picker.text())
        self.settings.set_value("faq_workers", self.workers_spin.value())
        self.settings.set_value("faq_per_retry", self.per_retry_spin.value())
        self.settings.set_value("faq_failed_round", self.failed_round_spin.value())
        self.settings.set_value("faq_retry_delay", self.retry_delay_spin.value())
        self.settings.set_value("faq_exact_count", self.exact_count_checkbox.isChecked())
        self.settings.set_value("faq_request_interval", self.request_interval_spin.value())
        self.settings.set_value("faq_image_cache", self.cache_checkbox.isChecked())
        self.settings.set_value("faq_clear_cache_success", self.cleanup_cache_checkbox.isChecked())
        self.settings.set_value("faq_cache_max_mb", self.cache_max_spin.value())
        self.settings.set_value("faq_resume", self.resume_checkbox.isChecked())

    def _validate(self) -> tuple[bool, str]:
        excel = Path(self.excel_picker.text())
        template = Path(self.template_picker.text())
        output = Path(self.output_picker.text())

        if not excel.exists():
            return False, "Không tìm thấy file Excel."
        if excel.suffix.lower() not in {".xlsx", ".xlsm"}:
            return False, "File Excel phải là .xlsx hoặc .xlsm."
        if not template.exists():
            return False, "Không tìm thấy template DOCX."
        if template.suffix.lower() != ".docx":
            return False, "Template phải là file .docx."
        if not self.output_picker.text():
            return False, "Chưa chọn thư mục output."
        try:
            output.mkdir(parents=True, exist_ok=True)
        except OSError as error:
            return False, f"Không tạo được thư mục output: {error}"
        return True, ""

    def _estimate_job_count(self) -> int:
        wb = load_workbook(
            self.excel_picker.text(), read_only=True, data_only=True
        )
        try:
            ws = wb.active
            count = 0
            # Dòng 1 luôn là tiêu đề; dữ liệu bắt đầu cố định từ dòng 2.
            for row in range(2, ws.max_row + 1):
                value = ws.cell(row=row, column=1).value
                if value is not None and str(value).strip():
                    count += 1
            return count
        finally:
            wb.close()

    def _set_configuration_locked(self, locked: bool) -> None:
        self.files_group.setEnabled(not locked)
        self.options_group.setEnabled(not locked)

    def _reset_monitor(self) -> None:
        self.latest_result_excel = None
        self.output_dir = None
        self.total_jobs = 0
        self.completed_jobs = 0
        self.ok_count = 0
        self.error_count = 0
        self._finished_event_seen = False
        self._paused = False
        self.result_table.setRowCount(0)
        self.log_edit.clear()
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.progress.setFormat("0 / 0")
        self.current_label.setText("Đang chuẩn bị…")
        self._refresh_summary()

    def _prepare_log_file(self, output_dir: Path) -> None:
        self._log_file_path = output_dir / ".faq_docx_worker.log"
        try:
            self._log_file_path.write_bytes(b"")
        except OSError:
            pass
        self._log_offset = 0
        self._log_buffer = b""
        self._file_log_mode = True
        self._poll_timer.start()

    def _poll_worker_log(self) -> None:
        path = self._log_file_path
        if path is None or not path.exists():
            return
        try:
            with path.open("rb") as handle:
                handle.seek(self._log_offset)
                chunk = handle.read()
                self._log_offset = handle.tell()
        except OSError:
            return
        if not chunk:
            return
        data = self._log_buffer + chunk
        parts = data.split(b"\n")
        self._log_buffer = parts.pop() if parts else b""
        for part in parts:
            line = part.decode("utf-8", errors="replace").rstrip("\r")
            self._consume_line(line)

    def _append_log(self, text: str) -> None:
        if not text:
            return
        self.log_edit.appendPlainText(text)
        self.log_edit.verticalScrollBar().setValue(
            self.log_edit.verticalScrollBar().maximum()
        )

    def start_run(self) -> None:
        valid, message = self._validate()
        if not valid:
            QMessageBox.warning(self, "Thiếu thông tin", message)
            return

        self._save_settings()
        self._reset_monitor()

        try:
            estimated = self._estimate_job_count()
        except Exception:
            estimated = 0
        if estimated:
            self.total_jobs = estimated
            self.progress.setRange(0, estimated)
            self.progress.setValue(0)
            self.progress.setFormat(f"0 / {estimated}")
            self.current_label.setText(f"Chuẩn bị xử lý {estimated} job")
            self._refresh_summary()

        excel = Path(self.excel_picker.text()).resolve()
        template = Path(self.template_picker.text()).resolve()
        output = Path(self.output_picker.text()).resolve()
        self.output_dir = output
        self._stop_marker = output / ".faq_docx_stop.request"
        try:
            self._stop_marker.unlink(missing_ok=True)
        except OSError:
            pass
        self._prepare_log_file(output)

        args = [
            str(excel),
            str(template),
            str(output),
            "--max-workers", str(self.workers_spin.value()),
            "--per-image-retry", str(self.per_retry_spin.value()),
            "--failed-round-retry", str(self.failed_round_spin.value()),
            "--retry-delay", str(self.retry_delay_spin.value()),
            "--request-interval", str(self.request_interval_spin.value()),
            "--cache-max-mb", str(self.cache_max_spin.value()),
            "--stop-file", str(self._stop_marker),
        ]
        if not self.cache_checkbox.isChecked():
            args.append("--no-image-cache")
        if not self.cleanup_cache_checkbox.isChecked():
            args.append("--keep-image-cache")
        if not self.resume_checkbox.isChecked():
            args.append("--no-resume")
        if not self.exact_count_checkbox.isChecked():
            args.append("--allow-fewer-images")

        self.status_label.setText("Đang khởi động…")
        self._set_configuration_locked(True)
        self.start_button.setEnabled(False)
        self.stop_button.setEnabled(True)

        try:
            self.runner.start(
                project_root() / "app.py",
                args,
                output,
                env_overrides={
                    "GPT_TOOL_WORKER_LOG_FILE": str(self._log_file_path),
                },
                worker_marker="--faq-docx-worker",
            )
        except Exception as error:
            self._poll_timer.stop()
            self._file_log_mode = False
            self._set_configuration_locked(False)
            self._update_buttons()
            QMessageBox.critical(self, "Không chạy được", str(error))
            return
        self._update_buttons()

    def stop_run(self) -> None:
        if not self.runner.is_running():
            return
        answer = QMessageBox.question(
            self,
            "Dừng tool",
            "Dừng an toàn sau yêu cầu đang xử lý? Các DOCX và cache ảnh đã tải sẽ được giữ lại.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer == QMessageBox.Yes:
            self.status_label.setText("Đang dừng an toàn…")
            self.stop_button.setEnabled(False)
            if self._stop_marker is not None:
                try:
                    self._stop_marker.write_text("stop", encoding="utf-8")
                except OSError as exc:
                    self._append_log(f"Không gửi được yêu cầu dừng an toàn: {exc}")
                    self.runner.stop()

    def _on_process_started(self) -> None:
        self.status_label.setText("Đang chạy")
        self._set_configuration_locked(True)
        self._update_buttons()

    def _on_process_finished(self, exit_code: int) -> None:
        self._poll_worker_log()
        self._poll_timer.stop()
        self._file_log_mode = False
        if self._finished_event_seen:
            if self._paused:
                self.status_label.setText("Đã tạm dừng · có thể Resume")
            elif self.error_count:
                self.status_label.setText(f"Hoàn thành · {self.error_count} lỗi")
            else:
                self.status_label.setText("Hoàn thành")
        elif exit_code in {130, -1, -15}:
            self.status_label.setText("Đã dừng")
        elif exit_code == 0:
            self.status_label.setText("Hoàn thành")
        else:
            self.status_label.setText(f"Kết thúc lỗi ({exit_code})")
        self._set_configuration_locked(False)
        self._update_buttons()

    def _handle_output_line(self, line: str) -> None:
        if not line or self._file_log_mode:
            return
        self._consume_line(line)

    def _consume_line(self, line: str) -> None:
        if not line:
            return
        if line.startswith(EVENT_PREFIX):
            try:
                event = json.loads(line[len(EVENT_PREFIX):])
            except json.JSONDecodeError:
                self._append_log(line)
                return
            self._handle_event(event)
            return
        self._append_log(line)

    def _handle_event(self, event: dict) -> None:
        event_type = str(event.get("type", ""))

        if event_type == "ready":
            self.total_jobs = int(event.get("total_jobs", 0) or 0)
            self.output_dir = Path(str(event.get("output_dir", self.output_picker.text())))
            result_excel = str(event.get("result_excel", "") or "")
            self.latest_result_excel = Path(result_excel) if result_excel else None
            self.progress.setRange(0, max(1, self.total_jobs))
            self.progress.setValue(self.completed_jobs)
            self.progress.setFormat(f"{self.completed_jobs} / {self.total_jobs}")
            template_count = int(event.get("template_image_count", 0) or 0)
            self.current_label.setText(
                f"Đã đọc {self.total_jobs} job · Template có {template_count} vị trí ảnh"
            )
            self._refresh_summary()
            self._update_buttons()
            return

        if event_type == "job_started":
            job_no = int(event.get("job_no", 0) or 0)
            total = int(event.get("total_jobs", self.total_jobs) or self.total_jobs)
            row = int(event.get("row", 0) or 0)
            title = str(event.get("title", ""))
            links = int(event.get("link_count", 0) or 0)
            self.current_label.setText(
                f"Job {job_no}/{total} · dòng {row} · {links} link · {title}"
            )
            return

        if event_type in {"job_done", "job_error"}:
            job_no = int(event.get("job_no", 0) or 0)
            row = int(event.get("row", 0) or 0)
            title = str(event.get("title", ""))
            links = int(event.get("link_count", 0) or 0)
            if event_type == "job_done":
                status = "OK (Resume)" if event.get("resumed") else "OK"
                output_file = str(event.get("output_file", ""))
                self.ok_count += 1
            else:
                status = "LỖI: " + str(event.get("error", ""))
                output_file = ""
                self.error_count += 1
            self.completed_jobs += 1
            self._append_result(job_no, row, title, links, status, output_file)
            self.progress.setRange(0, max(1, self.total_jobs))
            self.progress.setValue(min(self.completed_jobs, max(1, self.total_jobs)))
            self.progress.setFormat(f"{self.completed_jobs} / {self.total_jobs}")
            self._refresh_summary()
            return

        if event_type == "paused":
            self._paused = True
            reason = str(event.get("reason", "Đã tạm dừng"))
            self.current_label.setText("Tạm dừng: " + reason[:180])
            self._append_log(reason)
            self.status_label.setText("Đang lưu trạng thái dừng…")
            return

        if event_type == "finished":
            self._finished_event_seen = True
            self._paused = bool(event.get("paused", False))
            self.total_jobs = int(event.get("total_jobs", self.total_jobs) or self.total_jobs)
            self.ok_count = int(event.get("ok_count", self.ok_count) or 0)
            self.error_count = int(event.get("error_count", self.error_count) or 0)
            result_excel = str(event.get("result_excel", "") or "")
            if result_excel:
                self.latest_result_excel = Path(result_excel)
            output_dir = str(event.get("output_dir", "") or "")
            if output_dir:
                self.output_dir = Path(output_dir)
            self.progress.setRange(0, max(1, self.total_jobs))
            if not self._paused:
                self.progress.setValue(self.total_jobs)
                self.progress.setFormat(f"{self.total_jobs} / {self.total_jobs}")
                self.current_label.setText(
                    f"Hoàn tất · OK {self.ok_count} · Lỗi {self.error_count}"
                )
            else:
                self.current_label.setText("Đã dừng an toàn · " + str(event.get("reason", ""))[:180])
            self._refresh_summary()
            self._update_buttons()
            return

        if event_type == "fatal_error":
            error = str(event.get("error", "Lỗi không xác định"))
            self.current_label.setText("Lỗi: " + error)
            self._append_log("LỖI: " + error)

    def _append_result(
        self,
        job_no: int,
        row_no: int,
        title: str,
        link_count: int,
        status: str,
        output_file: str,
    ) -> None:
        row = self.result_table.rowCount()
        self.result_table.insertRow(row)
        values = [job_no, row_no, title, link_count, status, output_file]
        for col, value in enumerate(values):
            item = QTableWidgetItem(str(value))
            if col in {0, 1, 3}:
                item.setTextAlignment(Qt.AlignCenter)
            self.result_table.setItem(row, col, item)
        self.result_table.scrollToBottom()

    def _refresh_summary(self) -> None:
        self.total_label.setText(f"Job: {self.total_jobs}")
        self.ok_label.setText(f"OK: {self.ok_count}")
        self.error_label.setText(f"Lỗi: {self.error_count}")

    def _update_buttons(self) -> None:
        running = self.runner.is_running()
        self.start_button.setEnabled(not running)
        self.stop_button.setEnabled(running)
        output = self.output_dir or (Path(self.output_picker.text()) if self.output_picker.text() else None)
        self.open_output_button.setEnabled(output is not None and output.exists())
        self.open_result_button.setEnabled(
            self.latest_result_excel is not None and self.latest_result_excel.exists()
        )

    def open_output(self) -> None:
        path = self.output_dir or (Path(self.output_picker.text()) if self.output_picker.text() else None)
        if path is None or not path.exists():
            QMessageBox.information(self, "Output", "Thư mục output chưa tồn tại.")
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.resolve())))

    def open_result_excel(self) -> None:
        path = self.latest_result_excel
        if path is None or not path.exists():
            QMessageBox.information(self, "Excel kết quả", "Chưa có file Excel kết quả.")
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.resolve())))

    def _open_selected_docx(self) -> None:
        row = self.result_table.currentRow()
        if row < 0:
            return
        item = self.result_table.item(row, 5)
        if item is None or not item.text().strip():
            return
        path = Path(item.text().strip())
        if path.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.resolve())))
