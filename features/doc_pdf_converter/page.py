"""ToolSEO tab for batch Microsoft Word DOC/DOCX -> PDF conversion."""
from __future__ import annotations

from datetime import datetime
import json
from pathlib import Path
import tempfile
import uuid

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout,
    QLabel, QLineEdit, QMessageBox, QPlainTextEdit, QProgressBar,
    QPushButton, QSplitter, QVBoxLayout, QWidget,
)

from core.app_paths import default_workspace, project_root
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore
from .engine import EVENT_PREFIX


class DocPdfConverterPage(QWidget):
    """Batch converter UI with persisted settings and an independent worker."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.settings = SettingsStore()
        self.runner = EngineProcessRunner(self)
        self._stop_marker: Path | None = None
        self._log_path: Path | None = None
        self._log_offset = 0
        self._log_buffer = b''
        self._saw_finished = False
        self._stopped = False
        self._success = 0
        self._failed = 0
        self._last_input = ''
        self._last_auto_output = ''
        self._close_callback = None
        self._log_timer = QTimer(self)
        self._log_timer.setInterval(120)
        self._log_timer.timeout.connect(self._read_log)
        self._build_ui()
        self._load_settings()
        self.runner.started.connect(self._on_started)
        self.runner.finished.connect(self._on_finished)
        self._update_controls()

    def _folder_picker(self, description: str):
        row = QWidget()
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        edit = QLineEdit()
        edit.setPlaceholderText(description)
        button = QPushButton('Chọn thư mục…')
        button.clicked.connect(lambda: self._browse_folder(edit, description))
        layout.addWidget(edit, 1)
        layout.addWidget(button)
        return row, edit, button

    def _browse_folder(self, edit: QLineEdit, description: str):
        raw = edit.text().strip()
        start = Path(raw).expanduser() if raw else default_workspace()
        while not start.is_dir() and start != start.parent:
            start = start.parent
        chosen = QFileDialog.getExistingDirectory(self, description, str(start))
        if chosen:
            edit.setText(chosen)

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 18)
        root.setSpacing(12)
        header = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel('DOC / DOCX → PDF')
        title.setObjectName('PageTitle')
        desc = QLabel('Chuyển Word sang PDF hàng loạt bằng Microsoft Word, giữ nguyên thư mục con và bố cục tài liệu.')
        desc.setObjectName('MutedText')
        desc.setWordWrap(True)
        title_box.addWidget(title)
        title_box.addWidget(desc)
        header.addLayout(title_box, 1)
        self.status = QLabel('Sẵn sàng')
        self.status.setObjectName('StatusPill')
        header.addWidget(self.status, 0, Qt.AlignTop)
        root.addLayout(header)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        left = QWidget()
        config = QVBoxLayout(left)
        config.setContentsMargins(0, 0, 8, 0)
        config.setSpacing(12)

        source_group = QGroupBox('Thư mục Word và PDF')
        form = QFormLayout(source_group)
        self.input_widget, self.input_edit, self.input_button = self._folder_picker('Thư mục có file DOC / DOCX')
        self.output_widget, self.output_edit, self.output_button = self._folder_picker('Thư mục lưu PDF')
        form.addRow('Thư mục Word', self.input_widget)
        form.addRow('Thư mục PDF', self.output_widget)
        config.addWidget(source_group)
        self.input_edit.textChanged.connect(self._suggest_output)

        options_group = QGroupBox('Tùy chọn chuyển đổi')
        options_layout = QVBoxLayout(options_group)
        self.recursive_checkbox = QCheckBox('Quét cả thư mục con')
        self.overwrite_checkbox = QCheckBox('Ghi đè PDF nếu đã tồn tại')
        options_layout.addWidget(self.recursive_checkbox)
        options_layout.addWidget(self.overwrite_checkbox)
        config.addWidget(options_group)

        info = QLabel(
            'Hỗ trợ <b>.doc</b> và <b>.docx</b>, bỏ qua file Word tạm <b>~$</b>. '
            'Yêu cầu <b>Windows + Microsoft Word bản desktop</b> đã cài đặt; không cần mở Word bằng tay. '
            'File gốc không bị chỉnh sửa. Nếu có cùng tên .doc và .docx, '
            'PDF sẽ được thêm hậu tố _doc hoặc _docx để không bị trùng.'
        )
        info.setObjectName('MutedText')
        info.setWordWrap(True)
        config.addWidget(info)

        actions = QHBoxLayout()
        self.start_button = QPushButton('▶  Bắt đầu chuyển PDF')
        self.start_button.setObjectName('PrimaryButton')
        self.start_button.setMinimumHeight(42)
        self.stop_button = QPushButton('■  Dừng sau file hiện tại')
        self.stop_button.setMinimumHeight(42)
        self.start_button.clicked.connect(self.start_run)
        self.stop_button.clicked.connect(self.stop_run)
        actions.addWidget(self.start_button, 2)
        actions.addWidget(self.stop_button, 1)
        config.addLayout(actions)

        self.open_button = QPushButton('Mở thư mục PDF')
        self.open_button.clicked.connect(self._open_output)
        config.addWidget(self.open_button)
        config.addStretch(1)

        right = QWidget()
        monitor = QVBoxLayout(right)
        monitor.setContentsMargins(8, 0, 0, 0)
        monitor.setSpacing(10)
        self.progress = QProgressBar()
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.progress.setFormat('0 / 0 file')
        monitor.addWidget(self.progress)
        self.progress_text = QLabel('Chưa chạy')
        self.progress_text.setObjectName('MutedText')
        self.progress_text.setWordWrap(True)
        monitor.addWidget(self.progress_text)

        summary_group = QGroupBox('Thống kê')
        summary = QFormLayout(summary_group)
        self.stats_labels = {}
        for key, display in (
            ('total', 'Tổng DOC / DOCX'),
            ('converted', 'Chuyển thành công'),
            ('skipped', 'Bỏ qua (PDF đã có)'),
            ('failed', 'Chuyển lỗi'),
        ):
            label = QLabel('0')
            label.setObjectName('ValueLabel')
            summary.addRow(display, label)
            self.stats_labels[key] = label
        monitor.addWidget(summary_group)

        logs_group = QGroupBox('Nhật ký từng file')
        logs_layout = QVBoxLayout(logs_group)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(5000)
        logs_layout.addWidget(self.log)
        monitor.addWidget(logs_group, 1)

        splitter.addWidget(left)
        splitter.addWidget(right)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        root.addWidget(splitter, 1)
        self._config_controls = [self.input_edit, self.input_button, self.output_edit,
                                 self.output_button, self.recursive_checkbox, self.overwrite_checkbox]

    def _load_settings(self):
        self.input_edit.setText(str(self.settings.value('doc_pdf_input', '') or ''))
        output = str(self.settings.value('doc_pdf_output', '') or '')
        if output:
            self.output_edit.setText(output)
        self.recursive_checkbox.setChecked(str(self.settings.value('doc_pdf_recursive', 'true')).lower() in ('true', '1'))
        self.overwrite_checkbox.setChecked(str(self.settings.value('doc_pdf_overwrite', 'false')).lower() in ('true', '1'))

    def _save_settings(self):
        self.settings.set_value('doc_pdf_input', self.input_edit.text().strip())
        self.settings.set_value('doc_pdf_output', self.output_edit.text().strip())
        self.settings.set_value('doc_pdf_recursive', self.recursive_checkbox.isChecked())
        self.settings.set_value('doc_pdf_overwrite', self.overwrite_checkbox.isChecked())

    def _suggest_output(self, value: str):
        if value == self._last_input:
            return
        self._last_input = value
        if not value:
            return
        source = Path(value).expanduser()
        suggested = str(source.parent / f'{source.name}_PDF_OUTPUT')
        if not self.output_edit.text().strip() or self.output_edit.text().strip() == self._last_auto_output:
            self.output_edit.setText(suggested)
        self._last_auto_output = suggested

    def _update_controls(self):
        active = self.runner.is_running()
        self.start_button.setEnabled(not active)
        self.stop_button.setEnabled(active and not self._stopped)
        for control in self._config_controls:
            control.setEnabled(not active)
        self.open_button.setEnabled(bool(self.output_edit.text().strip()))

    def _append_log(self, message: str):
        if message:
            self.log.appendPlainText(message)
            scroll = self.log.verticalScrollBar()
            scroll.setValue(scroll.maximum())

    def _read_log(self):
        if not self._log_path or not self._log_path.is_file():
            return
        try:
            with self._log_path.open('rb') as stream:
                stream.seek(self._log_offset)
                chunk = stream.read()
                self._log_offset = stream.tell()
        except OSError:
            return
        if not chunk:
            return
        parts = (self._log_buffer + chunk).split(b'\n')
        self._log_buffer = parts.pop()
        for part in parts:
            self._handle_output(part.decode('utf-8', errors='replace').rstrip('\r'))

    def _handle_output(self, line: str):
        if not line.startswith(EVENT_PREFIX):
            self._append_log(line)
            return
        try:
            event = json.loads(line[len(EVENT_PREFIX):])
        except ValueError:
            self._append_log('Không đọc được tiến độ: ' + line)
            return
        kind = event.get('event')
        if kind == 'started':
            total = max(0, int(event.get('total', 0)))
            self.stats_labels['total'].setText(str(total))
            self.progress.setRange(0, max(1, total))
            self.progress.setFormat(f'0 / {total} file')
            self.progress_text.setText(f'Đã tìm thấy {total} file Word.')
        elif kind == 'progress':
            processed = int(event.get('processed', 0))
            total = int(event.get('total', 0))
            self.progress.setValue(min(processed, self.progress.maximum()))
            self.progress.setFormat(f'{processed} / {total} file')
            self.progress_text.setText(f"{event.get('name', '')}: {event.get('status', '')}")
            for key in ('converted', 'skipped', 'failed'):
                self.stats_labels[key].setText(str(event.get(key, 0)))
        elif kind == 'finished':
            self._saw_finished = True
            for key in ('total', 'converted', 'skipped', 'failed'):
                self.stats_labels[key].setText(str(event.get(key, 0)))
            self._success = int(event.get('converted', 0))
            self._failed = int(event.get('failed', 0))
            self._stopped = bool(event.get('stopped', False))
            self.progress_text.setText('Đã dừng theo yêu cầu.' if self._stopped else 'Đã xử lý hết danh sách.')
        elif kind == 'error':
            self._append_log('LỖI: ' + str(event.get('message', 'Không xác định')))

    def start_run(self):
        if self.runner.is_running():
            return
        raw_input, raw_output = self.input_edit.text().strip(), self.output_edit.text().strip()
        if not raw_input or not raw_output:
            QMessageBox.warning(self, 'Thiếu thư mục', 'Chọn cả thư mục Word và thư mục lưu PDF.')
            return
        try:
            source = Path(raw_input).expanduser().resolve()
            output = Path(raw_output).expanduser().resolve()
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, 'Đường dẫn lỗi', str(exc))
            return
        if not source.is_dir():
            QMessageBox.warning(self, 'Không tìm thấy nguồn', 'Thư mục Word đầu vào không tồn tại.')
            return
        if output.exists() and not output.is_dir():
            QMessageBox.warning(self, 'Đường dẫn PDF sai', 'Thư mục PDF đang trỏ tới một tệp.')
            return
        try:
            output.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            QMessageBox.critical(self, 'Không tạo được thư mục PDF', str(exc))
            return
        self._save_settings()
        self._stopped = False
        self._saw_finished = False
        self._success = 0
        self._failed = 0
        for label in self.stats_labels.values():
            label.setText('0')
        self.log.clear()
        self.progress.setRange(0, 0)
        self.progress_text.setText('Đang quét file Word…')
        self.status.setText('Đang khởi động…')
        temp = Path(tempfile.gettempdir()) / 'ToolSEO_DOC_PDF_Logs'
        temp.mkdir(parents=True, exist_ok=True)
        run_id = datetime.now().strftime('%Y%m%d_%H%M%S_') + uuid.uuid4().hex[:8]
        self._stop_marker = temp / f'{run_id}.stop'
        self._stop_marker.unlink(missing_ok=True)
        self._log_path = temp / f'{run_id}.log'
        self._log_offset = 0
        self._log_buffer = b''
        args = ['--input', str(source), '--output', str(output), '--stop-marker', str(self._stop_marker)]
        if self.recursive_checkbox.isChecked():
            args.append('--recursive')
        if self.overwrite_checkbox.isChecked():
            args.append('--overwrite')
        self._log_timer.start()
        try:
            self.runner.start(project_root() / 'app.py', args, output,
                              env_overrides={'GPT_TOOL_WORKER_LOG_FILE': str(self._log_path)},
                              worker_marker='--doc-pdf-worker')
        except Exception as exc:
            self._log_timer.stop()
            self.status.setText('Không khởi động được')
            QMessageBox.critical(self, 'Không chạy được', str(exc))
        self._update_controls()

    def stop_run(self):
        if not self.runner.is_running() or self._stopped:
            return
        answer = QMessageBox.question(self, 'Dừng chuyển PDF',
            'Dừng sau khi file đang chuyển đổi hoàn tất? Các PDF đã tạo sẽ được giữ nguyên.',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if answer == QMessageBox.Yes:
            self._request_stop()

    def _request_stop(self):
        if not self.runner.is_running() or self._stopped:
            return
        self._stopped = True
        try:
            if self._stop_marker is not None:
                self._stop_marker.write_text('stop', encoding='utf-8')
        except OSError as exc:
            self._stopped = False
            QMessageBox.warning(self, 'Không thể dừng', f'Không tạo được tín hiệu dừng: {exc}')
            return
        self.status.setText('Đang dừng…')
        self.progress_text.setText('Đang chờ Microsoft Word hoàn tất file hiện tại…')
        self._append_log('YÊU CẦU DỪNG: sẽ dừng trước file tiếp theo.')
        self._update_controls()

    def request_safe_stop_for_close(self, callback):
        """Defer main-window close until COM finishes safely (called by MainWindow)."""
        if not self.runner.is_running():
            return False
        self._close_callback = callback
        self._request_stop()
        return self._stopped

    def _on_started(self):
        self.status.setText('Đang chuyển PDF')
        self._update_controls()

    def _on_finished(self, exit_code: int):
        self._read_log()
        if self._log_buffer.strip():
            self._handle_output(self._log_buffer.decode('utf-8', errors='replace').rstrip('\r'))
            self._log_buffer = b''
        self._log_timer.stop()
        if self._stop_marker is not None:
            try:
                self._stop_marker.unlink(missing_ok=True)
            except OSError:
                pass
        if self._saw_finished and exit_code == 0:
            self.status.setText('Hoàn thành' if not self._failed else 'Có lỗi')
        elif self._saw_finished and (self._stopped or exit_code == 130):
            self.status.setText('Đã dừng')
        elif self._saw_finished:
            self.status.setText('Có lỗi')
        else:
            self.status.setText('Lỗi tiến trình')
            self._append_log(f'Worker kết thúc bất thường: exit code {exit_code}')
        self._stopped = False
        self._update_controls()
        if self._close_callback:
            callback = self._close_callback
            self._close_callback = None
            QTimer.singleShot(0, callback)

    def _open_output(self):
        value = self.output_edit.text().strip()
        path = Path(value).expanduser() if value else None
        if not path or not path.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            QMessageBox.warning(self, 'Không mở được', 'Thư mục PDF chưa tồn tại hoặc không thể mở.')
