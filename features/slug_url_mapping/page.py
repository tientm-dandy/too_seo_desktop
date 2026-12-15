"""PySide6 page for the user's Level-1/Level-2 slug mapping script."""
from __future__ import annotations

import json
import os
import tempfile
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QPlainTextEdit, QProgressBar, QPushButton, QSplitter,
    QVBoxLayout, QWidget,
)

from core.app_paths import default_workspace, project_root, resource_path
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore
from .engine import EVENT_PREFIX


class SlugMappingPage(QWidget):
    """Manage files, worker process, progress and result opening."""

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.settings = SettingsStore()
        self.runner = EngineProcessRunner(self)
        self._current_files: tuple[Path, Path] | None = None
        self._last_successful_files: tuple[Path, Path] | None = None
        self._log_path: Path | None = None
        self._log_offset = 0
        self._log_buffer = b''
        self._saw_finished = False
        self._last_auto_source = ''
        self._last_auto_directory = ''
        self._poll_timer = QTimer(self)
        self._poll_timer.setInterval(150)
        self._poll_timer.timeout.connect(self._read_worker_log)
        self._build_ui()
        self._load_settings()
        self.runner.started.connect(self._on_started)
        self.runner.finished.connect(self._on_finished)
        self._update_buttons()

    def _make_picker(self, title: str, mode: str, pattern: str = "") -> tuple[QWidget, QLineEdit, QPushButton]:
        widget = QWidget()
        row = QHBoxLayout(widget)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(6)
        edit = QLineEdit()
        edit.setPlaceholderText(title)
        button = QPushButton('Chọn…')
        button.setFixedWidth(76)
        row.addWidget(edit, 1)
        row.addWidget(button)

        def browse() -> None:
            start = edit.text().strip() or str(default_workspace())
            if mode == 'open':
                chosen, _ = QFileDialog.getOpenFileName(self, title, start, pattern)
            elif mode == 'directory':
                start_dir = Path(start).expanduser()
                if start_dir.is_file():
                    start_dir = start_dir.parent
                chosen = QFileDialog.getExistingDirectory(self, title, str(start_dir))
            else:
                chosen, _ = QFileDialog.getSaveFileName(self, title, start, pattern)
                if chosen and not chosen.lower().endswith('.xlsx'):
                    chosen += '.xlsx'
            if chosen:
                edit.setText(chosen)

        button.clicked.connect(browse)
        return widget, edit, button

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 18)
        root.setSpacing(12)

        heading = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel('Slug URL Mapping')
        title.setObjectName('PageTitle')
        desc = QLabel('Mapping URL cũ ↔ URL mới theo Slug Level 1, Level 2 và ngữ cảnh đường dẫn.')
        desc.setObjectName('MutedText')
        desc.setWordWrap(True)
        title_box.addWidget(title)
        title_box.addWidget(desc)
        heading.addLayout(title_box, 1)
        self.status = QLabel('Sẵn sàng')
        self.status.setObjectName('StatusPill')
        heading.addWidget(self.status, 0, Qt.AlignTop)
        root.addLayout(heading)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        settings_panel = QWidget()
        config = QVBoxLayout(settings_panel)
        config.setContentsMargins(0, 0, 8, 0)
        config.setSpacing(10)

        group = QGroupBox('Excel đầu vào và thư mục Output')
        files = QFormLayout(group)
        self.input_picker, self.input_edit, self.input_button = self._make_picker(
            'Chọn Excel đầu vào', 'open', 'Excel (*.xlsx)'
        )
        self.output_picker, self.output_edit, self.output_button = self._make_picker(
            'Chọn thư mục lưu cả file Mapping và file QA', 'directory'
        )
        self.output_edit.setToolTip(
            'Hai file Excel sẽ được lưu chung vào đây; tên file tự tạo theo Excel nguồn và thời điểm chạy.'
        )
        files.addRow('Excel nguồn', self.input_picker)
        files.addRow('Output (thư mục)', self.output_picker)
        config.addWidget(group)

        domain_group = QGroupBox('Cấu hình URL')
        domain_form = QFormLayout(domain_group)
        self.domain_edit = QLineEdit()
        self.domain_edit.setPlaceholderText('https://www.mbbank.com.vn')
        self.domain_edit.setToolTip('Domain mặc định nối vào URL cũ dạng /path. URL cũ đầy đủ được giữ nguyên.')
        domain_form.addRow('Domain URL cũ', self.domain_edit)
        config.addWidget(domain_group)

        instructions = QLabel(
            '<b>Định dạng Excel đầu vào:</b> Dòng 1 chứa tiêu đề; '
            '<b>A</b> = URL cũ; <b>B</b> = Slug cũ; '
            '<b>C</b> = URL mới; <b>D</b> = Slug mới.<br>'
            '<b>Level 1</b>: so khớp slug có timestamp. '
            '<b>Level 2</b>: so khớp slug đã bỏ timestamp cuối. '
            'Cả hai cấp kiểm tra ngữ cảnh 2 segment trước slug, sau đó fallback 1 segment.<br>'
            'Chỉ cần chọn một thư mục Output. Mỗi lượt chạy tự tạo 2 file Excel cùng mã thời gian; không ghi đè file cũ.'
        )
        instructions.setObjectName('MutedText')
        instructions.setWordWrap(True)
        config.addWidget(instructions)

        sample_row = QHBoxLayout()
        self.sample_button = QPushButton('Mở Excel mẫu')
        self.sample_button.clicked.connect(self._open_sample)
        sample_row.addWidget(self.sample_button)
        sample_row.addStretch()
        config.addLayout(sample_row)

        buttons = QHBoxLayout()
        self.start_button = QPushButton('▶  Bắt đầu mapping')
        self.start_button.setObjectName('PrimaryButton')
        self.start_button.setMinimumHeight(42)
        self.stop_button = QPushButton('■  Dừng')
        self.stop_button.setMinimumHeight(42)
        self.start_button.clicked.connect(self.start_run)
        self.stop_button.clicked.connect(self.stop_run)
        buttons.addWidget(self.start_button, 2)
        buttons.addWidget(self.stop_button, 1)
        config.addLayout(buttons)

        open_row = QHBoxLayout()
        self.open_mapping_button = QPushButton('Mở file mapping')
        self.open_qa_button = QPushButton('Mở file QA')
        self.open_folder_button = QPushButton('Mở thư mục')
        self.open_mapping_button.clicked.connect(lambda: self._open_result(0))
        self.open_qa_button.clicked.connect(lambda: self._open_result(1))
        self.open_folder_button.clicked.connect(self._open_folder)
        open_row.addWidget(self.open_mapping_button)
        open_row.addWidget(self.open_qa_button)
        open_row.addWidget(self.open_folder_button)
        config.addLayout(open_row)
        config.addStretch(1)

        monitor_panel = QWidget()
        monitor = QVBoxLayout(monitor_panel)
        monitor.setContentsMargins(8, 0, 0, 0)
        monitor.setSpacing(10)
        self.progress = QProgressBar()
        self.progress.setRange(0, 1)
        self.progress.setValue(0)
        self.progress.setFormat('0 / 0 dòng')
        monitor.addWidget(self.progress)
        self.progress_label = QLabel('Chưa chạy')
        self.progress_label.setObjectName('MutedText')
        monitor.addWidget(self.progress_label)

        group_summary = QGroupBox('Kết quả mapping')
        summary = QFormLayout(group_summary)
        self.summary_fields: dict[str, QLabel] = {}
        for key, label in (
            ('total', 'URL mới đã xử lý'),
            ('level1_matched', 'Map đúng Level 1'),
            ('level2_matched', 'Map đúng Level 2'),
            ('level1_duplicate', 'Trùng Level 1'),
            ('level2_duplicate', 'Trùng Level 2'),
            ('not_found', 'Không tìm thấy / không map được'),
            ('qa_rows', 'Số dòng QA'),
        ):
            result = QLabel('—')
            self.summary_fields[key] = result
            summary.addRow(label, result)
        monitor.addWidget(group_summary)

        log_group = QGroupBox('Nhật ký xử lý')
        log_layout = QVBoxLayout(log_group)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(4000)
        log_layout.addWidget(self.log)
        monitor.addWidget(log_group, 1)

        splitter.addWidget(settings_panel)
        splitter.addWidget(monitor_panel)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        splitter.setSizes([610, 520])
        root.addWidget(splitter, 1)
        self._controls = [self.input_edit, self.input_button,
                          self.output_edit, self.output_button,
                          self.domain_edit, self.sample_button]
        self.input_edit.textChanged.connect(lambda _value: self._auto_output_directory())

    def _load_settings(self) -> None:
        self.input_edit.setText(str(self.settings.value('slug_mapping_input', '') or ''))
        saved_directory = str(self.settings.value('slug_mapping_output_dir', '') or '').strip()
        if not saved_directory:
            # Upgrade settings from older builds which used two output XLSX paths.
            previous_mapping = str(self.settings.value('slug_mapping_output', '') or '').strip()
            if previous_mapping:
                saved_directory = str(Path(previous_mapping).expanduser().parent)
        if saved_directory:
            self.output_edit.setText(saved_directory)
        self._auto_output_directory()
        self.domain_edit.setText(str(self.settings.value('slug_mapping_domain',
                                                        'https://www.mbbank.com.vn') or ''))

    def _save_settings(self) -> None:
        for key, edit in (
            ('slug_mapping_input', self.input_edit),
            ('slug_mapping_output_dir', self.output_edit),
            ('slug_mapping_domain', self.domain_edit),
        ):
            self.settings.set_value(key, edit.text().strip())

    def _auto_output_directory(self) -> None:
        """Suggest source folder; never replace a folder selected by the user."""
        source_text = self.input_edit.text().strip()
        if not source_text:
            return
        source = Path(source_text).expanduser()
        suggested = str(source.parent if source.parent.is_dir() else default_workspace())
        current = self.output_edit.text().strip()
        if not current or current == self._last_auto_directory:
            self.output_edit.setText(suggested)
        self._last_auto_directory = suggested
        self._last_auto_source = source_text

    def _open_sample(self) -> None:
        self._launch_file(resource_path('samples/slug_url_mapping/Mau_Slug_Mapping.xlsx'))

    @staticmethod
    def _launch_file(path: Path) -> bool:
        return path.is_file() and QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))

    def _open_result(self, index: int) -> None:
        paths = self._last_successful_files
        if paths is None:
            QMessageBox.information(self, 'Chưa có file', 'Chưa có kết quả mapping thành công trong phiên này.')
            return
        file = paths[index]
        if not self._launch_file(file):
            QMessageBox.warning(self, 'Không mở được', f'Không thể mở file:\n{file}')

    def _open_folder(self) -> None:
        file = (self._last_successful_files or self._current_files or (None, None))[0]
        folder = file.parent if file is not None else Path(self.output_edit.text().strip()).expanduser()
        if not folder.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder))):
            QMessageBox.warning(self, 'Không mở được', f'Thư mục không tồn tại hoặc không thể mở:\n{folder}')

    def _update_buttons(self) -> None:
        running = self.runner.is_running()
        self.start_button.setEnabled(not running)
        self.stop_button.setEnabled(running)
        for control in self._controls:
            control.setEnabled(not running)
        has_results = self._last_successful_files is not None
        self.open_mapping_button.setEnabled(has_results)
        self.open_qa_button.setEnabled(has_results)
        self.open_folder_button.setEnabled(has_results or bool(self.output_edit.text().strip()))

    def _append_log(self, line: str) -> None:
        if line:
            self.log.appendPlainText(line)
            bar = self.log.verticalScrollBar()
            bar.setValue(bar.maximum())

    def _read_worker_log(self) -> None:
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
        chunks = (self._log_buffer + chunk).split(b'\n')
        self._log_buffer = chunks.pop()
        for part in chunks:
            self._handle_line(part.decode('utf-8', errors='replace').rstrip('\r'))

    def _handle_line(self, line: str) -> None:
        if line.startswith(EVENT_PREFIX):
            try:
                payload = json.loads(line[len(EVENT_PREFIX):])
            except ValueError:
                self._append_log(line)
                return
            event = payload.get('event')
            if event == 'started':
                # The worker assigns unique timestamped names for this run.
                mapping_file = payload.get('mapping_file')
                qa_file = payload.get('qa_file')
                if mapping_file and qa_file:
                    self._current_files = (Path(mapping_file), Path(qa_file))
                    self._append_log(f'File mapping: {Path(mapping_file).name}')
                    self._append_log(f'File QA: {Path(qa_file).name}')
                count = max(0, int(payload.get('total', 0)))
                self.progress.setRange(0, max(1, count))
                self.progress.setValue(0)
                self.progress.setFormat(f'0 / {count} dòng')
                self.progress_label.setText(f'Đang xử lý {count} dòng dữ liệu Excel…')
            elif event == 'progress':
                current = int(payload.get('processed', 0))
                total = int(payload.get('total', 0))
                self.progress.setValue(min(current, self.progress.maximum()))
                self.progress.setFormat(f'{min(current, total)} / {total} dòng')
                self.progress_label.setText(f'Đã quét {min(current, total)} / {total} dòng. Đang mapping…')
            elif event == 'finished':
                mapping_file = payload.get('mapping_file')
                qa_file = payload.get('qa_file')
                if mapping_file and qa_file:
                    self._current_files = (Path(mapping_file), Path(qa_file))
                self._saw_finished = True
                for key, label in self.summary_fields.items():
                    label.setText(f"{int(payload.get(key, 0)):,}")
                self.progress.setValue(self.progress.maximum())
                self.progress.setFormat('Hoàn thành')
                self.progress_label.setText('Đã xuất file mapping và file QA thành công.')
                self._append_log('✓ Đã tạo đầy đủ hai file kết quả.')
            elif event == 'error':
                self._append_log('LỖI: ' + str(payload.get('message', 'Lỗi chưa xác định')))
            return
        self._append_log(line)

    def start_run(self) -> None:
        if self.runner.is_running():
            return
        self._auto_output_directory()
        raw_input = self.input_edit.text().strip()
        raw_output = self.output_edit.text().strip()
        if not raw_input or not raw_output:
            QMessageBox.warning(self, 'Thiếu đường dẫn', 'Hãy chọn Excel nguồn và thư mục Output.')
            return
        try:
            source = Path(raw_input).expanduser().resolve()
            output_dir = Path(raw_output).expanduser().resolve()
        except (OSError, ValueError) as error:
            QMessageBox.warning(self, 'Đường dẫn không hợp lệ', str(error))
            return
        if not source.is_file() or source.suffix.lower() != '.xlsx':
            QMessageBox.warning(self, 'Chưa có Excel nguồn', 'Hãy chọn file nguồn .xlsx hợp lệ.')
            return
        if output_dir.exists() and not output_dir.is_dir():
            QMessageBox.warning(self, 'Output không hợp lệ', 'Output phải là một thư mục, không phải một file.')
            return
        domain = self.domain_edit.text().strip()
        if not domain.startswith(('https://', 'http://')):
            QMessageBox.warning(self, 'Domain chưa đúng', 'Nhập domain có https:// hoặc http://.')
            return
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as error:
            QMessageBox.critical(self, 'Không tạo được thư mục Output', str(error))
            return
        # The engine adds the same microsecond timestamp to both base names.
        # The user only selects a folder, never individual file names.
        mapping = output_dir / f'output_mapping_{source.stem}.xlsx'
        qa = output_dir / f'slug_dung_path_sai_{source.stem}.xlsx'
        self._save_settings()
        self._saw_finished = False
        self._current_files = None  # Assigned from the worker's timestamped output paths.
        self._last_successful_files = None
        self.log.clear()
        self.progress.setRange(0, 0)
        self.progress_label.setText('Đang tải dữ liệu Excel…')
        for label in self.summary_fields.values():
            label.setText('—')
        self.status.setText('Đang khởi động…')
        # Keep worker logs in OS temp, so the selected Output contains only Excel results.
        log_directory = Path(tempfile.gettempdir()) / 'ToolSEO_SlugMappingLogs'
        log_directory.mkdir(parents=True, exist_ok=True)
        self._log_path = log_directory / f'slug_mapping_{datetime.now():%Y%m%d_%H%M%S_%f}.log'
        self._log_offset = 0
        self._log_buffer = b''
        self._poll_timer.start()
        try:
            self.runner.start(
                project_root() / 'app.py',
                [str(source), '--output', str(mapping), '--qa', str(qa), '--domain', domain],
                output_dir,
                env_overrides={'GPT_TOOL_WORKER_LOG_FILE': str(self._log_path)},
                worker_marker='--slug-map-worker',
            )
        except Exception as error:
            self._poll_timer.stop()
            self.status.setText('Không chạy được')
            QMessageBox.critical(self, 'Không khởi động được', str(error))
        self._update_buttons()

    def stop_run(self) -> None:
        if not self.runner.is_running():
            return
        if QMessageBox.question(
            self, 'Dừng mapping',
            'Dừng tiến trình đang chạy? Các file từ các lượt chạy trước sẽ không bị ghi đè.',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        ) == QMessageBox.Yes:
            self.runner.stop()
            self.status.setText('Đang dừng…')

    def _on_started(self) -> None:
        self.status.setText('Đang chạy')
        self._update_buttons()

    def _on_finished(self, exit_code: int) -> None:
        self._read_worker_log()
        # A final line is not necessarily terminated with a newline after a crash.
        if self._log_buffer.strip():
            self._handle_line(self._log_buffer.decode('utf-8', errors='replace').rstrip('\r'))
            self._log_buffer = b''
        self._poll_timer.stop()
        if exit_code == 0 and self._saw_finished and self._current_files and all(
            p.is_file() for p in self._current_files
        ):
            self.status.setText('Hoàn thành')
            self._last_successful_files = self._current_files
        else:
            self.status.setText('Đã dừng / lỗi')
            self.progress_label.setText('Tiến trình dừng hoặc lỗi. Xem log để biết thêm chi tiết.')
            self._append_log(f'Tiến trình kết thúc (mã {exit_code}).')
        self._update_buttons()
