"""Redirect 301 Checker page, integrated as Tool SEO's fourth module."""
from __future__ import annotations

import json
import os
import sys
import tempfile
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QLabel,
    QGridLayout, QLineEdit, QMessageBox, QPlainTextEdit, QProgressBar, QPushButton,
    QScrollArea, QSpinBox, QSplitter, QVBoxLayout, QWidget,
)

from core.app_paths import default_workspace, project_root, resource_path
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore
from .engine import EVENT_PREFIX
from .profile_manager import is_legacy_profile, personal_profile
from .profile_selection import profile_choices, select_profile_choices
if sys.platform == "win32":
    from .attached_chrome import windows_chrome, normalize_hotkey
else:
    def windows_chrome():
        return []

    def normalize_hotkey(value):
        return (str(value or "click").lower(),)


def suggested_profile() -> Path:
    """Always use the signed-in Windows user's isolated Chrome profile."""
    return personal_profile()


class RedirectCheckerPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.settings = SettingsStore()
        self.runner = EngineProcessRunner(self)
        self._log_path: Path | None = None
        self._log_offset = 0
        self._log_buffer = b""
        self._stop_file: Path | None = None
        self._current_output: Path | None = None
        self._last_output: Path | None = None
        self._finished_event = False
        self._setup_required = False
        self._stopped_event = False
        self._worker_failed = False
        self._stop_requested = False
        self._auto_output = ""
        self._log_timer = QTimer(self)
        self._log_timer.setInterval(150)
        self._log_timer.timeout.connect(self._read_log)
        self._build_ui()
        self._restore_settings()
        self.runner.started.connect(self._on_started)
        self.runner.finished.connect(self._on_finished)
        self._update_buttons()

    def _picker(self, title: str, directory: bool = False):
        box = QWidget()
        layout = QHBoxLayout(box)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        edit = QLineEdit()
        edit.setPlaceholderText(title)
        button = QPushButton("Chọn…")
        button.setFixedWidth(76)
        layout.addWidget(edit, 1)
        layout.addWidget(button)

        def browse():
            previous = edit.text().strip()
            start = Path(previous).expanduser() if previous else default_workspace()
            if not start.is_dir() and directory:
                start = start.parent
            if directory:
                chosen = QFileDialog.getExistingDirectory(self, title, str(start))
            else:
                chosen, _ = QFileDialog.getOpenFileName(self, title, str(start), "Excel (*.xlsx)")
            if chosen:
                edit.setText(chosen)
        button.clicked.connect(browse)
        return box, edit, button

    def _open_http_helper_directory(self):
        from core.app_paths import extension_install_dir
        try:
            folder = extension_install_dir()
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder)))
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "Không mở được extension", str(exc))

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 18)
        root.setSpacing(12)

        header = QHBoxLayout()
        labels = QVBoxLayout()
        title = QLabel("Redirect 301 Checker")
        title.setObjectName("PageTitle")
        sub = QLabel("Redirect HTTP trên Chrome MB đang mở · 1–10 tab · Excel 7 cột · không yêu cầu đăng nhập.")
        sub.setObjectName("MutedText")
        sub.setWordWrap(True)
        labels.addWidget(title)
        labels.addWidget(sub)
        header.addLayout(labels, 1)
        self.status = QLabel("Sẵn sàng")
        self.status.setObjectName("StatusPill")
        header.addWidget(self.status, 0, Qt.AlignTop)
        root.addLayout(header)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        left = QWidget()
        form_layout = QVBoxLayout(left)
        form_layout.setContentsMargins(0, 0, 8, 0)
        form_layout.setSpacing(10)

        file_group = QGroupBox("Excel đầu vào và nơi lưu kết quả")
        form = QFormLayout(file_group)
        self.input_picker, self.input_edit, self.input_btn = self._picker("Chọn Excel chứa URL", False)
        self.output_picker, self.output_edit, self.output_btn = self._picker("Chọn thư mục Output", True)
        form.addRow("Excel nguồn", self.input_picker)
        form.addRow("Output", self.output_picker)
        form_layout.addWidget(file_group)

        settings_group = QGroupBox("Cấu hình kiểm tra")
        settings_form = QFormLayout(settings_group)
        self.resume_checkbox = QCheckBox("Chạy tiếp file kết quả đã dừng")
        self.resume_checkbox.setToolTip("Chỉ dùng khi chạy tiếp đúng Excel nguồn và cấu hình URL đích như lần trước.")
        self.resume_picker, self.resume_edit, self.resume_btn = self._picker("Chọn file kết quả trước đó", False)
        self.resume_btn.clicked.disconnect()
        self.resume_btn.clicked.connect(self._browse_resume)
        self.resume_checkbox.toggled.connect(self._update_resume_ui)
        self.start_row = QSpinBox()
        self.start_row.setRange(1, 1_000_000)
        self.start_row.setValue(1)
        self.start_row.setToolTip("Chọn 2 nếu hàng đầu của file Excel là tiêu đề.")
        self.url_column = QComboBox()
        self.url_column.addItems([chr(c) for c in range(65, 91)])
        self.expected_column = QComboBox()
        self.expected_column.addItem("Không kiểm tra URL đích", 0)
        for i in range(1, 27):
            self.expected_column.addItem(f"Cột {chr(i + 64)}", i)
        self.expected_column.setToolTip("Nếu file có URL B kỳ vọng, chọn cột B để so với Final URL.")
        settings_form.addRow("Chạy tiếp", self.resume_checkbox)
        settings_form.addRow("File tiếp tục", self.resume_picker)
        settings_form.addRow("Hàng bắt đầu", self.start_row)
        settings_form.addRow("Cột URL cũ", self.url_column)
        settings_form.addRow("URL đích kỳ vọng", self.expected_column)
        self.stt_column = QComboBox()
        self.stt_column.addItem("Tự đánh STT (1..N)", 0)
        for i in range(1, 27):
            self.stt_column.addItem(f"Cột {chr(64+i)}", i)
        self.stt_column.setToolTip("Nếu Excel đã có STT, chọn cột tương ứng để dùng làm ID duy nhất. STT không được trùng.")
        settings_form.addRow("Cột STT đầu vào", self.stt_column)
        self.execution_mode = QComboBox()
        # v18.4 engine only implements mb_extension (the real signed-in MB
        # Chrome HTTP Helper). Do not show unsupported attached/windows modes.
        self.execution_mode.addItem("Chrome MB đang mở – thu thập HTTP trực tiếp (extension hỗ trợ)", "mb_extension")
        self.execution_mode.currentIndexChanged.connect(self._on_execution_mode_changed)
        settings_form.addRow("Chế độ Chrome", self.execution_mode)
        self.parallel_combo = QComboBox()
        # Cho phép chọn chính xác từng mức 1..10, không chỉ 1/5/10 như trước.
        for count in range(1, 11):
            label = ("1 Chrome (tuần tự)" if count == 1
                     else f"{count} Chrome (song song)")
            self.parallel_combo.addItem(label, count)
        self.parallel_combo.currentIndexChanged.connect(self._update_profile_selection)
        self.parallel_combo.setToolTip(
            "MacBook Air M5: khuyến nghị 2–3 tab để tránh áp lực RAM. "
            "Có thể chọn 1–10 tab, nhưng 5–10 tab có thể khiến Chrome dùng nhiều GB RAM. "
            "HTTP Helper tự giải phóng trang sau mỗi URL và tạo lại tab theo chu kỳ."
        )
        settings_form.addRow("Số tab Chrome (Mac: nên 2–3)", self.parallel_combo)
        self.chrome_window_box = QWidget()
        window_row = QHBoxLayout(self.chrome_window_box)
        window_row.setContentsMargins(0, 0, 0, 0)
        self.chrome_window_combo = QComboBox()
        self.chrome_window_combo.setToolTip("Chọn cửa sổ Chrome MB đang mở và đăng nhập. Tool sẽ xác minh Profile Path trước khi thao tác.")
        window_row.addWidget(self.chrome_window_combo, 1)
        self.chrome_refresh_btn = QPushButton("Làm mới")
        self.chrome_refresh_btn.clicked.connect(self._refresh_chrome_windows)
        window_row.addWidget(self.chrome_refresh_btn)
        settings_form.addRow("Cửa sổ Chrome MB", self.chrome_window_box)
        self.lrt_hotkey_edit = QLineEdit("click")
        self.lrt_hotkey_edit.setToolTip("Nhập click để bấm biểu tượng Link Redirect Trace đã ghim trên Chrome; hoặc nhập Ctrl+Shift+Y nếu muốn dùng phím tắt.")
        settings_form.addRow("Mở LRT (click/phím tắt)", self.lrt_hotkey_edit)
        self.attached_note = QLabel("Dùng Chrome MB đã đăng nhập, KHÔNG dùng ChromeDriver. Nhập click để bấm icon LRT đã ghim. Đọc qua UI Automation trước, clipboard dự phòng; thiếu bằng chứng sẽ dừng. Không thao tác chuột/bàn phím khi tool chạy.")
        self.attached_note.setWordWrap(True)
        self.attached_note.setObjectName("MutedText")
        settings_form.addRow("", self.attached_note)
        self.mb_launch_gap = QComboBox()
        for seconds, name in ((0, "0 giây – mở đồng thời"),
                              (1, "1 giây – giãn cách nhẹ"),
                              (2, "2 giây – cân bằng"),
                              (5, "5 giây – thận trọng")):
            self.mb_launch_gap.addItem(name, seconds)
        self.mb_launch_gap.setToolTip(
            "MacBook Air M5: nên giãn cách 2 giây khi bắt đầu URL mới; "
            "điều này giảm tải đột ngột nhưng không thay thế việc giới hạn số tab."
        )
        settings_form.addRow("Giãn cách mở URL (HTTP)", self.mb_launch_gap)
        self.mb_extension_box = QWidget()
        mb_extension_layout = QVBoxLayout(self.mb_extension_box)
        mb_extension_layout.setContentsMargins(0, 0, 0, 0)
        self.mb_extension_note = QLabel(
            "Dùng Chrome MB + extension Tool SEO HTTP riêng (không cần ChromeDriver, không bắt buộc login). "
            "Cài extension tại chrome://extensions → Developer mode → Load unpacked. "
            "Tool tạo tab theo số lượng đã chọn, tự giải phóng trang sau khi lưu và tạo lại tab theo chu kỳ. "
            "Sau khi bấm Bắt đầu, lấy MÃ KẾT NỐI từ Nhật ký, bấm icon extension Tool SEO "
            "trong Chrome MB và dán mã. LRT hiện có vẫn giữ để đối chiếu thủ công."
        )
        self.mb_extension_note.setWordWrap(True)
        self.mb_extension_note.setObjectName("MutedText")
        self.mb_extension_open_btn = QPushButton("Mở thư mục extension hỗ trợ")
        self.mb_extension_open_btn.clicked.connect(self._open_http_helper_directory)
        mb_extension_layout.addWidget(self.mb_extension_note)
        mb_extension_layout.addWidget(self.mb_extension_open_btn)
        settings_form.addRow("", self.mb_extension_box)
        form_layout.addWidget(settings_group)
        if sys.platform == "win32":
            self._refresh_chrome_windows()

        profile_group = QGroupBox("Chọn Chrome user / profile tham gia")
        profile_form = QVBoxLayout(profile_group)
        primary_row = QFormLayout()
        self.profile_edit = QLineEdit()
        self.profile_edit.setToolTip(
            "Đường dẫn dữ liệu cho Chrome 01 (LRT chính). "
            "Chrome thường dùng thư mục Google Chrome riêng, không dùng đường dẫn này."
        )
        self.profile_edit.editingFinished.connect(self._refresh_profile_choices)
        primary_row.addRow("Thư mục Chrome 01", self.profile_edit)
        profile_form.addLayout(primary_row)

        toolbar = QHBoxLayout()
        self.selected_count_label = QLabel("Đã chọn: 0")
        self.selected_count_label.setObjectName("MutedText")
        toolbar.addWidget(self.selected_count_label, 1)
        self.refresh_profiles_btn = QPushButton("Làm mới danh sách")
        self.refresh_profiles_btn.clicked.connect(self._refresh_profile_choices)
        toolbar.addWidget(self.refresh_profiles_btn)
        profile_form.addLayout(toolbar)

        profile_scroll = QScrollArea()
        profile_scroll.setWidgetResizable(True)
        profile_scroll.setMinimumHeight(152)
        profile_scroll.setMaximumHeight(184)
        self.profile_container = QWidget()
        self.profile_grid = QGridLayout(self.profile_container)
        self.profile_grid.setContentsMargins(4, 2, 4, 2)
        self.profile_grid.setSpacing(6)
        profile_scroll.setWidget(self.profile_container)
        profile_form.addWidget(profile_scroll)
        self.profile_selection_note = QLabel(
            "Chế độ tab tích 1 profile; chế độ cửa sổ tích đúng số profile. Chrome thường cần đóng trước khi chạy."
        )
        self.profile_selection_note.setObjectName("MutedText")
        self.profile_selection_note.setWordWrap(True)
        profile_form.addWidget(self.profile_selection_note)
        self._profile_checks = {}
        form_layout.addWidget(profile_group)
        self._refresh_profile_choices()

        help_text = QLabel(
            "<b>Quy trình:</b> Excel A = URL cũ; B = URL mới (nếu có). "
            "Chọn hàng bắt đầu 2 nếu Excel có header. "
            "Chế độ cửa sổ: tích đủ profile. Chế độ tab: tích đúng 1 profile. "
            "Chrome 01–10 là các profile LRT độc lập; Chrome thường là Chrome cá nhân "
            "đã phát hiện trên máy. Không thể chọn hai Chrome thường cùng lúc, "
            "vì chúng chia sẻ một thư mục User Data. Chrome thường phải đóng "
            "hoàn toàn và có sẵn extension LRT trước khi chạy tool. "
            "Profile LRT riêng thiếu extension sẽ mở Chrome Web Store để cài một lần. "
            "Chế độ Chrome MB đang mở (LRT) dùng UI Automation/clipboard. "
            "Chế độ Chrome MB (HTTP trực tiếp) cần cài extension hỗ trợ từ thư mục chrome_mb_http_helper, "
            "giữ dashboard của extension mở và nhập mã kết nối hiện trong Nhật ký. "
            "không khởi động ChromeDriver, không lấy/copy cookie hoặc mật khẩu.<br>"
            "<b>Output:</b> đúng 7 cột STT, Link, Final URL, Final Status, Chain, Trạng thái, Note. "
            "Cảnh báo không có HTTP 301 / URL đích sai được ghi trong Note, không thêm cột QA. "
            "Lượt chạy mới không ghi đè; có thể chạy tiếp file đã dừng."
        )
        help_text.setObjectName("MutedText")
        help_text.setWordWrap(True)
        form_layout.addWidget(help_text)

        sample_row = QHBoxLayout()
        self.sample_btn = QPushButton("Mở file Excel mẫu")
        self.sample_btn.clicked.connect(self._open_sample)
        sample_row.addWidget(self.sample_btn)
        sample_row.addStretch()
        form_layout.addLayout(sample_row)

        action_row = QHBoxLayout()
        self.run_btn = QPushButton("▶  Bắt đầu kiểm tra")
        self.run_btn.setObjectName("PrimaryButton")
        self.run_btn.setMinimumHeight(42)
        self.stop_btn = QPushButton("■  Dừng sau URL hiện tại")
        self.stop_btn.setMinimumHeight(42)
        self.run_btn.clicked.connect(self.start_run)
        self.stop_btn.clicked.connect(self.stop_run)
        action_row.addWidget(self.run_btn, 2)
        action_row.addWidget(self.stop_btn, 1)
        form_layout.addLayout(action_row)

        open_row = QHBoxLayout()
        self.open_result_btn = QPushButton("Mở file kết quả")
        self.open_folder_btn = QPushButton("Mở thư mục")
        self.open_result_btn.clicked.connect(self._open_result)
        self.open_folder_btn.clicked.connect(self._open_folder)
        open_row.addWidget(self.open_result_btn)
        open_row.addWidget(self.open_folder_btn)
        form_layout.addLayout(open_row)
        form_layout.addStretch(1)

        right = QWidget()
        monitor = QVBoxLayout(right)
        monitor.setContentsMargins(8, 0, 0, 0)
        self.progress = QProgressBar()
        self.progress.setRange(0, 1)
        self.progress.setFormat("0 / 0 URL")
        monitor.addWidget(self.progress)
        self.progress_label = QLabel("Chưa chạy")
        self.progress_label.setObjectName("MutedText")
        monitor.addWidget(self.progress_label)
        summary_group = QGroupBox("Tổng hợp QA 301")
        summary = QFormLayout(summary_group)
        self.total_label = QLabel("—")
        self.ok_label = QLabel("—")
        self.bad_label = QLabel("—")
        self.error_label = QLabel("—")
        for title, field in (("URL đã xử lý", self.total_label),
                             ("Đạt 301 → 200", self.ok_label),
                             ("Có vấn đề", self.bad_label),
                             ("Cảnh báo kiểm tra", self.error_label)):
            summary.addRow(title, field)
        monitor.addWidget(summary_group)
        log_group = QGroupBox("Nhật ký kiểm tra")
        log_layout = QVBoxLayout(log_group)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(4000)
        log_layout.addWidget(self.log)
        monitor.addWidget(log_group, 1)
        left_scroll = QScrollArea()
        left_scroll.setWidgetResizable(True)
        left_scroll.setFrameShape(QScrollArea.NoFrame)
        left_scroll.setWidget(left)
        splitter.addWidget(left_scroll)
        splitter.addWidget(right)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        splitter.setSizes([620, 515])
        root.addWidget(splitter, 1)
        self.controls = [self.input_edit, self.input_btn, self.output_edit,
                         self.output_btn, self.start_row, self.url_column,
                         self.expected_column, self.stt_column, self.execution_mode, self.parallel_combo,
                         self.chrome_window_combo, self.chrome_refresh_btn, self.lrt_hotkey_edit,
                         self.profile_edit, self.mb_launch_gap, self.sample_btn,
                         self.refresh_profiles_btn,
                         self.resume_checkbox, self.resume_edit, self.resume_btn]
        self.input_edit.textChanged.connect(self._auto_output_from_input)

    def _refresh_chrome_windows(self):
        if not hasattr(self, 'chrome_window_combo'):
            return
        current = self.chrome_window_combo.currentData()
        self.chrome_window_combo.clear()
        for hwnd, title in windows_chrome():
            self.chrome_window_combo.addItem(f"{title[:82]} (HWND {hwnd})", hwnd)
        if current:
            idx = self.chrome_window_combo.findData(current)
            if idx >= 0:
                self.chrome_window_combo.setCurrentIndex(idx)
        if self.chrome_window_combo.count() == 0:
            self.chrome_window_combo.addItem("Chưa tìm thấy Chrome – hãy mở Chrome MB", 0)

    def _on_execution_mode_changed(self, *_):
        if hasattr(self, "parallel_combo"):
            current_mode = self.execution_mode.currentData()
            tabs = current_mode in ("tabs", "attached", "mb_extension")
            attached = current_mode == "attached"
            if hasattr(self, 'chrome_window_box'):
                self.chrome_window_box.setVisible(attached)
                self.lrt_hotkey_edit.setVisible(attached)
                self.attached_note.setVisible(attached)
                self.mb_extension_box.setVisible(current_mode == "mb_extension")
                self.mb_launch_gap.setVisible(current_mode == "mb_extension")
                # Hide the form labels, not just the interactive fields.
                form = self.chrome_window_box.parentWidget().layout()
                if isinstance(form, QFormLayout):
                    for field in (self.chrome_window_box, self.lrt_hotkey_edit, self.attached_note, self.mb_extension_box, self.mb_launch_gap):
                        label = form.labelForField(field)
                        if label is not None:
                            label.setVisible(current_mode == "mb_extension" if field is self.mb_launch_gap else attached)
            for index in range(self.parallel_combo.count()):
                count = int(self.parallel_combo.itemData(index))
                unit = "tab" if tabs else "Chrome"
                suffix = " (tuần tự)" if count == 1 else " (song song)"
                self.parallel_combo.setItemText(index, f"{count} {unit}{suffix}")
        self._update_profile_selection()

    def _checked_profile_keys(self) -> list[str]:
        return [key for key, checkbox in self._profile_checks.items() if checkbox.isChecked()]

    def _restore_profile_keys(self, keys: list[str]):
        saved = set(keys)
        for key, checkbox in self._profile_checks.items():
            checkbox.blockSignals(True)
            checkbox.setChecked(key in saved)
            checkbox.blockSignals(False)
        self._update_profile_selection()

    def _refresh_profile_choices(self):
        checked = set(self._checked_profile_keys())
        while self.profile_grid.count():
            item = self.profile_grid.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()
        self._profile_checks = {}
        try:
            choices = profile_choices(Path(self.profile_edit.text().strip()).expanduser()
                                      if self.profile_edit.text().strip() else suggested_profile())
        except (OSError, ValueError):
            choices = profile_choices(suggested_profile())
        for index, choice in enumerate(choices):
            checkbox = QCheckBox(choice.label)
            checkbox.setToolTip(f"{choice.data_dir} / {choice.profile_name}")
            checkbox.setChecked(choice.key in checked)
            checkbox.toggled.connect(self._update_profile_selection)
            self.profile_grid.addWidget(checkbox, index // 2, index % 2)
            self._profile_checks[choice.key] = checkbox
        self._update_profile_selection()

    def _update_profile_selection(self, *_):
        if not hasattr(self, "_profile_checks"):
            return
        keys = self._checked_profile_keys()
        total = int(self.parallel_combo.currentData() or 1)
        tab_mode = self.execution_mode.currentData() in ("tabs", "attached", "mb_extension")
        wanted = 1 if tab_mode else total
        count = len(keys)
        self.selected_count_label.setText(f"Đã tích {count}/{wanted} profile")
        if count != wanted:
            message = ("Chế độ nhiều tab chỉ tích đúng 1 Chrome profile." if tab_mode
                       else f"Cần tích đúng {wanted} Chrome profile trước khi bắt đầu.")
            valid = False
        else:
            try:
                profile = Path(self.profile_edit.text().strip()).expanduser() if self.profile_edit.text().strip() else suggested_profile()
                select_profile_choices(keys, profile)
                if self.execution_mode.currentData() == "mb_extension":
                    message = f"Chọn Chrome MB đã mở để cài extension HTTP hỗ trợ; tối đa {total} tab. Profile tích chọn chỉ để xác nhận ý định."
                else:
                    message = (f"Đã chọn 1 profile để chạy {total} tab (LRT đọc lần lượt)." if tab_mode
                               else "Đã chọn đúng số profile. Mỗi cửa sổ dùng một profile riêng.")
                valid = True
            except ValueError as exc:
                valid, message = False, str(exc)
        self.profile_selection_note.setText(message)
        if hasattr(self, "run_btn"):
            self.run_btn.setEnabled(valid and not self.runner.is_running())

    def _restore_settings(self):
        self.input_edit.setText(str(self.settings.value("lrt_input", "") or ""))
        self.output_edit.setText(str(self.settings.value("lrt_output_dir", "") or ""))
        saved_profile = str(self.settings.value("lrt_profile", "") or "").strip()
        # Legacy C:\ profile was shared by machine and may belong to another
        # Windows account. Migrate that saved setting to this account's AppData.
        if not saved_profile or is_legacy_profile(saved_profile):
            saved_profile = str(suggested_profile())
        self.profile_edit.setText(saved_profile)
        self.start_row.setValue(int(self.settings.value("lrt_start_row", 1) or 1))
        self.url_column.setCurrentIndex(max(0, min(25, int(self.settings.value("lrt_url_col", 1) or 1) - 1)))
        self.expected_column.setCurrentIndex(max(0, min(26, int(self.settings.value("lrt_expected_col", 0) or 0))))
        self.stt_column.setCurrentIndex(max(0, min(26, int(self.settings.value("lrt_stt_col", 0) or 0))))
        saved_mode = str(self.settings.value("lrt_execution_mode", "windows") or "windows")
        saved_index = self.execution_mode.findData(saved_mode)
        self.execution_mode.setCurrentIndex(saved_index if saved_index >= 0 else max(0, self.execution_mode.findData("mb_extension")))
        try:
            worker_count = int(self.settings.value("lrt_parallel_workers", 2) or 2)
        except (TypeError, ValueError):
            worker_count = 2
        worker_count = worker_count if 1 <= worker_count <= 10 else 2
        self.parallel_combo.setCurrentIndex(self.parallel_combo.findData(worker_count))
        self._on_execution_mode_changed()
        self.lrt_hotkey_edit.setText(str(self.settings.value("lrt_attached_hotkey", "click") or "click"))
        try:
            saved_gap = int(self.settings.value("lrt_mb_http_gap", 2))
        except (TypeError, ValueError):
            saved_gap = 0
        self.mb_launch_gap.setCurrentIndex(max(0, self.mb_launch_gap.findData(saved_gap)))
        saved_hwnd = int(self.settings.value("lrt_attached_hwnd", 0) or 0)
        ix = self.chrome_window_combo.findData(saved_hwnd)
        if ix >= 0:
            self.chrome_window_combo.setCurrentIndex(ix)
        self.resume_edit.setText(str(self.settings.value("lrt_resume_path", "") or ""))
        self._update_resume_ui()
        saved_keys = str(self.settings.value("lrt_selected_profiles", "") or "")
        if saved_keys:
            self._restore_profile_keys(saved_keys.split(","))
        else:
            self._restore_profile_keys([f"managed:{i:02d}" for i in range(1, worker_count + 1)])
        self._update_profile_selection()
        self._auto_output_from_input()

    def _browse_resume(self):
        start = self.resume_edit.text().strip() or self.output_edit.text().strip() or str(default_workspace())
        chosen, _ = QFileDialog.getOpenFileName(self, "Chọn file LRT đã dừng", start, "Excel (*.xlsx)")
        if chosen:
            self.resume_edit.setText(chosen)

    def _update_resume_ui(self):
        enabled = self.resume_checkbox.isChecked() and not self.runner.is_running()
        self.resume_edit.setEnabled(enabled)
        self.resume_btn.setEnabled(enabled)

    def _save_settings(self):
        items = {
            "lrt_input": self.input_edit.text().strip(),
            "lrt_output_dir": self.output_edit.text().strip(),
            "lrt_profile": self.profile_edit.text().strip(),
            "lrt_start_row": self.start_row.value(),
            "lrt_url_col": self.url_column.currentIndex() + 1,
            "lrt_expected_col": self.expected_column.currentData(),
            "lrt_stt_col": self.stt_column.currentData(),
            "lrt_execution_mode": self.execution_mode.currentData(),
            "lrt_attached_hwnd": self.chrome_window_combo.currentData() or 0,
            "lrt_attached_hotkey": self.lrt_hotkey_edit.text().strip(),
            "lrt_resume_path": self.resume_edit.text().strip(),
            "lrt_parallel_workers": self.parallel_combo.currentData(),
            "lrt_mb_http_gap": self.mb_launch_gap.currentData(),
            "lrt_selected_profiles": ",".join(self._checked_profile_keys()),
        }
        for key, value in items.items():
            self.settings.set_value(key, value)

    def _auto_output_from_input(self):
        path = self.input_edit.text().strip()
        if path:
            parent = Path(path).expanduser().parent
            suggested = str(parent if parent.is_dir() else default_workspace())
            if not self.output_edit.text().strip() or self.output_edit.text().strip() == self._auto_output:
                self.output_edit.setText(suggested)
            self._auto_output = suggested

    def _open_sample(self):
        self._launch(resource_path("samples/redirect_checker/Mau_Redirect_Checker.xlsx"))

    @staticmethod
    def _launch(path: Path):
        return path.is_file() and QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))

    def _open_result(self):
        file = self._current_output or self._last_output
        if not file or not self._launch(file):
            QMessageBox.information(self, "Chưa có file", "Chưa có file kết quả để mở.")

    def _open_folder(self):
        file = self._current_output or self._last_output
        folder = file.parent if file else Path(self.output_edit.text().strip()).expanduser()
        if not folder.is_dir() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder))):
            QMessageBox.warning(self, "Không mở được", f"Thư mục không tồn tại: {folder}")

    def _update_buttons(self):
        active = self.runner.is_running()
        self.run_btn.setEnabled(not active)
        self.stop_btn.setEnabled(active and not self._stop_requested)
        for widget in self.controls:
            widget.setEnabled(not active)
        self.open_result_btn.setEnabled(bool(self._current_output and self._current_output.is_file()
                                             or self._last_output and self._last_output.is_file()))
        self.open_folder_btn.setEnabled(bool(self.output_edit.text().strip()))
        for check in self._profile_checks.values():
            check.setEnabled(not active)
        self._update_profile_selection()
        self._update_resume_ui()

    def _append(self, message: str):
        if message:
            self.log.appendPlainText(message)
            bar = self.log.verticalScrollBar()
            bar.setValue(bar.maximum())

    def _read_log(self):
        if not self._log_path or not self._log_path.is_file():
            return
        try:
            with self._log_path.open("rb") as fp:
                fp.seek(self._log_offset)
                chunk = fp.read()
                self._log_offset = fp.tell()
        except OSError:
            return
        parts = (self._log_buffer + chunk).split(b"\n")
        self._log_buffer = parts.pop()
        for part in parts:
            self._handle_line(part.decode("utf-8", errors="replace").rstrip("\r"))

    def _handle_line(self, line: str):
        if not line.startswith(EVENT_PREFIX):
            self._append(line)
            return
        try:
            payload = json.loads(line[len(EVENT_PREFIX):])
        except ValueError:
            self._append(line)
            return
        event = payload.get("event")
        if event == "started":
            self._current_output = Path(payload["output_file"])
            total = int(payload.get("total", 0))
            self.progress.setRange(0, max(1, total))
            initial = int(payload.get("processed", 0))
            self.progress.setValue(initial)
            self.progress.setFormat(f"{initial} / {total} URL")
            self.total_label.setText(str(initial))
            self.ok_label.setText(str(payload.get("good", 0)))
            self.bad_label.setText(str(payload.get("bad", 0)))
            self.error_label.setText("0")
            self.progress_label.setText(f"Đang quét {total} URL…")
            self._append("File kết quả: " + str(self._current_output))
        elif event in ("progress", "finished", "stopped"):
            current = int(payload.get("processed", 0))
            total = int(payload.get("total", 0))
            self.progress.setRange(0, max(1, total))
            self.progress.setValue(min(current, self.progress.maximum()))
            self.progress.setFormat(f"{current} / {total} URL")
            self.total_label.setText(str(current))
            self.ok_label.setText(str(payload.get("good", 0)))
            self.bad_label.setText(str(payload.get("bad", 0)))
            self.error_label.setText(str(payload.get("errors", 0)))
            self.progress_label.setText(f"Đã xử lý {current} / {total} URL")
            if event in ("finished", "stopped"):
                self._finished_event = event == "finished"
                self._stopped_event = event == "stopped"
                self._worker_failed = bool(payload.get("incomplete"))
                if payload.get("output_file"):
                    self._current_output = Path(payload["output_file"])
                self._append("Đã hoàn thành và lưu file." if event == "finished" else "Đã dừng an toàn và lưu file.")
        elif event == "profile_switched":
            chosen = str(payload.get("profile", "") or "")
            if chosen:
                self.profile_edit.setText(chosen)
                self.settings.set_value("lrt_profile", chosen)
                self._append("Đã tự tạo/chuyển sang Chrome profile dùng được: " + chosen)
                if payload.get("reason"):
                    self._append("Lý do đổi profile: " + str(payload["reason"]))
        elif event == "extension_required":
            self._setup_required = True
            profiles = payload.get("profiles") or [payload.get("profile", "")]
            self._append(f"Có {len(profiles)} Chrome profile cần cài Link Redirect Trace một lần:")
            for path in profiles:
                if path:
                    self._append("  - " + str(path))
            self._append("Cài LRT vào từng Chrome vừa mở, đóng hoàn toàn các cửa sổ đó, rồi chạy lại.")
        elif event == "error":
            self._append("LỖI: " + str(payload.get("message", "Không rõ")))
        self._update_buttons()

    def start_run(self):
        if self.runner.is_running():
            return
        input_path = Path(self.input_edit.text().strip()).expanduser()
        folder = Path(self.output_edit.text().strip()).expanduser()
        profile_text = self.profile_edit.text().strip()
        if not input_path.is_file() or input_path.suffix.lower() != ".xlsx":
            QMessageBox.warning(self, "Thiếu Excel", "Vui lòng chọn file Excel .xlsx hợp lệ.")
            return
        if not self.output_edit.text().strip() or (folder.exists() and not folder.is_dir()):
            QMessageBox.warning(self, "Sai Output", "Hãy chọn thư mục Output hợp lệ.")
            return
        resume = self.resume_checkbox.isChecked()
        resume_path = Path(self.resume_edit.text().strip()).expanduser() if resume else None
        if resume and (not self.resume_edit.text().strip() or not resume_path.is_file()):
            QMessageBox.warning(self, "Thiếu file chạy tiếp", "Hãy chọn file Excel kết quả LRT từ lượt trước.")
            return
        if not profile_text:
            QMessageBox.warning(self, "Thiếu profile", "Hãy điền đường dẫn Chrome 01 (LRT chính).")
            return
        selected_keys = self._checked_profile_keys()
        expected_count = (1 if self.execution_mode.currentData() in ("tabs", "attached", "mb_extension")
                          else int(self.parallel_combo.currentData()))
        if len(selected_keys) != expected_count:
            QMessageBox.warning(
                self, "Chưa chọn đủ Chrome profile",
                f"Bạn chọn chạy {expected_count} Chrome đồng thời nhưng mới tích "
                f"{len(selected_keys)} profile. Hãy tích đúng {expected_count} profile."
            )
            return
        attached = self.execution_mode.currentData() == "attached"
        mb_extension = self.execution_mode.currentData() == "mb_extension"
        if mb_extension and QMessageBox.question(
            self, "Chế độ HTTP trực tiếp trong Chrome MB",
            "Tool không khởi chạy Chrome mới, không đọc popup LRT. "
            "Cần cài extension Tool SEO HTTP vào chính Chrome MB đang đăng nhập. "
            "Extension chỉ theo dõi các tab mà nó tạo, gửi URL và HTTP status đến 127.0.0.1. "
            "Bạn sẽ phải dán mã kết nối từ Nhật ký sau khi bấm Bắt đầu. "
            "Không cài extension nếu chính sách của tổ chức không cho phép.\n\n"
            + ("CẢNH BÁO RAM TRÊN MAC: bạn đã chọn từ 5 tab trở lên. "
               "Trang web nặng có thể khiến Chrome dùng nhiều GB RAM, ngay cả khi "
               "tool tự giải phóng tab. Khuyến nghị 2–3 tab và giãn cách 2 giây.\n\n"
               if int(self.parallel_combo.currentData() or 1) >= 5 else "")
            + "Tiếp tục?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        ) != QMessageBox.Yes:
            return
        if attached:
            if not self.chrome_window_combo.currentData():
                QMessageBox.warning(self, "Chưa chọn Chrome MB", "Mở Chrome MB đã đăng nhập, nhấn Làm mới và chọn đúng cửa sổ.")
                return
            try:
                normalize_hotkey(self.lrt_hotkey_edit.text())
            except ValueError as exc:
                QMessageBox.warning(self, "Phím tắt LRT sai", str(exc))
                return
            if QMessageBox.question(
                self, "Điều khiển Chrome MB đang mở",
                "Tool sẽ điều khiển cửa sổ Chrome MB bạn đã chọn bằng bàn phím, "
                "mở các tab kiểm tra và đọc popup LRT. Tool KHÔNG khởi động ChromeDriver, "
                "không đọc mật khẩu hay cookie.\n\n"
                "Vui lòng KHÔNG sử dụng chuột/bàn phím hoặc chuyển cửa sổ trong khi chạy. "
                "Các tab kiểm tra sẽ được đóng khi hoàn tất.\n\nTiếp tục?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
            ) != QMessageBox.Yes:
                return
        try:
            select_profile_choices(selected_keys, Path(profile_text).expanduser())
        except ValueError as exc:
            QMessageBox.warning(self, "Lựa chọn Chrome không hợp lệ", str(exc))
            return
        try:
            folder.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            QMessageBox.critical(self, "Không tạo được thư mục", str(exc))
            return
        self._save_settings()
        self._current_output = None
        self._finished_event = False
        self._setup_required = False
        self._stopped_event = False
        self._worker_failed = False
        self._stop_requested = False
        self.log.clear()
        self.status.setText("Đang khởi động…")
        self.progress.setRange(0, 0)
        self.progress_label.setText(
            "Đang chờ kết nối extension HTTP trên Chrome MB…" if self.execution_mode.currentData() == "mb_extension"
            else ("Đang xác minh Chrome MB đã mở…" if attached else "Đang khởi động Chrome và extension…")
        )
        for label in (self.total_label, self.ok_label, self.bad_label, self.error_label):
            label.setText("—")
        temp = Path(tempfile.gettempdir()) / "ToolSEO_LRTLogs"
        temp.mkdir(parents=True, exist_ok=True)
        tag = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        self._log_path = temp / f"lrt_{tag}.log"
        self._stop_file = temp / f"lrt_stop_{tag}.flag"
        self._log_offset = 0
        self._log_buffer = b""
        args = [
            str(input_path.resolve()), "--output-dir", str(folder.resolve()),
            "--start-row", str(self.start_row.value()),
            "--url-column", str(self.url_column.currentIndex() + 1),
            "--expected-column", str(self.expected_column.currentData()),
            "--stt-column", str(self.stt_column.currentData()),
            "--execution-mode", str(self.execution_mode.currentData()),
            "--profile-dir", str(Path(profile_text).expanduser().resolve()),
            "--stop-file", str(self._stop_file),
            "--parallel-workers", str(self.parallel_combo.currentData()),
            "--http-launch-gap-seconds", str(self.mb_launch_gap.currentData() or 0),
            "--selected-profiles", ",".join(selected_keys),
            "--chrome-hwnd", str(self.chrome_window_combo.currentData() or 0),
            "--lrt-hotkey", self.lrt_hotkey_edit.text().strip(),
        ]
        if resume and resume_path is not None:
            args.extend(["--resume-output", str(resume_path.resolve())])
        self._log_timer.start()
        try:
            self.runner.start(project_root() / "app.py", args, folder,
                              env_overrides={"GPT_TOOL_WORKER_LOG_FILE": str(self._log_path)},
                              worker_marker="--redirect-worker")
        except Exception as exc:
            self._log_timer.stop()
            self.status.setText("Không khởi động được")
            QMessageBox.critical(self, "Không chạy được", str(exc))
        self._update_buttons()

    def stop_run(self):
        if not self.runner.is_running() or self._stop_requested:
            return
        if QMessageBox.question(
            self, "Dừng kiểm tra",
            "Tool sẽ dừng sau nhóm URL đang kiểm tra, lưu các kết quả đã xác minh. "
            "Chế độ Chrome MB đang mở sẽ KHÔNG đóng trình duyệt của bạn. Tiếp tục?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        ) == QMessageBox.Yes:
            try:
                if self._stop_file:
                    self._stop_file.write_text("stop", encoding="utf-8")
                self._stop_requested = True
                self.status.setText("Đang dừng…")
                self._append("Đã yêu cầu dừng sau các URL hiện đang kiểm tra.")
                self._update_buttons()
            except OSError as exc:
                QMessageBox.warning(self, "Không thể dừng", str(exc))

    def _on_started(self):
        self.status.setText("Đang kiểm tra")
        self._update_buttons()

    def _on_finished(self, code: int):
        self._read_log()
        if self._log_buffer.strip():
            self._handle_line(self._log_buffer.decode("utf-8", errors="replace").rstrip("\r"))
            self._log_buffer = b""
        self._log_timer.stop()
        if self._current_output and self._current_output.is_file():
            self._last_output = self._current_output
        if code == 0 and self._finished_event:
            self.status.setText("Hoàn thành")
            self.progress_label.setText("Đã xuất file Excel kiểm tra redirect.")
        elif self._worker_failed:
            self.status.setText("Có lỗi (đã lưu kết quả)")
            self.progress_label.setText("Một hoặc nhiều Chrome lỗi. File đã lưu; có thể Chạy tiếp.")
        elif self._stopped_event:
            self.status.setText("Đã dừng")
            self.progress_label.setText("Đã lưu phần kết quả và đóng phiên Chrome.")
        elif self._setup_required or code == 3:
            self.status.setText("Cần cài extension")
            self.progress_label.setText("Cài LRT trên Chrome vừa mở → đóng Chrome → chạy lại.")
        else:
            self.status.setText("Có lỗi")
            self._append(f"Worker đã kết thúc (mã {code}). Xem log để biết chi tiết.")
        self._stop_requested = False
        self._update_buttons()
