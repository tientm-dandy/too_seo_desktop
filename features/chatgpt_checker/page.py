from __future__ import annotations

import json
import os
import re
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from openpyxl import load_workbook

from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import default_chrome_user_data_dir, default_workspace, project_root, resource_path
from core.chrome_profile_cache import (
    chrome_profile_cache_root,
    clear_all_chrome_profile_cache,
    directory_size_bytes,
    format_size,
    invalidate_profile_cache,
    profile_cache_dir,
)
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore
from .chrome_profiles import ChromeProfileInfo, load_profiles
from .log_parser import (
    parse_excel_path,
    parse_image_dir,
    parse_keywords,
    parse_progress,
    parse_result,
    parse_ui_event,
)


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
            value, _ = QFileDialog.getOpenFileName(self, "Chọn file", initial, self.file_filter)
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


class ApiKeyListEditor(QWidget):
    """Compact ordered ImgBB API-key editor with + / - controls."""

    changed = Signal()

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self._rows: list[tuple[QWidget, QLineEdit, QToolButton]] = []
        self._visible = False

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(5)

        self.rows_layout = QVBoxLayout()
        self.rows_layout.setContentsMargins(0, 0, 0, 0)
        self.rows_layout.setSpacing(5)
        root.addLayout(self.rows_layout)

        controls = QHBoxLayout()
        controls.setContentsMargins(0, 0, 0, 0)
        controls.setSpacing(6)
        self.add_button = QToolButton()
        self.add_button.setText("+")
        self.add_button.setFixedSize(30, 30)
        self.add_button.setToolTip("Thêm ImgBB API key")
        self.add_button.clicked.connect(lambda _checked=False: self.add_key(""))
        self.visibility_button = QToolButton()
        self.visibility_button.setText("Hiện")
        self.visibility_button.setCheckable(True)
        self.visibility_button.setToolTip("Hiện / ẩn tất cả API key")
        self.visibility_button.toggled.connect(self.set_keys_visible)
        hint = QLabel("Key bị Rate limit sẽ tự chuyển sang key kế tiếp.")
        hint.setObjectName("MutedText")
        controls.addWidget(self.add_button)
        controls.addWidget(self.visibility_button)
        controls.addWidget(hint, 1)
        root.addLayout(controls)

        self.add_key("")

    def add_key(self, value: str = "") -> None:
        row = QWidget(self)
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        edit = QLineEdit()
        edit.setText(str(value or ""))
        edit.setEchoMode(QLineEdit.Normal if self._visible else QLineEdit.Password)
        edit.textChanged.connect(lambda _text: self.changed.emit())
        minus = QToolButton()
        minus.setText("−")
        minus.setFixedSize(30, 30)
        minus.setToolTip("Xóa API key này")
        layout.addWidget(edit, 1)
        layout.addWidget(minus)
        self.rows_layout.addWidget(row)
        self._rows.append((row, edit, minus))
        minus.clicked.connect(lambda _=False, target=row: self._remove_row(target))
        self._refresh_placeholders()
        self.changed.emit()

    def _remove_row(self, target: QWidget) -> None:
        for index, (row, edit, minus) in enumerate(list(self._rows)):
            if row is not target:
                continue
            self._rows.pop(index)
            self.rows_layout.removeWidget(row)
            row.deleteLater()
            break
        if not self._rows:
            self.add_key("")
        self._refresh_placeholders()
        self.changed.emit()

    def _refresh_placeholders(self) -> None:
        for index, (_, edit, _) in enumerate(self._rows, start=1):
            edit.setPlaceholderText(f"API key ImgBB #{index}")

    def set_keys_visible(self, visible: bool) -> None:
        self._visible = bool(visible)
        for _, edit, _ in self._rows:
            edit.setEchoMode(QLineEdit.Normal if self._visible else QLineEdit.Password)
        self.visibility_button.setText("Ẩn" if self._visible else "Hiện")
        if self.visibility_button.isChecked() != self._visible:
            self.visibility_button.blockSignals(True)
            self.visibility_button.setChecked(self._visible)
            self.visibility_button.blockSignals(False)

    def keys(self) -> list[str]:
        values: list[str] = []
        seen: set[str] = set()
        for _, edit, _ in self._rows:
            key = edit.text().strip()
            if not key or key in seen:
                continue
            seen.add(key)
            values.append(key)
        return values

    def set_keys(self, values: list[str]) -> None:
        while self._rows:
            row, _, _ = self._rows.pop()
            self.rows_layout.removeWidget(row)
            row.deleteLater()
        clean: list[str] = []
        seen: set[str] = set()
        for value in values or []:
            key = str(value or "").strip()
            if key and key not in seen:
                seen.add(key)
                clean.append(key)
        for key in clean or [""]:
            self.add_key(key)


class PlainValueListEditor(QWidget):
    """Ordered plain-text list editor with + / - controls."""

    changed = Signal()

    def __init__(
        self,
        placeholder_prefix: str,
        add_tooltip: str,
        hint_text: str = "",
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.placeholder_prefix = placeholder_prefix
        self._rows: list[tuple[QWidget, QLineEdit, QToolButton]] = []

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(5)

        self.rows_layout = QVBoxLayout()
        self.rows_layout.setContentsMargins(0, 0, 0, 0)
        self.rows_layout.setSpacing(5)
        root.addLayout(self.rows_layout)

        controls = QHBoxLayout()
        controls.setContentsMargins(0, 0, 0, 0)
        controls.setSpacing(6)
        self.add_button = QToolButton()
        self.add_button.setText("+")
        self.add_button.setFixedSize(30, 30)
        self.add_button.setToolTip(add_tooltip)
        self.add_button.clicked.connect(lambda _checked=False: self.add_value(""))
        controls.addWidget(self.add_button)
        if hint_text:
            hint = QLabel(hint_text)
            hint.setObjectName("MutedText")
            hint.setWordWrap(True)
            controls.addWidget(hint, 1)
        else:
            controls.addStretch(1)
        root.addLayout(controls)

        self.add_value("")

    def add_value(self, value: str = "") -> None:
        row = QWidget(self)
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        edit = QLineEdit()
        edit.setText(str(value or ""))
        edit.textChanged.connect(lambda _text: self.changed.emit())

        minus = QToolButton()
        minus.setText("−")
        minus.setFixedSize(30, 30)
        minus.setToolTip("Xóa dòng này")

        layout.addWidget(edit, 1)
        layout.addWidget(minus)
        self.rows_layout.addWidget(row)
        self._rows.append((row, edit, minus))
        minus.clicked.connect(lambda _=False, target=row: self._remove_row(target))
        self._refresh_placeholders()
        self.changed.emit()

    def _remove_row(self, target: QWidget) -> None:
        for index, (row, _edit, _minus) in enumerate(list(self._rows)):
            if row is not target:
                continue
            self._rows.pop(index)
            self.rows_layout.removeWidget(row)
            row.deleteLater()
            break
        if not self._rows:
            self.add_value("")
        self._refresh_placeholders()
        self.changed.emit()

    def _refresh_placeholders(self) -> None:
        for index, (_, edit, _) in enumerate(self._rows, start=1):
            edit.setPlaceholderText(f"{self.placeholder_prefix} #{index}")

    def values(self) -> list[str]:
        values: list[str] = []
        seen: set[str] = set()
        for _, edit, _ in self._rows:
            value = edit.text().strip()
            if not value or value in seen:
                continue
            seen.add(value)
            values.append(value)
        return values

    def set_values(self, values: list[str]) -> None:
        while self._rows:
            row, _, _ = self._rows.pop()
            self.rows_layout.removeWidget(row)
            row.deleteLater()

        clean: list[str] = []
        seen: set[str] = set()
        for value in values or []:
            item = str(value or "").strip()
            if item and item not in seen:
                seen.add(item)
                clean.append(item)

        for value in clean or [""]:
            self.add_value(value)



class StatCard(QFrame):
    def __init__(self, title: str, parent=None) -> None:
        super().__init__(parent)
        self.setObjectName("StatCard")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 8, 12, 8)
        self.value_label = QLabel("0")
        self.value_label.setObjectName("StatValue")
        label = QLabel(title)
        label.setObjectName("StatLabel")
        layout.addWidget(self.value_label)
        layout.addWidget(label)

    def set_value(self, value: int) -> None:
        self.value_label.setText(str(value))


class ChatGPTCheckerPage(QWidget):
    """First feature page. It launches the V33 engine in a separate process."""

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.settings = ChatGPTSettings()
        self.runner = EngineProcessRunner(self)
        self.current_prompt = 0
        self.current_check = 0
        self.current_total = 0
        self.current_keywords = ""
        self.latest_excel_path: Path | None = None
        self.latest_image_dir: Path | None = None
        self.latest_output_dir: Path | None = None
        self.stats = {"Xuất hiện": 0, "Không xuất hiện": 0, "Giới hạn tin nhắn": 0, "Lỗi": 0}
        self.structured_events_active = False
        self.completed_searches = 0
        self._realtime_file_mode = False
        self._event_file_path: Path | None = None
        self._worker_log_path: Path | None = None
        self._event_offset = 0
        self._worker_log_offset = 0
        self._event_buffer = b""
        self._worker_log_buffer = b""
        self._realtime_timer = QTimer(self)
        self._realtime_timer.setInterval(150)
        self._realtime_timer.timeout.connect(self._poll_realtime_files)
        # Thứ tự profile được chọn cũng chính là thứ tự chạy.
        self._profile_selection_order: list[str] = []
        self._profile_selection_syncing = False

        self._build_ui()
        self._connect_runner()
        self._load_settings()
        self.refresh_profiles()
        self._update_buttons()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 18)
        root.setSpacing(12)

        title_row = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel("GPT Keyword Checker")
        title.setObjectName("PageTitle")
        subtitle = QLabel("Kiểm tra keyword trong câu trả lời ChatGPT, lưu ảnh, ImgBB và Excel.")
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
        self.main_splitter = splitter

        # The settings column can become taller than the available window once
        # the Chrome participant list is shown. Keep the controls at usable
        # heights and scroll the left column instead of letting Qt squash them.
        settings_panel = self._build_settings_panel()
        settings_scroll = QScrollArea()
        settings_scroll.setObjectName("SettingsScrollArea")
        settings_scroll.setWidgetResizable(True)
        settings_scroll.setFrameShape(QFrame.NoFrame)
        settings_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        settings_scroll.setWidget(settings_panel)
        settings_scroll.setMinimumWidth(390)

        splitter.addWidget(settings_scroll)
        splitter.addWidget(self._build_monitor_panel())
        # Mặc định panel cấu hình : panel kết quả/log = 6 : 4.
        # Người dùng vẫn có thể kéo splitter thủ công sau khi giao diện mở.
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        splitter.setSizes([600, 400])
        root.addWidget(splitter, 1)
        QTimer.singleShot(0, self._apply_default_splitter_ratio)

    def _build_settings_panel(self) -> QWidget:
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(10)

        self.files_group = QGroupBox("Dữ liệu đầu vào")
        form = QFormLayout(self.files_group)
        self.prompt_picker = PathPicker(
            "file",
            "Excel (*.xlsx *.xlsm)",
            "samples/keyword_checker/Mau_Prompt.xlsx",
        )
        self.workspace_picker = PathPicker("dir")
        form.addRow("Excel prompt", self.prompt_picker)
        form.addRow("Workspace", self.workspace_picker)
        backup_hint = QLabel("Ảnh backup được giữ trong Workspace/output/<lượt chạy>/images, mỗi prompt một thư mục con, kể cả khi upload thành công.")
        backup_hint.setObjectName("MutedText")
        backup_hint.setWordWrap(True)
        form.addRow("", backup_hint)
        self.resume_picker = PathPicker("file", "Excel (*.xlsx)")
        self.resume_picker.edit.setClearButtonEnabled(True)
        form.addRow("Resume Excel", self.resume_picker)
        resume_hint = QLabel("Resume gửi prompt MỚI cho lượt lỗi/chưa hoàn tất (không mở chat cũ); giữ nguyên lượt có ảnh hợp lệ.")
        resume_hint.setObjectName("MutedText")
        resume_hint.setWordWrap(True)
        form.addRow("", resume_hint)
        layout.addWidget(self.files_group)

        self.keyword_group = QGroupBox("Keyword")
        keyword_layout = QVBoxLayout(self.keyword_group)
        keyword_layout.setContentsMargins(10, 10, 10, 10)
        keyword_layout.setSpacing(6)
        self.keyword_toggle_button = QToolButton()
        self.keyword_toggle_button.setObjectName("CollapsibleSectionButton")
        self.keyword_toggle_button.setCheckable(True)
        self.keyword_toggle_button.setChecked(False)
        self.keyword_toggle_button.setArrowType(Qt.RightArrow)
        self.keyword_toggle_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.keyword_toggle_button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.keyword_toggle_button.setToolTip("Bấm để mở / đóng danh sách keyword")
        self.keyword_toggle_button.toggled.connect(self._toggle_keyword_panel)
        keyword_layout.addWidget(self.keyword_toggle_button)

        self.keyword_details = QWidget()
        keyword_details_layout = QVBoxLayout(self.keyword_details)
        keyword_details_layout.setContentsMargins(0, 0, 0, 0)
        keyword_details_layout.setSpacing(6)
        self.keyword_list_editor = PlainValueListEditor(
            "Keyword",
            "Thêm keyword",
            "Nhập trực tiếp các keyword cần kiểm tra. Keyword trùng sẽ tự bỏ qua.",
        )
        keyword_details_layout.addWidget(self.keyword_list_editor)
        self.keyword_details.setVisible(False)
        keyword_layout.addWidget(self.keyword_details)
        self.keyword_list_editor.changed.connect(self._update_keyword_toggle)
        self._update_keyword_toggle()
        layout.addWidget(self.keyword_group)

        self.website_group = QGroupBox("Website lấy link nguồn")
        website_layout = QVBoxLayout(self.website_group)
        website_layout.setContentsMargins(10, 10, 10, 10)
        website_layout.setSpacing(6)
        self.website_toggle_button = QToolButton()
        self.website_toggle_button.setObjectName("CollapsibleSectionButton")
        self.website_toggle_button.setCheckable(True)
        self.website_toggle_button.setChecked(False)
        self.website_toggle_button.setArrowType(Qt.RightArrow)
        self.website_toggle_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.website_toggle_button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.website_toggle_button.setToolTip("Bấm để mở / đóng danh sách website/domain cần lấy link nguồn")
        self.website_toggle_button.toggled.connect(self._toggle_website_panel)
        website_layout.addWidget(self.website_toggle_button)

        self.website_details = QWidget()
        website_details_layout = QVBoxLayout(self.website_details)
        website_details_layout.setContentsMargins(0, 0, 0, 0)
        website_details_layout.setSpacing(6)
        self.website_list_editor = PlainValueListEditor(
            "Website/domain",
            "Thêm website/domain",
            "Để trống: lấy link của mọi website. Nhập mbbank.com.vn: chỉ lấy link từ website này và subdomain.",
        )
        website_details_layout.addWidget(self.website_list_editor)
        self.website_details.setVisible(False)
        website_layout.addWidget(self.website_details)
        self.website_list_editor.changed.connect(self._update_website_toggle)
        self._update_website_toggle()
        layout.addWidget(self.website_group)

        self.api_group = QGroupBox("ImgBB")
        api_layout = QVBoxLayout(self.api_group)
        api_layout.setContentsMargins(10, 10, 10, 10)
        api_layout.setSpacing(6)

        self.api_toggle_button = QToolButton()
        self.api_toggle_button.setObjectName("CollapsibleSectionButton")
        self.api_toggle_button.setCheckable(True)
        self.api_toggle_button.setChecked(False)
        self.api_toggle_button.setArrowType(Qt.RightArrow)
        self.api_toggle_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.api_toggle_button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.api_toggle_button.setToolTip("Bấm để mở / đóng danh sách ImgBB API key")
        self.api_toggle_button.toggled.connect(self._toggle_api_keys_panel)
        api_layout.addWidget(self.api_toggle_button)

        self.api_details = QWidget()
        api_details_layout = QVBoxLayout(self.api_details)
        api_details_layout.setContentsMargins(0, 0, 0, 0)
        api_details_layout.setSpacing(6)
        self.api_keys_editor = ApiKeyListEditor()
        self.save_api_checkbox = QCheckBox("Lưu danh sách key bằng Windows Credential Manager")
        self.save_api_checkbox.setEnabled(self.settings.keyring_available())
        if not self.settings.keyring_available():
            self.save_api_checkbox.setToolTip("Cài package keyring để bật chức năng này.")
        api_details_layout.addWidget(self.api_keys_editor)
        api_details_layout.addWidget(self.save_api_checkbox)
        self.api_details.setVisible(False)
        api_layout.addWidget(self.api_details)

        self.api_keys_editor.changed.connect(self._update_api_keys_toggle)
        self._update_api_keys_toggle()
        layout.addWidget(self.api_group)

        self.runtime_group = QGroupBox("Thiết lập chạy")
        runtime_group_layout = QVBoxLayout(self.runtime_group)
        runtime_group_layout.setContentsMargins(10, 10, 10, 10)
        runtime_group_layout.setSpacing(6)

        self.runtime_toggle_button = QToolButton()
        self.runtime_toggle_button.setObjectName("CollapsibleSectionButton")
        self.runtime_toggle_button.setCheckable(True)
        self.runtime_toggle_button.setChecked(True)
        self.runtime_toggle_button.setArrowType(Qt.DownArrow)
        self.runtime_toggle_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.runtime_toggle_button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.runtime_toggle_button.setToolTip("Bấm để mở / đóng phần Thiết lập chạy")
        self.runtime_toggle_button.toggled.connect(self._toggle_runtime_panel)
        runtime_group_layout.addWidget(self.runtime_toggle_button)

        self.runtime_details = QWidget()
        runtime_form = QFormLayout(self.runtime_details)
        runtime_form.setContentsMargins(0, 0, 0, 0)
        self.checks_spin = QSpinBox()
        self.checks_spin.setRange(1, 100)
        self.checks_spin.setValue(10)
        self.tabs_spin = QSpinBox()
        self.tabs_spin.setRange(1, 10)
        self.tabs_spin.setValue(10)
        self.link_type_combo = QComboBox()
        self.link_type_combo.addItem("Lightshot (prnt.sc)", "viewer")
        self.link_type_combo.addItem("Direct image", "direct")
        self.upload_overview_checkbox = QCheckBox("Upload overview")
        self.keyword_box_checkbox = QCheckBox("Khoanh đỏ từ khóa")
        self.keyword_box_checkbox.setChecked(True)
        runtime_form.addRow("", self.keyword_box_checkbox)
        self.clock_box_checkbox = QCheckBox("Khoanh đỏ ngày/giờ Windows")
        self.clock_box_checkbox.setChecked(True)
        runtime_form.addRow("Check / prompt", self.checks_spin)
        runtime_form.addRow("Tab / batch", self.tabs_spin)
        self.ensure_rate_checkbox = QCheckBox("Bật đảm bảo tỷ lệ xuất hiện")
        runtime_form.addRow("", self.ensure_rate_checkbox)
        self.rate_details = QWidget()
        rate_form = QFormLayout(self.rate_details)
        rate_form.setContentsMargins(0, 0, 0, 0)
        self.rate_trigger_combo = QComboBox()
        self.rate_target_combo = QComboBox()
        for value in range(10, 101, 10):
            self.rate_trigger_combo.addItem(f"{value}%", value)
            self.rate_target_combo.addItem(f"{value}%", value)
        self.rate_trigger_combo.setCurrentIndex(2)
        self.rate_target_combo.setCurrentIndex(6)
        self.rate_rounds_spin = QSpinBox()
        self.rate_rounds_spin.setRange(1, 100)
        self.rate_rounds_spin.setValue(3)
        rate_form.addRow("Chạy lại khi dưới", self.rate_trigger_combo)
        rate_form.addRow("Tỷ lệ mục tiêu", self.rate_target_combo)
        rate_form.addRow("Số vòng tối đa", self.rate_rounds_spin)
        rate_hint = QLabel("Mỗi vòng tối đa Check / prompt lượt, mở theo Tab / batch. Chỉ thay lượt chưa xuất hiện bằng kết quả Xuất hiện; đủ tỷ lệ sẽ đóng các tab còn chờ và sang prompt tiếp theo. Giữ nguyên tổng số check, lưu lịch sử thử lại.")
        rate_hint.setObjectName("MutedText")
        rate_hint.setWordWrap(True)
        rate_form.addRow(rate_hint)
        runtime_form.addRow(self.rate_details)
        self.rate_details.setEnabled(False)
        self.ensure_rate_checkbox.toggled.connect(self.rate_details.setEnabled)
        runtime_form.addRow("Link ảnh Lightshot", self.link_type_combo)
        runtime_form.addRow("", self.upload_overview_checkbox)
        runtime_form.addRow("", self.clock_box_checkbox)
        runtime_group_layout.addWidget(self.runtime_details)
        self._update_runtime_toggle()
        layout.addWidget(self.runtime_group)

        self.chrome_group = QGroupBox("Chrome")
        chrome_group_layout = QVBoxLayout(self.chrome_group)
        chrome_group_layout.setContentsMargins(10, 10, 10, 10)
        chrome_group_layout.setSpacing(6)

        self.chrome_toggle_button = QToolButton()
        self.chrome_toggle_button.setObjectName("CollapsibleSectionButton")
        self.chrome_toggle_button.setCheckable(True)
        self.chrome_toggle_button.setChecked(True)
        self.chrome_toggle_button.setArrowType(Qt.DownArrow)
        self.chrome_toggle_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.chrome_toggle_button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.chrome_toggle_button.setToolTip("Bấm để mở / đóng phần Chrome")
        self.chrome_toggle_button.toggled.connect(self._toggle_chrome_panel)
        chrome_group_layout.addWidget(self.chrome_toggle_button)

        self.chrome_details = QWidget()
        chrome_layout = QGridLayout(self.chrome_details)
        chrome_layout.setContentsMargins(0, 0, 0, 0)
        chrome_layout.setHorizontalSpacing(8)
        chrome_layout.setVerticalSpacing(7)
        chrome_layout.setColumnStretch(1, 1)

        self.chrome_data_edit = QLineEdit()
        self.chrome_data_edit.setPlaceholderText("Chrome User Data")
        self.refresh_profiles_button = QPushButton("Refresh")
        self.refresh_profiles_button.setFixedWidth(88)
        self.refresh_profiles_button.clicked.connect(self.refresh_profiles)

        self.chrome_background_checkbox = QCheckBox("Chạy Chrome ẩn nền (khuyên dùng)")
        self.chrome_background_checkbox.setChecked(os.name == "nt")
        self.chrome_background_checkbox.setToolTip(
            "Bật: Chrome automation chạy off-screen ngay từ khi khởi động, không chiếm focus. "
            "Tắt: Chrome hoạt động như cửa sổ bình thường; nếu bạn minimize thì tool giữ nguyên "
            "trạng thái minimize và không tự chuyển sang off-screen."
        )

        # User list is collapsed by default. Click the full-width row to expand it.
        self.profile_toggle_button = QPushButton("User tham gia (0/0)   ▼")
        self.profile_toggle_button.setObjectName("ProfileToggleButton")
        self.profile_toggle_button.setCheckable(True)
        self.profile_toggle_button.setChecked(False)
        self.profile_toggle_button.setToolTip("Bấm để mở/đóng danh sách user tham gia chạy")
        self.profile_toggle_button.toggled.connect(self._toggle_profile_participants)

        self.profile_order_hint = QLabel(
            "Tick lần lượt theo thứ tự muốn chạy: 1 → 2 → 3...   •   Không tick = dùng tất cả"
        )
        self.profile_order_hint.setObjectName("ProfileHint")
        self.profile_order_hint.setWordWrap(True)

        self.profile_list = QListWidget()
        self.profile_list.setObjectName("ProfileParticipantList")
        self.profile_list.setToolTip(
            "Tick user theo thứ tự muốn chạy. Số 1, 2, 3... trước tên user là thứ tự chạy thực tế."
        )
        self.profile_list.setMinimumHeight(165)
        self.profile_list.setMaximumHeight(210)
        self.profile_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.profile_list.setDragDropMode(QAbstractItemView.NoDragDrop)
        self.profile_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.profile_list.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.profile_list.setTextElideMode(Qt.ElideRight)
        self.profile_list.setWordWrap(False)
        self.profile_list.setUniformItemSizes(True)
        self.profile_list.itemChanged.connect(self._on_profile_item_changed)

        self.select_all_profiles_button = QPushButton("Chọn tất cả")
        self.select_all_profiles_button.setObjectName("CompactButton")
        self.select_all_profiles_button.clicked.connect(self.select_all_profiles)
        self.clear_profile_selection_button = QPushButton("Bỏ chọn")
        self.clear_profile_selection_button.setObjectName("CompactButton")
        self.clear_profile_selection_button.clicked.connect(self.clear_profile_selection)

        participant_buttons = QWidget()
        participant_buttons_layout = QHBoxLayout(participant_buttons)
        participant_buttons_layout.setContentsMargins(0, 0, 0, 0)
        participant_buttons_layout.setSpacing(7)
        participant_buttons_layout.addWidget(self.select_all_profiles_button)
        participant_buttons_layout.addWidget(self.clear_profile_selection_button)
        participant_buttons_layout.addStretch(1)

        self.profile_participants_panel = QWidget()
        self.profile_participants_panel.setObjectName("ProfileParticipantsPanel")
        participant_panel_layout = QVBoxLayout(self.profile_participants_panel)
        participant_panel_layout.setContentsMargins(0, 0, 0, 0)
        participant_panel_layout.setSpacing(6)
        participant_panel_layout.addWidget(self.profile_order_hint)
        participant_panel_layout.addWidget(self.profile_list)
        participant_panel_layout.addWidget(participant_buttons)
        self.profile_participants_panel.setVisible(False)

        self.refresh_profile_cache_button = QPushButton("Làm mới Profile")
        self.refresh_profile_cache_button.setToolTip(
            "Xóa cache của Chrome Profile đang được bôi chọn trong danh sách. Lần chạy tiếp theo tool sẽ "
            "tạo lại cache từ profile Chrome thật."
        )
        self.refresh_profile_cache_button.clicked.connect(self.refresh_selected_profile_cache)
        self.clear_chrome_cache_button = QPushButton("Xóa Cache Chrome")
        self.clear_chrome_cache_button.setToolTip(
            "Xóa toàn bộ Chrome Profile cache do Tool SEO tạo. Không xóa dữ liệu Chrome thật."
        )
        self.clear_chrome_cache_button.clicked.connect(self.clear_chrome_profile_cache)

        chrome_layout.addWidget(QLabel("User Data"), 0, 0)
        chrome_layout.addWidget(self.chrome_data_edit, 0, 1)
        chrome_layout.addWidget(self.refresh_profiles_button, 0, 2)
        chrome_layout.addWidget(self.chrome_background_checkbox, 1, 0, 1, 3)
        chrome_layout.addWidget(self.profile_toggle_button, 2, 0, 1, 3)
        chrome_layout.addWidget(self.profile_participants_panel, 3, 0, 1, 3)
        chrome_layout.addWidget(QLabel("Cache"), 4, 0)
        chrome_layout.addWidget(self.refresh_profile_cache_button, 4, 1)
        chrome_layout.addWidget(self.clear_chrome_cache_button, 4, 2)
        chrome_group_layout.addWidget(self.chrome_details)
        self._update_chrome_toggle()
        layout.addWidget(self.chrome_group)

        self.start_button = QPushButton("▶  Bắt đầu")
        self.start_button.setObjectName("PrimaryButton")
        self.start_button.setMinimumHeight(42)
        self.start_button.clicked.connect(self.start_run)
        self.stop_button = QPushButton("■  Dừng")
        self.stop_button.setMinimumHeight(38)
        self.stop_button.clicked.connect(self.stop_run)
        self.stop_button.setEnabled(False)
        buttons = QHBoxLayout()
        buttons.addWidget(self.start_button, 2)
        buttons.addWidget(self.stop_button, 1)
        layout.addLayout(buttons)

        open_row = QHBoxLayout()
        self.open_output_button = QPushButton("Mở folder kết quả")
        self.open_excel_button = QPushButton("Mở Excel mới nhất")
        self.open_output_button.clicked.connect(self.open_output)
        self.open_excel_button.clicked.connect(self.open_latest_excel)
        open_row.addWidget(self.open_output_button)
        open_row.addWidget(self.open_excel_button)
        layout.addLayout(open_row)
        layout.addStretch(1)
        return panel

    def _build_monitor_panel(self) -> QWidget:
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(8, 0, 0, 0)
        layout.setSpacing(10)

        stats_layout = QHBoxLayout()
        self.stat_done = StatCard("Đã xử lý")
        self.stat_found = StatCard("Xuất hiện")
        self.stat_not_found = StatCard("Không xuất hiện")
        self.stat_error = StatCard("Lỗi / Limit")
        for card in (self.stat_done, self.stat_found, self.stat_not_found, self.stat_error):
            stats_layout.addWidget(card)
        layout.addLayout(stats_layout)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFormat("0 / 0")
        layout.addWidget(self.progress)

        self.current_label = QLabel("Chưa chạy")
        self.current_label.setObjectName("MutedText")
        layout.addWidget(self.current_label)

        self.result_table = QTableWidget(0, 7)
        self.result_table.setHorizontalHeaderLabels(["Search", "Prompt", "Check", "Trạng thái", "Từ khóa bắt được", "URL ảnh", "Link nguồn"])
        self.result_table.setAlternatingRowColors(True)
        self.result_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.result_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.result_table.verticalHeader().setVisible(False)
        header = self.result_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.Stretch)
        header.setSectionResizeMode(5, QHeaderView.Stretch)
        header.setSectionResizeMode(6, QHeaderView.Stretch)
        self.result_table.doubleClicked.connect(self._open_selected_link)
        layout.addWidget(self.result_table, 3)

        log_group = QGroupBox("Log")
        log_layout = QVBoxLayout(log_group)
        self.log_edit = QPlainTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setMaximumBlockCount(4000)
        log_layout.addWidget(self.log_edit)
        layout.addWidget(log_group, 2)
        return panel

    def _apply_default_splitter_ratio(self) -> None:
        """Apply the initial 60/40 settings-to-monitor ratio after layout."""
        if not hasattr(self, "main_splitter"):
            return
        total = self.main_splitter.width()
        if total <= 0:
            self.main_splitter.setSizes([600, 400])
            return
        handle_width = self.main_splitter.handleWidth()
        usable = max(2, total - handle_width)
        left = max(1, round(usable * 0.60))
        right = max(1, usable - left)
        self.main_splitter.setSizes([left, right])

    def _toggle_runtime_panel(self, expanded: bool) -> None:
        expanded = bool(expanded)
        self.runtime_details.setVisible(expanded)
        self.runtime_toggle_button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._update_runtime_toggle()

    def _update_runtime_toggle(self) -> None:
        if not hasattr(self, "runtime_toggle_button"):
            return
        state = "Bấm để đóng" if self.runtime_toggle_button.isChecked() else "Bấm để mở"
        self.runtime_toggle_button.setText(f"Thiết lập chạy  ·  {state}")

    def _toggle_chrome_panel(self, expanded: bool) -> None:
        expanded = bool(expanded)
        self.chrome_details.setVisible(expanded)
        self.chrome_toggle_button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._update_chrome_toggle()

    def _update_chrome_toggle(self) -> None:
        if not hasattr(self, "chrome_toggle_button"):
            return
        state = "Bấm để đóng" if self.chrome_toggle_button.isChecked() else "Bấm để mở"
        self.chrome_toggle_button.setText(f"Chrome  ·  {state}")

    def _toggle_keyword_panel(self, expanded: bool) -> None:
        expanded = bool(expanded)
        self.keyword_details.setVisible(expanded)
        self.keyword_toggle_button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._update_keyword_toggle()

    def _update_keyword_toggle(self) -> None:
        if not hasattr(self, "keyword_toggle_button") or not hasattr(self, "keyword_list_editor"):
            return
        count = len(self.keyword_list_editor.values())
        state = "Bấm để đóng" if self.keyword_toggle_button.isChecked() else "Bấm để mở"
        self.keyword_toggle_button.setText(f"Keyword ({count})  ·  {state}")

    def _toggle_website_panel(self, expanded: bool) -> None:
        expanded = bool(expanded)
        self.website_details.setVisible(expanded)
        self.website_toggle_button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._update_website_toggle()

    def _update_website_toggle(self) -> None:
        if not hasattr(self, "website_toggle_button") or not hasattr(self, "website_list_editor"):
            return
        count = len(self.website_list_editor.values())
        state = "Bấm để đóng" if self.website_toggle_button.isChecked() else "Bấm để mở"
        self.website_toggle_button.setText(f"Website ({count})  ·  {state}")

    def _toggle_api_keys_panel(self, expanded: bool) -> None:
        expanded = bool(expanded)
        self.api_details.setVisible(expanded)
        self.api_toggle_button.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
        self._update_api_keys_toggle()

    def _update_api_keys_toggle(self) -> None:
        if not hasattr(self, "api_toggle_button") or not hasattr(self, "api_keys_editor"):
            return
        count = len(self.api_keys_editor.keys())
        state = "Bấm để đóng" if self.api_toggle_button.isChecked() else "Bấm để mở"
        self.api_toggle_button.setText(f"API key ImgBB ({count})  ·  {state}")

    def _connect_runner(self) -> None:
        self.runner.output_line.connect(self._handle_output_line)
        self.runner.started.connect(self._on_process_started)
        self.runner.finished.connect(self._on_process_finished)

    def _load_json_list_setting(self, key: str) -> list[str]:
        raw = self.settings.value(key, "")
        if isinstance(raw, (list, tuple)):
            values = [str(item).strip() for item in raw if str(item).strip()]
        elif not raw:
            values = []
        else:
            try:
                parsed = json.loads(str(raw))
            except Exception:
                parsed = []
            values = [str(item).strip() for item in parsed if str(item).strip()] if isinstance(parsed, list) else []
        return list(dict.fromkeys(values))

    @staticmethod
    def _load_legacy_txt_values(path_text: str) -> list[str]:
        path_text = str(path_text or "").strip()
        if not path_text:
            return []
        path = Path(path_text)
        if not path.exists() or not path.is_file():
            return []
        try:
            values = []
            for raw_line in path.read_text(encoding="utf-8-sig").splitlines():
                value = raw_line.strip()
                if not value or value.startswith("#"):
                    continue
                values.append(value)
            return list(dict.fromkeys(values))
        except OSError:
            return []

    def _load_settings(self) -> None:
        self.prompt_picker.setText(str(self.settings.value("prompt_path", "") or ""))
        self.resume_picker.setText(str(self.settings.value("resume_excel", "") or ""))
        self.workspace_picker.setText(str(self.settings.value("workspace", str(default_workspace())) or default_workspace()))

        keyword_values = self._load_json_list_setting("keyword_values")
        if not keyword_values:
            keyword_values = self._load_legacy_txt_values(
                str(self.settings.value("keyword_path", "") or "")
            )
        self.keyword_list_editor.set_values(keyword_values)
        self._update_keyword_toggle()

        website_values = self._load_json_list_setting("reference_domains")
        if not website_values:
            website_values = self._load_legacy_txt_values(
                str(self.settings.value("reference_domain_file", "") or "")
            )
        self.website_list_editor.set_values(website_values)
        self._update_website_toggle()

        chrome_data = self.settings.value("chrome_user_data", "") or ""
        if not chrome_data:
            default = default_chrome_user_data_dir()
            chrome_data = str(default) if default else ""
        self.chrome_data_edit.setText(str(chrome_data))
        self.checks_spin.setValue(int(self.settings.value("checks", 10)))
        self.ensure_rate_checkbox.setChecked(str(self.settings.value('ensure_rate', False)).lower() == 'true')
        for combo, key, default in ((self.rate_trigger_combo, 'rate_trigger', 30), (self.rate_target_combo, 'rate_target', 70)):
            index = combo.findData(int(self.settings.value(key, default)))
            combo.setCurrentIndex(index if index >= 0 else combo.findData(default))
        self.rate_rounds_spin.setValue(int(self.settings.value('rate_rounds', 3)))
        self.tabs_spin.setValue(int(self.settings.value("tabs", 10)))
        link_type = str(self.settings.value("link_type", "viewer"))
        index = self.link_type_combo.findData(link_type)
        self.link_type_combo.setCurrentIndex(index if index >= 0 else 0)
        self.upload_overview_checkbox.setChecked(str(self.settings.value("upload_overview", "false")).lower() == "true")
        self.keyword_box_checkbox.setChecked(str(self.settings.value("keyword_box", "true")).lower() != "false")
        self.clock_box_checkbox.setChecked(str(self.settings.value("clock_box", "true")).lower() != "false")
        self.chrome_background_checkbox.setChecked(
            str(self.settings.value("chrome_background", "true")).lower() != "false"
        )
        self.api_keys_editor.set_keys([])
        self.api_group.hide()
        self.keyword_box_checkbox.setChecked(True)
        self.keyword_box_checkbox.setEnabled(False)
        self.upload_overview_checkbox.setChecked(False)
        self.upload_overview_checkbox.setEnabled(False)

    def _save_settings(self) -> None:
        self.settings.set_value("prompt_path", self.prompt_picker.text())
        self.settings.set_value("resume_excel", self.resume_picker.text())
        self.settings.set_value("workspace", self.workspace_picker.text())
        self.settings.set_value(
            "keyword_values",
            json.dumps(self.keyword_list_editor.values(), ensure_ascii=False),
        )
        self.settings.set_value(
            "reference_domains",
            json.dumps(self.website_list_editor.values(), ensure_ascii=False),
        )
        self.settings.set_value("chrome_user_data", self.chrome_data_edit.text().strip())
        self.settings.set_value("checks", self.checks_spin.value())
        self.settings.set_value('ensure_rate', self.ensure_rate_checkbox.isChecked())
        self.settings.set_value('rate_trigger', self.rate_trigger_combo.currentData())
        self.settings.set_value('rate_target', self.rate_target_combo.currentData())
        self.settings.set_value('rate_rounds', self.rate_rounds_spin.value())
        self.settings.set_value("tabs", self.tabs_spin.value())
        self.settings.set_value("link_type", self.link_type_combo.currentData())
        self.settings.set_value("upload_overview", self.upload_overview_checkbox.isChecked())
        self.settings.set_value("keyword_box", self.keyword_box_checkbox.isChecked())
        self.settings.set_value("clock_box", self.clock_box_checkbox.isChecked())
        self.settings.set_value(
            "chrome_background", self.chrome_background_checkbox.isChecked()
        )
        selected_profiles = self._selected_profile_directories()
        if selected_profiles:
            self.settings.set_value("chrome_profile", selected_profiles[0])
        self.settings.set_value(
            "chrome_profile_pool",
            json.dumps(selected_profiles, ensure_ascii=False),
        )

        api_keys = self.api_keys_editor.keys()
        if self.save_api_checkbox.isChecked() and api_keys:
            ok, message = self.settings.save_imgbb_keys(api_keys)
            self.log_edit.appendPlainText(message)

    def _profile_directories_in_list_order(self) -> list[str]:
        ordered: list[str] = []
        for index in range(self.profile_list.count()):
            item = self.profile_list.item(index)
            profile = item.data(Qt.UserRole)
            if isinstance(profile, ChromeProfileInfo):
                ordered.append(profile.directory)
        return ordered

    def _selected_profile_directories(self) -> list[str]:
        """Trả về profile theo đúng thứ tự người dùng đã tick (1, 2, 3...)."""
        checked: set[str] = set()
        for index in range(self.profile_list.count()):
            item = self.profile_list.item(index)
            profile = item.data(Qt.UserRole)
            if isinstance(profile, ChromeProfileInfo) and item.checkState() == Qt.Checked:
                checked.add(profile.directory)

        # Loại profile không còn tồn tại/đã bỏ tick nhưng giữ nguyên thứ tự chọn.
        self._profile_selection_order = [
            directory for directory in self._profile_selection_order
            if directory in checked
        ]
        # Phòng trường hợp settings cũ hoặc trạng thái UI tạo checkbox checked mà
        # chưa có trong order: thêm chúng theo thứ tự danh sách.
        for index in range(self.profile_list.count()):
            item = self.profile_list.item(index)
            profile = item.data(Qt.UserRole)
            if (
                isinstance(profile, ChromeProfileInfo)
                and item.checkState() == Qt.Checked
                and profile.directory not in self._profile_selection_order
            ):
                self._profile_selection_order.append(profile.directory)
        return list(self._profile_selection_order)

    def _saved_profile_pool(self) -> list[str]:
        raw = self.settings.value("chrome_profile_pool", "")
        if isinstance(raw, (list, tuple)):
            return [str(value) for value in raw if str(value).strip()]
        if not raw:
            return []
        try:
            value = json.loads(str(raw))
        except Exception:
            return []
        if not isinstance(value, list):
            return []
        return [str(item) for item in value if str(item).strip()]

    def _profile_item_by_directory(self, directory: str) -> QListWidgetItem | None:
        for index in range(self.profile_list.count()):
            item = self.profile_list.item(index)
            profile = item.data(Qt.UserRole)
            if isinstance(profile, ChromeProfileInfo) and profile.directory == directory:
                return item
        return None

    def _sync_profile_order_numbers(self) -> None:
        """Hiển thị 1., 2., 3... ngay trên các user đã tick."""
        if self._profile_selection_syncing:
            return
        self._profile_selection_syncing = True
        self.profile_list.blockSignals(True)
        try:
            selected = self._selected_profile_directories()
            number_by_dir = {directory: i + 1 for i, directory in enumerate(selected)}
            for index in range(self.profile_list.count()):
                item = self.profile_list.item(index)
                profile = item.data(Qt.UserRole)
                base_label = item.data(Qt.UserRole + 1)
                if not isinstance(base_label, str):
                    base_label = item.text()
                    item.setData(Qt.UserRole + 1, base_label)
                if isinstance(profile, ChromeProfileInfo) and profile.directory in number_by_dir:
                    item.setText(f"{number_by_dir[profile.directory]}. {base_label}")
                else:
                    item.setText(base_label)
        finally:
            self.profile_list.blockSignals(False)
            self._profile_selection_syncing = False
        self._update_profile_participant_label()

    def _on_profile_item_changed(self, item: QListWidgetItem) -> None:
        if self._profile_selection_syncing:
            return
        profile = item.data(Qt.UserRole)
        if not isinstance(profile, ChromeProfileInfo):
            return
        directory = profile.directory
        if item.checkState() == Qt.Checked:
            if directory not in self._profile_selection_order:
                self._profile_selection_order.append(directory)
        else:
            self._profile_selection_order = [
                value for value in self._profile_selection_order if value != directory
            ]
        self._sync_profile_order_numbers()

    def _toggle_profile_participants(self, expanded: bool) -> None:
        self.profile_participants_panel.setVisible(expanded)
        self._update_profile_participant_label()

    def _update_profile_participant_label(self, *_args) -> None:
        selected = len(self._selected_profile_directories())
        total = self.profile_list.count()
        expanded = self.profile_toggle_button.isChecked()
        arrow = "▲" if expanded else "▼"
        action = "Bấm để đóng" if expanded else "Bấm để mở"
        self.profile_toggle_button.setText(
            f"User tham gia ({selected}/{total})   {arrow}    {action}"
        )

    def select_all_profiles(self) -> None:
        self.profile_list.blockSignals(True)
        try:
            # Chọn tất cả = thứ tự tự nhiên đang hiển thị trong danh sách.
            self._profile_selection_order = []
            for index in range(self.profile_list.count()):
                item = self.profile_list.item(index)
                profile = item.data(Qt.UserRole)
                item.setCheckState(Qt.Checked)
                if isinstance(profile, ChromeProfileInfo):
                    self._profile_selection_order.append(profile.directory)
        finally:
            self.profile_list.blockSignals(False)
        self._sync_profile_order_numbers()

    def clear_profile_selection(self) -> None:
        self.profile_list.blockSignals(True)
        try:
            for index in range(self.profile_list.count()):
                self.profile_list.item(index).setCheckState(Qt.Unchecked)
            self._profile_selection_order = []
        finally:
            self.profile_list.blockSignals(False)
        self._sync_profile_order_numbers()

    def refresh_profiles(self) -> None:
        current_directory = ""
        current_item = self.profile_list.currentItem() if hasattr(self, "profile_list") else None
        if current_item is not None:
            current_profile = current_item.data(Qt.UserRole)
            if isinstance(current_profile, ChromeProfileInfo):
                current_directory = current_profile.directory

        selected_before = self._selected_profile_directories()
        desired_pool = selected_before or self._saved_profile_pool()

        self.profile_list.clear()
        self._profile_selection_order = []
        path_text = self.chrome_data_edit.text().strip()
        if not path_text:
            self._update_profile_participant_label()
            return

        profiles = load_profiles(Path(path_text))
        available_dirs = {profile.directory for profile in profiles}
        desired_pool = [d for d in desired_pool if d in available_dirs]
        # Chưa có lựa chọn đã lưu => mặc định chọn toàn bộ theo thứ tự Chrome.
        if not desired_pool:
            desired_pool = [profile.directory for profile in profiles]
        desired_set = set(desired_pool)
        self._profile_selection_order = list(desired_pool)

        self.profile_list.blockSignals(True)
        try:
            for profile in profiles:
                item = QListWidgetItem(profile.label)
                item.setData(Qt.UserRole, profile)
                item.setData(Qt.UserRole + 1, profile.label)
                item.setToolTip(
                    "Tick theo thứ tự muốn chạy. Số đứng trước tên user chính là thứ tự chạy."
                )
                item.setFlags(
                    item.flags()
                    | Qt.ItemIsUserCheckable
                    | Qt.ItemIsEnabled
                    | Qt.ItemIsSelectable
                )
                item.setCheckState(
                    Qt.Checked if profile.directory in desired_set else Qt.Unchecked
                )
                self.profile_list.addItem(item)
        finally:
            self.profile_list.blockSignals(False)

        if current_directory:
            item = self._profile_item_by_directory(current_directory)
            if item is not None:
                self.profile_list.setCurrentItem(item)
        if self.profile_list.currentRow() < 0 and self.profile_list.count() > 0:
            self.profile_list.setCurrentRow(0)

        self._sync_profile_order_numbers()
        # Horizontal scrolling is disabled, but explicitly reset legacy scrollbar
        # state so old settings/sessions can never show clipped text from the left.
        self.profile_list.horizontalScrollBar().setValue(0)

    def _current_profile_for_cache(self) -> ChromeProfileInfo | None:
        item = self.profile_list.currentItem()
        if item is not None:
            profile = item.data(Qt.UserRole)
            if isinstance(profile, ChromeProfileInfo):
                return profile
        selected = self._selected_profile_directories()
        if selected:
            item = self._profile_item_by_directory(selected[0])
            if item is not None:
                profile = item.data(Qt.UserRole)
                if isinstance(profile, ChromeProfileInfo):
                    return profile
        if self.profile_list.count() > 0:
            profile = self.profile_list.item(0).data(Qt.UserRole)
            if isinstance(profile, ChromeProfileInfo):
                return profile
        return None

    def refresh_selected_profile_cache(self) -> None:
        profile = self._current_profile_for_cache()
        if not isinstance(profile, ChromeProfileInfo):
            QMessageBox.warning(self, "Chrome cache", "Chưa chọn Chrome Profile hợp lệ trong danh sách user.")
            return

        source_text = self.chrome_data_edit.text().strip()
        if not source_text:
            QMessageBox.warning(self, "Chrome cache", "Chưa có đường dẫn Chrome User Data.")
            return

        source_dir = Path(source_text)
        cache_dir = profile_cache_dir(source_dir, profile.directory)
        size_text = format_size(directory_size_bytes(cache_dir))
        answer = QMessageBox.question(
            self,
            "Làm mới Chrome Profile",
            (
                f"Xóa cache của profile:\n{profile.label}\n\n"
                f"Dung lượng cache hiện tại: {size_text}\n\n"
                "Chrome Profile thật không bị thay đổi. Lần chạy tiếp theo tool sẽ "
                "tạo lại cache nên lần mở đầu tiên có thể lâu hơn. Tiếp tục?"
            ),
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            existed, _ = invalidate_profile_cache(source_dir, profile.directory)
        except OSError as error:
            QMessageBox.critical(
                self,
                "Không xóa được cache",
                f"Không xóa được cache profile. Hãy đóng Chrome do Tool SEO mở rồi thử lại.\n\n{error}",
            )
            return

        if existed:
            QMessageBox.information(
                self,
                "Đã làm mới Profile",
                "Đã xóa cache của profile đang chọn. Lần chạy tiếp theo sẽ tạo lại từ Chrome Profile thật.",
            )
        else:
            QMessageBox.information(
                self,
                "Chrome cache",
                "Profile này chưa có cache. Tool sẽ tự tạo cache ở lần chạy đầu tiên.",
            )

    def clear_chrome_profile_cache(self) -> None:
        root = chrome_profile_cache_root()
        size_text = format_size(directory_size_bytes(root))
        answer = QMessageBox.question(
            self,
            "Xóa toàn bộ Chrome cache",
            (
                f"Xóa toàn bộ Chrome Profile cache của Tool SEO?\n\n"
                f"Dung lượng hiện tại: {size_text}\n"
                f"Vị trí: {root}\n\n"
                "Dữ liệu Chrome thật không bị xóa. Các profile sẽ được tạo cache lại khi dùng lần tiếp theo."
            ),
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            existed, _ = clear_all_chrome_profile_cache()
        except OSError as error:
            QMessageBox.critical(
                self,
                "Không xóa được cache",
                f"Không xóa được Chrome cache. Hãy đóng Chrome do Tool SEO mở rồi thử lại.\n\n{error}",
            )
            return

        QMessageBox.information(
            self,
            "Chrome cache",
            "Đã xóa toàn bộ Chrome cache." if existed else "Hiện chưa có Chrome cache để xóa.",
        )

    def _validate(self) -> tuple[bool, str]:
        prompt = Path(self.prompt_picker.text())
        workspace = Path(self.workspace_picker.text())
        if self.ensure_rate_checkbox.isChecked():
            from .rate_assurance import validate_settings
            try:
                validate_settings(self.rate_trigger_combo.currentData(), self.rate_target_combo.currentData(), self.rate_rounds_spin.value())
            except ValueError as error:
                return False, str(error)
        if not prompt.exists():
            return False, "Không tìm thấy file Excel prompt."
        if prompt.suffix.lower() not in {".xlsx", ".xlsm"}:
            return False, "File prompt phải là .xlsx hoặc .xlsm."
        if self.resume_picker.text():
            resume = Path(self.resume_picker.text()).expanduser()
            if not resume.is_file() or resume.suffix.lower() != ".xlsx":
                return False, "Resume Excel phải là file kết quả .xlsx tồn tại."
            if resume.resolve() == prompt.resolve():
                return False, "Excel prompt và Resume Excel phải là hai file khác nhau."
        if not self.keyword_list_editor.values():
            return False, "Chưa nhập keyword cần kiểm tra."
        if self.profile_list.count() <= 0:
            return False, "Chưa có Chrome user/profile hợp lệ."
        selected_profiles = self._selected_profile_directories()
        # Không tick user nào được hiểu là chọn toàn bộ; start_run sẽ tick lại
        # toàn bộ trên UI trước khi lưu cấu hình/chạy engine.
        if not selected_profiles:
            selected_profiles = self._profile_directories_in_list_order()
        try:
            workspace.mkdir(parents=True, exist_ok=True)
        except OSError as error:
            return False, f"Không tạo được workspace: {error}"
        return True, ""

    def _reset_monitor(self) -> None:
        self.current_prompt = 0
        self.current_check = 0
        self.current_total = 0
        self.current_keywords = ""
        self.latest_excel_path = None
        self.latest_image_dir = None
        self.latest_output_dir = None
        self.stats = {"Xuất hiện": 0, "Không xuất hiện": 0, "Giới hạn tin nhắn": 0, "Lỗi": 0}
        self.structured_events_active = False
        self.completed_searches = 0
        self.result_table.setRowCount(0)
        self.log_edit.clear()
        self.progress.setValue(0)
        self.progress.setFormat("0 / 0")
        self._refresh_stats(0)

    def _estimate_prompt_count(self) -> int:
        """Đếm prompt giống engine: dòng 1 là tiêu đề, dữ liệu bắt đầu từ dòng 2."""
        path = Path(self.prompt_picker.text())
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            count = 0
            for cell in ws.iter_rows(
                min_row=2,
                min_col=1,
                max_col=1,
                values_only=True,
            ):
                value = cell[0]
                if value is None:
                    continue
                prompt = str(value).strip()
                if not prompt:
                    continue
                count += 1
            return count
        finally:
            wb.close()

    def _set_configuration_locked(self, locked: bool) -> None:
        """Prevent settings from changing while an engine run is active."""
        for group in (
            self.files_group,
            self.keyword_group,
            self.website_group,
            self.api_group,
            self.runtime_group,
            self.chrome_group,
        ):
            group.setEnabled(not locked)

    def _append_log(self, text: str) -> None:
        if not text:
            return
        self.log_edit.appendPlainText(text)
        self.log_edit.verticalScrollBar().setValue(
            self.log_edit.verticalScrollBar().maximum()
        )

    def _prepare_realtime_files(self, workspace: Path) -> None:
        self._event_file_path = workspace / ".gpt_tool_ui_events.jsonl"
        self._worker_log_path = workspace / ".gpt_tool_worker.log"
        for path in (self._event_file_path, self._worker_log_path):
            try:
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(b"")
            except OSError:
                pass
        self._event_offset = 0
        self._worker_log_offset = 0
        self._event_buffer = b""
        self._worker_log_buffer = b""
        self._realtime_file_mode = True
        self._realtime_timer.start()

    def _read_new_file_lines(
        self,
        path: Path | None,
        offset_attr: str,
        buffer_attr: str,
    ) -> list[str]:
        if path is None or not path.exists():
            return []
        offset = int(getattr(self, offset_attr, 0))
        buffer = bytes(getattr(self, buffer_attr, b""))
        try:
            with path.open("rb") as handle:
                handle.seek(offset)
                chunk = handle.read()
                setattr(self, offset_attr, handle.tell())
        except OSError:
            return []
        if not chunk:
            return []
        data = buffer + chunk
        pieces = data.split(b"\n")
        setattr(self, buffer_attr, pieces.pop() if pieces else b"")
        return [piece.decode("utf-8", errors="replace").rstrip("\r") for piece in pieces]

    def _poll_realtime_files(self) -> None:
        for line in self._read_new_file_lines(
            self._event_file_path, "_event_offset", "_event_buffer"
        ):
            if not line:
                continue
            event = parse_ui_event(line)
            if event is not None:
                self.structured_events_active = True
                self._handle_ui_event(event)

        for line in self._read_new_file_lines(
            self._worker_log_path, "_worker_log_offset", "_worker_log_buffer"
        ):
            if not line or line.startswith("@@UI_EVENT@@"):
                continue
            self._append_log(line)

    def start_run(self, _checked=False) -> None:
        # UX mặc định: nếu người dùng không tick user nào thì dùng toàn bộ user
        # theo thứ tự danh sách hiện tại, thay vì chặn không cho chạy.
        if self.profile_list.count() > 0 and not self._selected_profile_directories():
            self.select_all_profiles()
            self.log_edit.appendPlainText(
                "Không chọn user nào -> Tool SEO tự chọn toàn bộ Chrome user trong danh sách."
            )

        valid, message = self._validate()
        if not valid:
            QMessageBox.warning(self, "Thiếu thông tin", message)
            return

        self._save_settings()
        self._reset_monitor()

        # Show the real total immediately, before Chrome finishes starting.
        try:
            prompt_count = self._estimate_prompt_count()
        except Exception:
            prompt_count = 0
        estimated_total = prompt_count * self.checks_spin.value()
        if estimated_total > 0:
            self.current_total = estimated_total
            self.progress.setRange(0, estimated_total)
            self.progress.setValue(0)
            self.progress.setFormat(f"0 / {estimated_total}")
            self.current_label.setText(
                f"Chuẩn bị chạy {prompt_count} prompt × "
                f"{self.checks_spin.value()} check = {estimated_total} search"
            )

        selected_profile_dirs = self._selected_profile_directories()
        args = [
            str(Path(self.prompt_picker.text()).resolve()),
            "--checks-per-prompt", str(self.checks_spin.value()),
            "--max-tabs", str(self.tabs_spin.value()),
            "--link-type", str(self.link_type_combo.currentData()),
        ]
        if self.ensure_rate_checkbox.isChecked():
            args += ['--ensure-rate', '--rate-trigger', str(self.rate_trigger_combo.currentData()),
                     '--rate-target', str(self.rate_target_combo.currentData()),
                     '--rate-rounds', str(self.rate_rounds_spin.value())]
        if self.resume_picker.text():
            args += ["--resume", str(Path(self.resume_picker.text()).expanduser().resolve())]
        for keyword in self.keyword_list_editor.values():
            args += ["--keyword-value", keyword]
        for domain in self.website_list_editor.values():
            args += ["--reference-domain-value", domain]
        for directory in selected_profile_dirs:
            args += ["--chrome-profile-pool", directory]
        chrome_dir = self.chrome_data_edit.text().strip()
        if chrome_dir:
            args += ["--chrome-user-data-dir", str(Path(chrome_dir).resolve())]
        if self.upload_overview_checkbox.isChecked():
            args.append("--upload-overview")
        if not self.keyword_box_checkbox.isChecked():
            args.append("--no-keyword-box")
        if not self.clock_box_checkbox.isChecked():
            args.append("--no-clock-box")
        if not self.chrome_background_checkbox.isChecked():
            args.append("--show-chrome")

        workspace = Path(self.workspace_picker.text()).resolve()
        self._prepare_realtime_files(workspace)
        self.status_label.setText("Đang khởi động…")
        self._set_configuration_locked(True)
        self.start_button.setEnabled(False)
        self.stop_button.setEnabled(True)
        try:
            self.runner.start(
                project_root() / "app.py",
                args,
                workspace,
                worker_marker="--chatgpt-worker",
                env_overrides={
                    "IMGBB_API_KEYS_JSON": "[]",
                    "GPT_TOOL_UI_EVENT_FILE": str(self._event_file_path),
                    "GPT_TOOL_WORKER_LOG_FILE": str(self._worker_log_path),
                },
            )
        except Exception as error:
            self._realtime_timer.stop()
            self._realtime_file_mode = False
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
            "Dừng tiến trình hiện tại? Kết quả đã ghi trước đó vẫn được giữ.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer == QMessageBox.Yes:
            self.status_label.setText("Đang dừng…")
            self.runner.stop()

    def _on_process_started(self) -> None:
        self.status_label.setText("Đang chạy")
        self._set_configuration_locked(True)
        self._update_buttons()

    def _on_process_finished(self, exit_code: int) -> None:
        self._poll_realtime_files()
        self._realtime_timer.stop()
        self._realtime_file_mode = False
        if exit_code == 0:
            self.status_label.setText("Hoàn thành")
        elif exit_code == 3:
            self.status_label.setText("Hết vòng · Chưa đạt tỷ lệ")
        elif exit_code in {130, -1}:
            self.status_label.setText("Đã dừng")
        else:
            self.status_label.setText(f"Kết thúc lỗi ({exit_code})")
        self._set_configuration_locked(False)
        self._update_buttons()

    def _update_buttons(self) -> None:
        running = self.runner.is_running()
        self.start_button.setEnabled(not running)
        self.stop_button.setEnabled(running)
        self.refresh_profiles_button.setEnabled(not running)
        self.refresh_profile_cache_button.setEnabled(not running)
        self.clear_chrome_cache_button.setEnabled(not running)
        self.open_excel_button.setEnabled(self.latest_excel_path is not None and self.latest_excel_path.exists())

    def _handle_output_line(self, line: str) -> None:
        if not line:
            return
        if self._realtime_file_mode:
            # The file channel is primary in both source and packaged EXE modes.
            # Ignore duplicated QProcess stdout to avoid duplicate rows/log lines.
            return

        event = parse_ui_event(line)
        if event is not None:
            self.structured_events_active = True
            self._handle_ui_event(event)
            return

        # Keep the human-readable engine log visible. Structured event lines are
        # hidden so users do not see JSON noise.
        self._append_log(line)

        # Legacy parser remains as fallback for old engines. Once structured
        # events are detected, do not parse the same result twice.
        if self.structured_events_active:
            excel_path = parse_excel_path(line)
            if excel_path:
                self.latest_excel_path = Path(excel_path.strip('"'))
                self._update_buttons()
            image_dir = parse_image_dir(line)
            if image_dir:
                self.latest_image_dir = Path(image_dir.strip('"'))
            return

        progress = parse_progress(line)
        if progress:
            self.current_prompt = progress.prompt_index
            self.current_check = progress.check_index
            self.current_total = progress.total_searches
            self.progress.setRange(0, max(1, progress.total_searches))
            self.progress.setValue(max(0, progress.search_index - 1))
            self.progress.setFormat(
                f"{max(0, progress.search_index - 1)} / {progress.total_searches}"
            )
            self.current_label.setText(
                f"Search {progress.search_index}/{progress.total_searches} · "
                f"Prompt {progress.prompt_index} · Check {progress.check_index}"
            )

        keywords = parse_keywords(line)
        if keywords is not None:
            self.current_keywords = keywords

        result = parse_result(line)
        if result:
            self._append_result(
                result.search_index,
                self.current_prompt,
                self.current_check,
                result.status,
                self.current_keywords,
                result.link,
            )
            done = self.result_table.rowCount()
            if self.current_total:
                self.progress.setValue(min(done, self.current_total))
                self.progress.setFormat(f"{min(done, self.current_total)} / {self.current_total}")
            self._refresh_stats(done)
            self.current_keywords = ""

        excel_path = parse_excel_path(line)
        if excel_path:
            self.latest_excel_path = Path(excel_path.strip('"'))
            self._update_buttons()

        image_dir = parse_image_dir(line)
        if image_dir:
            self.latest_image_dir = Path(image_dir.strip('"'))

    def _handle_ui_event(self, event: dict) -> None:
        event_type = str(event.get("event", ""))

        if event_type == 'assurance_progress':
            self.current_keywords = ''
            found, checks = int(event.get('found', 0)), max(1, int(event.get('checks', 1)))
            text = (f"Đảm bảo · Prompt {event.get('prompt_index')} · {found}/{checks} ({found*100/checks:.1f}%) "
                    f"→ {event.get('target')}% · Vòng {event.get('round')}/{event.get('rounds')} · {event.get('message', '')}")
            self.status_label.setText("Đang đảm bảo tỷ lệ")
            self.current_label.setText(text)
            self._append_log(text)
            return

        if event_type == "run_started":
            output_dir = str(event.get("output_dir", "") or "")
            if output_dir:
                self.latest_output_dir = Path(output_dir)
            total = int(event.get("total_searches", 0) or 0)
            prompt_count = int(event.get("prompt_count", 0) or 0)
            checks = int(event.get("checks_per_prompt", 0) or 0)
            tabs = int(event.get("max_tabs", 0) or 0)
            self.current_total = total
            self.progress.setRange(0, max(1, total))
            self.progress.setValue(self.completed_searches)
            self.progress.setFormat(f"{self.completed_searches} / {total}")
            self.current_label.setText(
                f"Đang khởi động Chrome · {prompt_count} prompt × {checks} check · "
                f"{tabs} tab/batch"
            )
            self._append_log(
                f"Bắt đầu: {prompt_count} prompt × {checks} check = {total} search | "
                f"{tabs} tab/batch"
            )
            return

        if event_type == "search_started":
            search_index = int(event.get("search_index", 0) or 0)
            total = int(event.get("total_searches", self.current_total) or self.current_total)
            self.current_prompt = int(event.get("prompt_index", 0) or 0)
            self.current_check = int(event.get("check_index", 0) or 0)
            self.current_total = total
            self.current_keywords = ""
            self.progress.setRange(0, max(1, total))
            self.progress.setValue(min(self.completed_searches, total))
            self.progress.setFormat(f"{self.completed_searches} / {total}")
            self.current_label.setText(
                f"Search {search_index}/{total} · Prompt {self.current_prompt} · "
                f"Check {self.current_check} · Đang xử lý"
            )
            return

        if event_type == "waiting":
            search_index = int(event.get("search_index", 0) or 0)
            elapsed = int(event.get("elapsed", 0) or 0)
            timeout = int(event.get("timeout", 0) or 0)
            length = int(event.get("text_length", 0) or 0)
            generating = bool(event.get("generating", False))
            self.current_label.setText(
                f"Search {search_index}/{self.current_total} · Prompt {self.current_prompt} · "
                f"Check {self.current_check} · Chờ câu trả lời {elapsed}s/{timeout}s · "
                f"{length} ký tự · đang tạo={'Có' if generating else 'Không'}"
            )
            return

        if event_type == "keyword_result":
            matched = event.get("matched") or []
            if isinstance(matched, list):
                self.current_keywords = ", ".join(str(item) for item in matched)
            return

        if event_type == "stage":
            search_index = int(event.get("search_index", 0) or 0)
            message = str(event.get("message", "Đang xử lý..."))
            self.current_label.setText(
                f"Search {search_index}/{self.current_total} · Prompt {self.current_prompt} · "
                f"Check {self.current_check} · {message}"
            )
            return

        if event_type == "search_completed":
            search_index = int(event.get("search_index", 0) or 0)
            prompt_index = int(event.get("prompt_index", 0) or 0)
            check_index = int(event.get("check_index", 0) or 0)
            total = int(event.get("total_searches", self.current_total) or self.current_total)
            status = str(event.get("status", ""))
            link = str(event.get("link", ""))
            source_links_payload = event.get("source_links") or []
            if isinstance(source_links_payload, list):
                source_links = [str(item) for item in source_links_payload if str(item).strip()]
            else:
                source_links = []
            error = str(event.get("error", ""))
            keyword_text = self.current_keywords
            if not keyword_text:
                payload_keywords = event.get("keywords") or []
                if isinstance(payload_keywords, list):
                    keyword_text = ", ".join(str(item) for item in payload_keywords)

            self.current_prompt = prompt_index
            self.current_check = check_index
            self.current_total = total
            self._append_result(
                search_index,
                prompt_index,
                check_index,
                status,
                keyword_text,
                link,
                source_links,
            )
            self.completed_searches = self.result_table.rowCount()
            self.progress.setRange(0, max(1, total))
            self.progress.setValue(min(self.completed_searches, total))
            self.progress.setFormat(f"{min(self.completed_searches, total)} / {total}")
            self._refresh_stats(self.completed_searches)
            self.current_label.setText(
                f"Hoàn thành Search {search_index}/{total} · {status}"
            )
            detail = f"Search {search_index}/{total}: {status}"
            if keyword_text:
                detail += f" | Keyword: {keyword_text}"
            if source_links:
                detail += f" | Link nguồn: {len(source_links)}"
            if error:
                detail += f" | {error}"
            self._append_log(detail)
            self.current_keywords = ""
            return

        if event_type == "run_finished":
            total = int(event.get("total_searches", self.current_total) or self.current_total)
            completed = int(event.get("completed", self.completed_searches) or self.completed_searches)
            self.current_total = total
            self.completed_searches = max(self.completed_searches, completed)
            if total > 0:
                self.progress.setRange(0, total)
                self.progress.setValue(min(self.completed_searches, total))
                self.progress.setFormat(f"{min(self.completed_searches, total)} / {total}")
            message = str(event.get("message", "Hoàn thành."))
            self.current_label.setText(message)
            excel = str(event.get("excel", "") or "")
            image_dir = str(event.get("image_dir", "") or "")
            output_dir = str(event.get("output_dir", "") or "")
            if excel:
                self.latest_excel_path = Path(excel)
            if image_dir:
                self.latest_image_dir = Path(image_dir)
            if output_dir:
                self.latest_output_dir = Path(output_dir)
            self._update_buttons()
            return

    def _append_result(
        self,
        search_index: int,
        prompt_index: int,
        check_index: int,
        status: str,
        keywords: str,
        link: str,
        source_links: list[str] | None = None,
    ) -> None:
        row = next((i for i in range(self.result_table.rowCount())
                    if self.result_table.item(i, 0) and self.result_table.item(i, 0).text() == str(search_index)), None)
        if row is None:
            row = self.result_table.rowCount()
            self.result_table.insertRow(row)
        values = [
            str(search_index),
            str(prompt_index or ""),
            str(check_index or ""),
            status,
            keywords,
            "" if link == "KHÔNG LẤY ĐƯỢC" else link,
            "\n".join(source_links or []),
        ]
        for column, value in enumerate(values):
            item = QTableWidgetItem(value)
            if column in {0, 1, 2, 3}:
                item.setTextAlignment(Qt.AlignCenter)
            self.result_table.setItem(row, column, item)

        self.stats = {"Xuất hiện": 0, "Không xuất hiện": 0, "Giới hạn tin nhắn": 0, "Lỗi": 0}
        for i in range(self.result_table.rowCount()):
            normalized = self.result_table.item(i, 3).text().strip()
            if normalized.startswith("Xuất hiện"):
                self.stats["Xuất hiện"] += 1
            elif normalized.startswith("Không xuất hiện"):
                self.stats["Không xuất hiện"] += 1
            elif "Giới hạn tin nhắn" in normalized:
                self.stats["Giới hạn tin nhắn"] += 1
            elif "Lỗi" in normalized or "Yêu cầu đăng nhập" in normalized:
                self.stats["Lỗi"] += 1

        self.result_table.scrollToBottom()

    def _refresh_stats(self, done: int) -> None:
        self.stat_done.set_value(done)
        self.stat_found.set_value(self.stats["Xuất hiện"])
        self.stat_not_found.set_value(self.stats["Không xuất hiện"])
        self.stat_error.set_value(self.stats["Giới hạn tin nhắn"] + self.stats["Lỗi"])

    def _open_selected_link(self) -> None:
        row = self.result_table.currentRow()
        if row < 0:
            return
        column = self.result_table.currentColumn()
        if column not in {5, 6}:
            column = 5
        item = self.result_table.item(row, column)
        if item:
            first_line = item.text().splitlines()[0].strip() if item.text() else ""
            if first_line.startswith(("http://", "https://")):
                QDesktopServices.openUrl(QUrl(first_line))

    def open_output(self) -> None:
        # Prefer the exact folder created by the latest run; fall back to the
        # output parent before the first run or if the previous folder is gone.
        if self.latest_output_dir and self.latest_output_dir.exists():
            target = self.latest_output_dir
        else:
            target = Path(self.workspace_picker.text() or default_workspace()) / "output"
            target.mkdir(parents=True, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(target.resolve())))

    def open_latest_excel(self) -> None:
        if self.latest_excel_path and self.latest_excel_path.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.latest_excel_path.resolve())))
            return

        output_dir = Path(self.workspace_picker.text() or default_workspace()) / "output"
        files = sorted(output_dir.rglob("GPT_Search_Result_*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
        if files:
            self.latest_excel_path = files[0]
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(files[0].resolve())))
        else:
            QMessageBox.information(self, "Chưa có Excel", "Chưa tìm thấy file kết quả Excel.")


class ChatGPTSettings(SettingsStore):
    def value(self,key,default=None):
        return super().value("chatgpt_lightshot_"+key,default)
    def set_value(self,key,value):
        super().set_value("chatgpt_lightshot_"+key,value)
