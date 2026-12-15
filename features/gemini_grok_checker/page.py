"""Gemini / Grok PySide6 UI – same two-panel workflow and live monitor as GPT.

Uses the pre-existing dedicated persistent Selenium AI profiles. A checked AI User
is NOT the user's personal Chrome Default/Profile N; no account data are copied.
"""
from __future__ import annotations

import json
import os
import re
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QCheckBox, QComboBox, QFileDialog, QFormLayout,
    QFrame, QGridLayout, QGroupBox, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPlainTextEdit,
    QProgressBar, QPushButton, QScrollArea, QSizePolicy, QSpinBox,
    QSplitter, QTableWidget, QTableWidgetItem, QToolButton, QVBoxLayout,
    QWidget,
)

from core.app_paths import default_workspace, project_root
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore
from ui.checker_controls import PathPicker, StatCard, PlainValueListEditor
from .profiles import MAX_USERS, default_profile_root, get_profile


class ProviderSettings:
    """Independent preferences, with a one-time read fallback for old GG settings."""
    def __init__(self, store, provider):
        self.store, self.provider = store, provider

    def value(self, key, default=None):
        scoped = key.replace('ggs_', self.provider + '_', 1)
        value = self.store.value(scoped, None)
        if value is not None:
            return value
        # A combined resume file must be chosen explicitly, not inherited.
        return default if key == 'ggs_resume' else self.store.value(key, default)

    def set_value(self, key, value):
        self.store.set_value(key.replace('ggs_', self.provider + '_', 1), value)

    def __getattr__(self, key):
        return getattr(self.store, key)


class GeminiGrokCheckerPage(QWidget):
    """Split settings / live results; order-aware AI User picker and safe resume."""

    def __init__(self, parent=None, *, provider="gemini"):
        super().__init__(parent)
        provider = provider or 'gemini'
        if provider not in ('gemini', 'perplexity'):
            raise ValueError('Unknown provider')
        self.provider = provider
        self.provider_label = provider.title() if provider else 'Gemini / Grok'
        self.settings = ProviderSettings(SettingsStore(), provider) if provider else SettingsStore()
        self.runner = EngineProcessRunner(self)
        self.runner.output_line.connect(self._handle_output_line)
        self.runner.started.connect(self._on_started)
        self.runner.finished.connect(self._on_finished)
        self._mode = ""
        self._finish_marker: Path | None = None
        self._stop_marker: Path | None = None
        self._last_output: Path | None = None
        self._selected_order: list[int] = []
        self._syncing_selection = False
        self._total = 0
        self._completed = 0
        self._result_rows: dict[tuple[int, str, int], int] = {}
        self._counts = {"Xuất hiện": 0, "Không xuất hiện": 0, "Lỗi": 0}
        self._build_ui()
        self._restore()
        self._update_selection_ui()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 14, 18, 18)
        root.setSpacing(12)

        header = QHBoxLayout()
        heading = QVBoxLayout()
        title = QLabel(f"{self.provider_label} Checker")
        title.setObjectName("PageTitle")
        subtitle = QLabel(f"Kiểm tra keyword trên {self.provider_label}, chụp ảnh, lấy nguồn và xuất Excel.")
        subtitle.setObjectName("MutedText")
        subtitle.setWordWrap(True)
        heading.addWidget(title)
        heading.addWidget(subtitle)
        header.addLayout(heading, 1)
        self.status_label = QLabel("Sẵn sàng")
        self.status_label.setObjectName("StatusPill")
        header.addWidget(self.status_label, 0, Qt.AlignTop)
        root.addLayout(header)

        self.splitter = QSplitter(Qt.Horizontal)
        self.splitter.setChildrenCollapsible(False)
        left = QScrollArea()
        left.setObjectName("SettingsScrollArea")
        left.setWidgetResizable(True)
        left.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        left.setFrameShape(QFrame.NoFrame)
        left.setMinimumWidth(390)
        left.setWidget(self._build_settings_panel())
        self.splitter.addWidget(left)
        self.splitter.addWidget(self._build_monitor_panel())
        self.splitter.setStretchFactor(0, 3)
        self.splitter.setStretchFactor(1, 2)
        self.splitter.setSizes([600, 400])
        root.addWidget(self.splitter, 1)
        QTimer.singleShot(0, self._initial_split)

    def _initial_split(self):
        available = max(600, self.splitter.width() - self.splitter.handleWidth())
        self.splitter.setSizes([round(available * .60), round(available * .40)])

    @staticmethod
    def _section(name: str, open_by_default: bool = True, gpt_runtime_caption: bool = False):
        """Build the same compact expand/collapse affordance used by GPT."""
        group = QGroupBox(name)
        group_layout = QVBoxLayout(group)
        group_layout.setContentsMargins(10, 10, 10, 10)
        group_layout.setSpacing(6)
        toggle = QToolButton()
        toggle.setObjectName("CollapsibleSectionButton")
        toggle.setText(("Thiết lập chạy · Bấm để đóng" if open_by_default else "Thiết lập chạy · Bấm để mở")
                       if gpt_runtime_caption else
                       ("Hiển thị thiết lập" if open_by_default else "Mở thiết lập"))
        toggle.setCheckable(True)
        toggle.setChecked(open_by_default)
        toggle.setArrowType(Qt.DownArrow if open_by_default else Qt.RightArrow)
        toggle.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        toggle.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        group_layout.addWidget(toggle)
        details = QWidget()
        details.setVisible(open_by_default)
        group_layout.addWidget(details)

        def change(expanded):
            details.setVisible(expanded)
            toggle.setArrowType(Qt.DownArrow if expanded else Qt.RightArrow)
            toggle.setText(("Thiết lập chạy · Bấm để đóng" if expanded else "Thiết lập chạy · Bấm để mở")
                           if gpt_runtime_caption else
                           ("Hiển thị thiết lập" if expanded else "Mở thiết lập"))

        toggle.toggled.connect(change)
        return group, details

    def _build_settings_panel(self):
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(0, 0, 8, 0)
        layout.setSpacing(10)

        inputs = QGroupBox("Dữ liệu đầu vào")
        data_form = QFormLayout(inputs)
        self.input_picker = PathPicker("file", "Excel (*.xlsx *.xlsm)")
        self.output_picker = PathPicker("dir")
        self.resume_picker = PathPicker("file", "Excel (*.xlsx)")
        self.sheet_edit = QLineEdit()
        self.sheet_edit.setPlaceholderText("Để trống = sheet đầu tiên")
        self.start_row = QSpinBox()
        self.start_row.setRange(1, 999999)
        self.start_row.setValue(2)
        self.prompt_col = QComboBox()
        for col in range(1, 27):
            self.prompt_col.addItem(chr(64 + col), col)
        cols = QWidget()
        col_row = QHBoxLayout(cols)
        col_row.setContentsMargins(0, 0, 0, 0)
        col_row.addWidget(QLabel("Dòng đầu"))
        col_row.addWidget(self.start_row)
        col_row.addWidget(QLabel("Prompt"))
        col_row.addWidget(self.prompt_col)
        data_form.addRow("Excel prompt", self.input_picker)
        data_form.addRow("Workspace", self.output_picker)
        data_form.addRow("Sheet", self.sheet_edit)
        data_form.addRow("Cột / dòng", cols)
        data_form.addRow("Resume Excel", self.resume_picker)
        resume_hint = QLabel("Resume gửi prompt MỚI cho lượt lỗi/chưa hoàn tất (không mở chat cũ); giữ nguyên lượt có ảnh hợp lệ.")
        resume_hint.setObjectName("MutedText")
        resume_hint.setWordWrap(True)
        data_form.addRow("", resume_hint)
        layout.addWidget(inputs)

        # Match the ChatGPT module: keyword values are entered in the UI, not
        # read from an Excel column. A single list applies to every prompt.
        keyword_group, keyword_details = self._section("Keyword cần kiểm tra")
        keyword_layout = QVBoxLayout(keyword_details)
        keyword_layout.setContentsMargins(0, 0, 0, 0)
        self.keyword_list_editor = PlainValueListEditor(
            "Keyword", "Thêm keyword",
            f"Mỗi ô một keyword, áp dụng cho các prompt trên {self.provider_label}."
        )
        keyword_layout.addWidget(self.keyword_list_editor)
        match_hint = QLabel("Khớp chính xác chữ hoa/thường và từ độc lập: MB ≠ mb, MB không khớp trong Techcombank / combank. Unicode NFC vẫn được chuẩn hóa.")
        match_hint.setObjectName("MutedText")
        match_hint.setWordWrap(True)
        keyword_layout.addWidget(match_hint)
        layout.addWidget(keyword_group)

        self.website_list_editor = None
        if self.provider == 'gemini':
            website_group, website_details = self._section("Website lấy link nguồn")
            website_layout = QVBoxLayout(website_details)
            website_layout.setContentsMargins(0, 0, 0, 0)
            self.website_list_editor = PlainValueListEditor(
                "Website", "Thêm website",
                "Mỗi ô một domain/URL. Để trống: lấy tất cả link ngoài từ HTML như ChatGPT.")
            website_layout.addWidget(self.website_list_editor)
            layout.addWidget(website_group)

        platforms = QGroupBox("Nền tảng kiểm tra")
        ai_row = QHBoxLayout(platforms)
        self.gemini = QCheckBox("Gemini")
        self.grok = QCheckBox("Grok")
        self.gemini.setChecked(True)
        self.grok.setChecked(True)
        ai_row.addWidget(self.gemini)
        ai_row.addWidget(self.grok)
        ai_row.addStretch()
        layout.addWidget(platforms)
        platforms.setVisible(self.provider is None)

        runtime, runtime_details = self._section("Thiết lập chạy", gpt_runtime_caption=True)
        runtime_form = QFormLayout(runtime_details)
        runtime_form.setContentsMargins(0, 0, 0, 0)
        self.checks_spin = QSpinBox()
        self.checks_spin.setRange(1, 100)
        self.checks_spin.setValue(10)
        self.checks_spin.setToolTip("Số lần gửi độc lập mỗi prompt trên MỖI nền tảng được chọn (1–100). Mỗi lần có checkpoint riêng.")
        self.tabs = QSpinBox()
        self.tabs.setRange(1, 10)
        self.tabs.setValue(10)
        self.tabs.setToolTip("Mỗi batch gửi tối đa N tab trên cùng AI User, sau đó xác minh và chụp từng tab. Chỉ đổi user khi hết lượt.")
        self.link_type_combo = QComboBox()
        self.link_type_combo.addItem("Viewer (ibb.co)", "viewer")
        self.link_type_combo.addItem("Direct image", "direct")
        self.link_type_combo.setCurrentIndex(1)
        self.link_type_combo.setToolTip("Chọn URL ảnh ImgBB được lưu vào Excel và hiển thị trong log, không thay đổi file ảnh local.")
        self.upload_overview_checkbox = QCheckBox("Upload overview")
        self.upload_overview_checkbox.setToolTip("Luôn lưu ảnh overview tổng hợp local; tick để tải overview lên ImgBB (cần API key).")
        self.keyword_box_checkbox = QCheckBox("Khoanh đỏ từ khóa")
        self.keyword_box_checkbox.setChecked(True)
        self.keyword_box_checkbox.setToolTip(f"Áp dụng cho {self.provider_label}. Tắt để chụp ảnh không khoanh từ khóa; vẫn kiểm tra và đếm từ khóa.")
        self.clock_box_checkbox = QCheckBox("Khoanh đỏ ngày/giờ Windows")
        self.clock_box_checkbox.setChecked(True)
        self.clock_box_checkbox.setToolTip("Chỉ vẽ khung đỏ lên vùng ngày/giờ taskbar Windows thực sự chụp được; không giả lập ngày/giờ.")
        runtime_form.addRow("Check / prompt", self.checks_spin)
        runtime_form.addRow("Tab / batch", self.tabs)
        runtime_form.addRow("Loại URL ImgBB", self.link_type_combo)
        runtime_form.addRow("", self.upload_overview_checkbox)
        runtime_form.addRow("", self.keyword_box_checkbox)
        runtime_form.addRow("", self.clock_box_checkbox)
        layout.addWidget(runtime)

        chrome, chrome_details = self._section("Chrome — AI User dự phòng khi hết lượt")
        chrome_layout = QVBoxLayout(chrome_details)
        chrome_layout.setContentsMargins(0, 0, 0, 0)
        chrome_layout.setSpacing(8)
        chrome_form = QFormLayout()
        self.profile_picker = PathPicker("dir")
        chrome_form.addRow("Profile root", self.profile_picker)
        self.login_select = QComboBox()
        for n in range(1, MAX_USERS + 1):
            self.login_select.addItem(f"AI User {n:02d}", n)
        chrome_form.addRow("Đăng nhập user", self.login_select)
        chrome_layout.addLayout(chrome_form)
        login_buttons = QHBoxLayout()
        self.login_button = QPushButton("Mở Chrome đăng nhập")
        self.login_button.clicked.connect(self._login)
        self.finish_login = QPushButton("Đã đóng Chrome — Lưu phiên")
        self.finish_login.setEnabled(False)
        self.finish_login.clicked.connect(self._complete_login)
        login_buttons.addWidget(self.login_button)
        login_buttons.addWidget(self.finish_login)
        chrome_layout.addLayout(login_buttons)
        note = QLabel("Mỗi AI User là một Chrome profile riêng và giữ đăng nhập giữa các lần chạy. Đăng nhập thủ công, sau đó ĐÓNG cửa sổ Chrome của user đó trước khi lưu phiên. Không dùng Chrome ẩn danh.")
        note.setObjectName("MutedText")
        note.setWordWrap(True)
        chrome_layout.addWidget(note)

        self.profile_toggle = QPushButton("User tham gia (0/10)   ▼")
        self.profile_toggle.setCheckable(True)
        self.profile_toggle.setChecked(False)
        self.profile_toggle.setObjectName("ProfileToggleButton")
        self.profile_toggle.toggled.connect(self._toggle_users)
        chrome_layout.addWidget(self.profile_toggle)
        self.users_panel = QWidget()
        users_layout = QVBoxLayout(self.users_panel)
        users_layout.setContentsMargins(0, 0, 0, 0)
        users_layout.setSpacing(6)
        hint = QLabel("Tick user theo THỨ TỰ dự phòng: 1 → 2 → 3... User đầu chạy liên tục qua các batch. Chỉ khi nền tảng báo hết lượt mới chuyển sang user kế tiếp. Mỗi profile Chrome chỉ chạy một tiến trình tại một thời điểm.")
        hint.setWordWrap(True)
        hint.setObjectName("ProfileHint")
        users_layout.addWidget(hint)
        self.profile_list = QListWidget()
        self.profile_list.setObjectName("ProfileParticipantList")
        self.profile_list.setMinimumHeight(175)
        self.profile_list.setMaximumHeight(220)
        self.profile_list.setUniformItemSizes(True)
        self.profile_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.profile_list.setDragDropMode(QAbstractItemView.NoDragDrop)
        self.profile_list.itemChanged.connect(self._profile_changed)
        self._syncing_selection = True
        for n in range(1, MAX_USERS + 1):
            item = QListWidgetItem(f"AI User {n:02d}")
            item.setData(Qt.UserRole, n)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.profile_list.addItem(item)
        self._syncing_selection = False
        users_layout.addWidget(self.profile_list)
        select_row = QHBoxLayout()
        self.select_all_button = QPushButton("Chọn tất cả")
        self.select_all_button.setObjectName("CompactButton")
        self.select_all_button.clicked.connect(self._select_all)
        self.select_none_button = QPushButton("Bỏ chọn")
        self.select_none_button.setObjectName("CompactButton")
        self.select_none_button.clicked.connect(self._clear_selection)
        select_row.addWidget(self.select_all_button)
        select_row.addWidget(self.select_none_button)
        select_row.addStretch()
        users_layout.addLayout(select_row)
        self.users_panel.setVisible(False)
        chrome_layout.addWidget(self.users_panel)
        layout.addWidget(chrome)

        imgbb, imgbb_details = self._section("ImgBB (tùy chọn)", False)
        img_form = QFormLayout(imgbb_details)
        self.imgbb = QLineEdit()
        self.imgbb.setEchoMode(QLineEdit.Password)
        self.imgbb.setPlaceholderText("API key ImgBB — để trống vẫn lưu ảnh local")
        key_row = QWidget()
        key_layout = QHBoxLayout(key_row)
        key_layout.setContentsMargins(0, 0, 0, 0)
        key_layout.addWidget(self.imgbb, 1)
        self.show_key = QPushButton("Hiện")
        self.show_key.setFixedWidth(64)
        self.show_key.setCheckable(True)
        self.show_key.toggled.connect(self._show_api_key)
        key_layout.addWidget(self.show_key)
        img_form.addRow("API key", key_row)
        self.save_key = QCheckBox("Lưu vào Windows Credential Manager")
        self.save_key.setEnabled(self.settings.keyring_available())
        img_form.addRow("", self.save_key)
        layout.addWidget(imgbb)

        buttons = QHBoxLayout()
        self.start_button = QPushButton("▶  Bắt đầu")
        self.start_button.setObjectName("PrimaryButton")
        self.start_button.setMinimumHeight(42)
        self.start_button.clicked.connect(self._start)
        self.stop_button = QPushButton("■  Dừng an toàn")
        self.stop_button.setEnabled(False)
        self.stop_button.clicked.connect(self._stop)
        buttons.addWidget(self.start_button, 2)
        buttons.addWidget(self.stop_button, 1)
        layout.addLayout(buttons)
        output_buttons = QHBoxLayout()
        self.open_output_button = QPushButton("Mở output")
        self.open_excel_button = QPushButton("Mở Excel mới nhất")
        self.open_output_button.clicked.connect(self._open_output)
        self.open_excel_button.clicked.connect(self._open_excel)
        output_buttons.addWidget(self.open_output_button)
        output_buttons.addWidget(self.open_excel_button)
        layout.addLayout(output_buttons)
        layout.addStretch(1)
        return panel

    def _build_monitor_panel(self):
        panel = QWidget()
        monitor = QVBoxLayout(panel)
        monitor.setContentsMargins(8, 0, 0, 0)
        monitor.setSpacing(10)
        cards = QHBoxLayout()
        self.stat_done = StatCard("Đã xử lý")
        self.stat_found = StatCard("Xuất hiện")
        self.stat_absent = StatCard("Không xuất hiện")
        self.stat_errors = StatCard("Lỗi / Limit")
        for card in (self.stat_done, self.stat_found, self.stat_absent, self.stat_errors):
            cards.addWidget(card)
        monitor.addLayout(cards)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFormat("0 / 0")
        monitor.addWidget(self.progress)
        self.provider_progress = QLabel(f"{self.provider_label}: 0 / 0")
        self.provider_progress.setWordWrap(True)
        monitor.addWidget(self.provider_progress)
        self.current_label = QLabel("Chưa chạy")
        self.current_label.setObjectName("MutedText")
        self.current_label.setWordWrap(True)
        monitor.addWidget(self.current_label)

        # Exactly the GPT live-results layout. "Check" identifies Gemini/Grok;
        # full user, counts, capture status and image metadata remain in Excel.
        self.result_table = QTableWidget(0, 7)
        self.result_table.setHorizontalHeaderLabels([
            "Search", "Prompt", "Check", "Trạng thái", "Keyword", "URL ảnh", "Link nguồn",
        ])
        self.result_table.setAlternatingRowColors(True)
        self.result_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.result_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.result_table.verticalHeader().setVisible(False)
        head = self.result_table.horizontalHeader()
        for index in (0, 1, 2, 3):
            head.setSectionResizeMode(index, QHeaderView.ResizeToContents)
        for index in (4, 5, 6):
            head.setSectionResizeMode(index, QHeaderView.Stretch)
        self.result_table.doubleClicked.connect(self._open_selected_result)
        monitor.addWidget(self.result_table, 3)

        log_group = QGroupBox("Log")
        log_layout = QVBoxLayout(log_group)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(4000)
        log_layout.addWidget(self.log)
        monitor.addWidget(log_group, 2)
        return panel

    def _show_api_key(self, visible: bool):
        self.imgbb.setEchoMode(QLineEdit.Normal if visible else QLineEdit.Password)
        self.show_key.setText("Ẩn" if visible else "Hiện")

    def _toggle_users(self, expanded: bool):
        self.users_panel.setVisible(bool(expanded))
        self._update_selection_ui()

    def _profile_changed(self, item: QListWidgetItem):
        if self._syncing_selection:
            return
        number = int(item.data(Qt.UserRole))
        if item.checkState() == Qt.Checked:
            if number not in self._selected_order:
                self._selected_order.append(number)
        else:
            self._selected_order = [n for n in self._selected_order if n != number]
        self._update_selection_ui()

    def _select_all(self):
        for index in range(self.profile_list.count()):
            self.profile_list.item(index).setCheckState(Qt.Checked)
        self._update_selection_ui()

    def _clear_selection(self):
        for index in range(self.profile_list.count()):
            self.profile_list.item(index).setCheckState(Qt.Unchecked)
        self._update_selection_ui()

    def _update_selection_ui(self):
        self._syncing_selection = True
        try:
            self._selected_order = list(dict.fromkeys(self._selected_order))
            for index in range(self.profile_list.count()):
                item = self.profile_list.item(index)
                num = int(item.data(Qt.UserRole))
                rank = self._selected_order.index(num) + 1 if num in self._selected_order else 0
                item.setText(f"{rank}. AI User {num:02d}" if rank else f"AI User {num:02d}")
                item.setCheckState(Qt.Checked if rank else Qt.Unchecked)
            arrow = "▲" if self.profile_toggle.isChecked() else "▼"
            self.profile_toggle.setText(f"User tham gia ({len(self._selected_order)}/{MAX_USERS})   {arrow}")
        finally:
            self._syncing_selection = False

    def _selected(self) -> list[int]:
        return list(self._selected_order)

    @staticmethod
    def _boolean(value, default=True):
        if isinstance(value, bool):
            return value
        return str(value if value is not None else default).strip().lower() in ("1", "true", "yes")

    def _restore(self):
        if self.website_list_editor is not None:
            try:
                domains = json.loads(str(self.settings.value('ggs_reference_domains', '[]') or '[]'))
                self.website_list_editor.set_values(domains if isinstance(domains, list) else [])
            except (ValueError, TypeError):
                self.website_list_editor.set_values([])
        self.input_picker.setText(str(self.settings.value("ggs_input", "") or ""))
        self.output_picker.setText(str(self.settings.value("ggs_output", str(default_workspace())) or default_workspace()))
        self.profile_picker.setText(str(self.settings.value("ggs_profile_root", str(default_profile_root())) or default_profile_root()))
        self.sheet_edit.setText(str(self.settings.value("ggs_sheet", "") or ""))
        self.resume_picker.setText(str(self.settings.value("ggs_resume", "") or ""))
        self.start_row.setValue(int(self.settings.value("ggs_start_row", 2) or 2))
        self.tabs.setValue(int(self.settings.value("ggs_tabs", 10) or 10))
        self.checks_spin.setValue(int(self.settings.value("ggs_checks_per_prompt", 10) or 10))
        link_index = self.link_type_combo.findData(str(self.settings.value("ggs_imgbb_link_type", "direct") or "direct"))
        self.link_type_combo.setCurrentIndex(link_index if link_index >= 0 else 1)
        self.upload_overview_checkbox.setChecked(self._boolean(self.settings.value("ggs_upload_overview", False), False))
        self.clock_box_checkbox.setChecked(self._boolean(self.settings.value("ggs_clock_box", True)))
        self.keyword_box_checkbox.setChecked(self._boolean(self.settings.value("ggs_keyword_box", True)))
        self.prompt_col.setCurrentIndex(min(25, max(0, int(self.settings.value("ggs_prompt_col", 1) or 1) - 1)))
        stored = str(self.settings.value("ggs_keyword_values", "[]") or "[]")
        try:
            values = json.loads(stored)
            if not isinstance(values, list):
                values = []
        except (ValueError, TypeError):
            values = []
        self.keyword_list_editor.set_values([str(value) for value in values])
        self.gemini.setChecked(self._boolean(self.settings.value("ggs_gemini", True)))
        self.grok.setChecked(self._boolean(self.settings.value("ggs_grok", True)))
        if self.provider:
            self.gemini.setChecked(self.provider == 'gemini')
            self.grok.setChecked(self.provider == 'grok')
        self.login_select.setCurrentIndex(min(MAX_USERS - 1, max(0, int(self.settings.value("ggs_login_user", 1) or 1) - 1)))
        selected = [int(x) for x in re.findall(r"\d+", str(self.settings.value("ggs_profiles", "1") or "1"))]
        self._selected_order = [n for n in dict.fromkeys(selected) if 1 <= n <= MAX_USERS]
        self.imgbb.setText(self.settings.load_imgbb_key())
        self.save_key.setChecked(self._boolean(self.settings.value("ggs_save_imgbb", False), False))

    def _save(self):
        if self.website_list_editor is not None:
            self.settings.set_value('ggs_reference_domains', json.dumps(self.website_list_editor.values(), ensure_ascii=False))
        pairs = {
            "ggs_input": self.input_picker.text(), "ggs_output": self.output_picker.text(),
            "ggs_profile_root": self.profile_picker.text(), "ggs_sheet": self.sheet_edit.text().strip(),
            "ggs_resume": self.resume_picker.text(), "ggs_start_row": self.start_row.value(),
            "ggs_tabs": self.tabs.value(), "ggs_checks_per_prompt": self.checks_spin.value(),
            "ggs_imgbb_link_type": self.link_type_combo.currentData(),
            "ggs_upload_overview": self.upload_overview_checkbox.isChecked(),
            "ggs_clock_box": self.clock_box_checkbox.isChecked(),
            "ggs_keyword_box": self.keyword_box_checkbox.isChecked(),
            "ggs_prompt_col": self.prompt_col.currentData(),
            "ggs_keyword_values": json.dumps(self.keyword_list_editor.values(), ensure_ascii=False),
            "ggs_profiles": ",".join(map(str, self._selected())),
            "ggs_gemini": self.gemini.isChecked(), "ggs_grok": self.grok.isChecked(),
            "ggs_login_user": self.login_select.currentData(),
            "ggs_save_imgbb": self.save_key.isChecked(),
        }
        for key, value in pairs.items():
            self.settings.set_value(key, value)
        if self.save_key.isChecked() and self.imgbb.text().strip():
            ok, message = self.settings.save_imgbb_key(self.imgbb.text().strip())
            if not ok:
                self.log.appendPlainText(message)

    def _set_busy(self, running: bool):
        if self.website_list_editor is not None:
            self.website_list_editor.setEnabled(not running)
        for widget in (
            self.input_picker, self.output_picker, self.resume_picker, self.sheet_edit,
            self.start_row, self.prompt_col, self.keyword_list_editor, self.gemini, self.grok,
            self.tabs, self.checks_spin, self.link_type_combo,
            self.upload_overview_checkbox, self.clock_box_checkbox, self.keyword_box_checkbox,
            self.profile_picker, self.login_select, self.profile_list,
            self.profile_toggle, self.select_all_button, self.select_none_button,
            self.imgbb,
        ):
            widget.setEnabled(not running)
        self.save_key.setEnabled(not running and self.settings.keyring_available())
        self.start_button.setEnabled(not running)
        self.login_button.setEnabled(not running)
        self.stop_button.setEnabled(running and self._mode == "check")
        self.finish_login.setEnabled(running and self._mode == "login")

    def _launch(self, arguments, mode, env=None):
        self._mode = mode
        try:
            self.runner.start(
                project_root() / "app.py", arguments, project_root(),
                env_overrides=env or {}, worker_marker=f"--{self.provider}-worker" if self.provider else "--gemini-grok-worker",
            )
        except Exception as exc:
            self._mode = ""
            self._set_busy(False)
            QMessageBox.critical(self, "Lỗi khởi chạy", str(exc))

    def _login(self):
        if self.runner.is_running():
            return
        value = self.profile_picker.text()
        if not value:
            return QMessageBox.warning(self, "Chrome", "Chọn thư mục Profile root")
        root = Path(value).expanduser()
        number = int(self.login_select.currentData())
        profile = get_profile(root, number)
        marker = default_workspace() / f".{self.provider or 'gg'}_login_done_{os.getpid()}_{number}.flag"
        marker.parent.mkdir(parents=True, exist_ok=True)
        marker.unlink(missing_ok=True)
        self._finish_marker = marker
        self._save()
        self._launch(["--login-user", str(number), "--profile-root", str(root),
                      "--finish-file", str(marker)], "login")
        self.status_label.setText("Đang đăng nhập")
        self.current_label.setText(f"{profile.name}: Đăng nhập thủ công {self.provider_label}, sau đó đóng Chrome.")

    def _complete_login(self):
        if self._mode == "login" and self._finish_marker:
            self._finish_marker.touch()
            self.current_label.setText("Đang xác minh cửa sổ Chrome của AI User đã đóng...")

    def _reset_monitor(self):
        self._total = 0
        self._completed = 0
        self._counts = {"Xuất hiện": 0, "Không xuất hiện": 0, "Lỗi": 0}
        self._result_rows.clear()
        self.result_table.setRowCount(0)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFormat("0 / 0")
        for card in (self.stat_done, self.stat_found, self.stat_absent, self.stat_errors):
            card.set_value(0)

    def _start(self):
        if self.runner.is_running():
            return
        source = Path(self.input_picker.text()).expanduser()
        if not source.is_file() or source.suffix.lower() not in (".xlsx", ".xlsm"):
            return QMessageBox.warning(self, "Excel", "Chọn file Excel .xlsx/.xlsm hợp lệ")
        if not self.profile_picker.text().strip():
            return QMessageBox.warning(self, "Chrome", "Chọn thư mục Profile root")
        if not self._selected():
            return QMessageBox.warning(self, "Chrome", "Tick ít nhất 1 AI User tham gia")
        keywords = self.keyword_list_editor.values()
        if not keywords:
            return QMessageBox.warning(self, "Keyword", "Nhập ít nhất một keyword trực tiếp trên giao diện")
        providers = [self.provider] if self.provider else [key for key, cb in (("gemini", self.gemini), ("grok", self.grok)) if cb.isChecked()]
        if not providers:
            return QMessageBox.warning(self, "Nền tảng", "Chọn Gemini và/hoặc Grok")
        folder = Path(self.output_picker.text() or str(default_workspace())).expanduser()
        try:
            folder.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            return QMessageBox.warning(self, "Workspace", str(exc))
        resume = self.resume_picker.text()
        if resume and not Path(resume).expanduser().is_file():
            return QMessageBox.warning(self, "Resume", "File checkpoint không tồn tại")
        out = Path(resume).expanduser() if resume else folder / f"{self.provider_label.replace(' / ', '_')}_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
        marker = folder / f".{self.provider or 'gg'}_stop_{os.getpid()}.flag"
        marker.unlink(missing_ok=True)
        self._stop_marker = marker
        self._last_output = out
        self._save()
        self._reset_monitor()
        args = [
            "--input", str(source), "--output", str(out),
            "--profile-root", self.profile_picker.text(),
            "--start-row", str(self.start_row.value()),
            "--prompt-col", str(self.prompt_col.currentData()),
            "--profiles", ",".join(map(str, self._selected())),
            "--tabs", str(self.tabs.value()),
            "--checks-per-prompt", str(self.checks_spin.value()),
            "--link-type", str(self.link_type_combo.currentData()),
            "--providers", ",".join(providers),
            "--stop-file", str(marker),
        ]
        if self.website_list_editor is not None:
            for domain in self.website_list_editor.values():
                args.extend(["--reference-domain-value", domain])
        for keyword in keywords:
            args.extend(["--keyword-value", keyword])
        if self.sheet_edit.text().strip():
            args += ["--sheet", self.sheet_edit.text().strip()]
        if resume:
            args.append("--resume")
        if self.upload_overview_checkbox.isChecked():
            args.append("--upload-overview")
        if not self.keyword_box_checkbox.isChecked():
            args.append("--no-keyword-box")
        if not self.clock_box_checkbox.isChecked():
            args.append("--no-clock-box")
        self.log.appendPlainText(f"Kết quả: {out}")
        self._launch(args, "check", {"TOOLSEO_GG_IMGBB_KEY": self.imgbb.text().strip()})
        self.status_label.setText("Đang chạy")
        self.current_label.setText(
            f"Ưu tiên AI User {self._selected()[0]:02d}; {len(self._selected())} user dự phòng · "
            f"{self.checks_spin.value()} check/prompt · {self.tabs.value()} tab/batch · {', '.join(providers)}")

    def _stop(self):
        if self._mode == "check" and self._stop_marker:
            self._stop_marker.write_text(json.dumps({'source':'ui_stop_button',
                'provider':self.provider, 'pid':os.getpid(), 'time':datetime.now().isoformat()}, ensure_ascii=False), encoding='utf-8')
            self.status_label.setText("Đang dừng")
            self.current_label.setText("Đã yêu cầu dừng an toàn; worker sẽ lưu checkpoint sau bước hiện tại.")

    def _on_started(self):
        self._set_busy(True)

    def _on_finished(self, code: int):
        mode = self._mode
        self._mode = ""
        self._set_busy(False)
        self.finish_login.setEnabled(False)
        if mode == "login":
            self.status_label.setText("Đã lưu phiên" if code == 0 else "Lỗi đăng nhập")
            self.current_label.setText("Có thể chọn AI User khác để đăng nhập hoặc bắt đầu kiểm tra." if code == 0 else "Xem Log để biết nguyên nhân.")
        elif code == 0:
            self.status_label.setText("Hoàn thành")
            self.current_label.setText("Đã kiểm tra xong. Có thể mở Excel và thư mục ảnh.")
        else:
            self.status_label.setText("Chưa hoàn tất")
            self.current_label.setText("Có dòng lỗi/chưa xác minh; xem bảng/log, sử dụng Resume Excel để chạy lại.")

    def _handle_output_line(self, line: str):
        if line.startswith("UI_EVENT "):
            try:
                self._on_event(json.loads(line[len("UI_EVENT "):]))
                return
            except (ValueError, TypeError) as exc:
                self.log.appendPlainText(f"Không đọc được sự kiện: {exc}")
        self.log.appendPlainText(line)
        if line.startswith("LỖI"):
            self.current_label.setText(line[:240])

    def _on_event(self, event: dict):
        progress = event.get('provider_progress')
        if progress:
            self.provider_progress.setText(' · '.join(
                f"{name.title()}: {value['processed']}/{value['total']} đã xử lý, {value['confirmed']} xác minh"
                for name,value in progress.items() if not self.provider or name == self.provider))
        kind = event.get("type", "")
        if kind == "started":
            self._total = max(0, int(event.get("total", 0)))
            self._completed = max(0, int(event.get("completed", 0)))
            counts = event.get("counts", {})
            self._counts = {key: max(0, int(counts.get(key, 0))) for key in self._counts}
            self._refresh_stats()
        elif kind == "batch":
            self.current_label.setText(f"{event.get('provider','').title()} · Batch {event.get('batch','')} · {event.get('profile', '')} — Đang mở {event.get('tabs', 0)} tab")
        elif kind == "profile_switch":
            self.current_label.setText(
                f"{event.get('provider','').title()} · {event.get('previous','')} hết lượt "
                f"→ chuyển {event.get('next','')} · còn {event.get('remaining',0)} lượt check")
        elif kind == "quota_exhausted":
            self.current_label.setText(
                f"{event.get('provider','').title()} · Đã hết lượt trên toàn bộ user được chọn · "
                f"còn {event.get('remaining',0)} lượt check; dùng Resume khi có lượt")
        elif kind == "profile_error":
            self.current_label.setText(
                f"{event.get('provider','').title()} · Lỗi {event.get('profile','')}, "
                f"không tự chuyển vì chưa xác nhận hết lượt")
        elif kind == "processed":
            self.current_label.setText(f"{event.get('provider','').title()} · Đã xử lý {event.get('processed',0)}/{event.get('batch_size',0)} tab")
        elif kind == "sent":
            self.current_label.setText(
                f"Đã gửi {event.get('provider', '')} | Dòng {event.get('row', '')} | "
                f"Check {event.get('check_index', 1)} | {event.get('profile', '')} | "
                f"Tab {event.get('tab', '')}/{event.get('batch_size', '')}"
            )
        elif kind == "result":
            self._add_result(event)
            # Engine includes snapshot totals after every checkpoint save.
            self._completed = max(0, int(event.get("completed", self._completed)))
            counts = event.get("counts", {})
            if counts:
                self._counts = {key: max(0, int(counts.get(key, 0))) for key in self._counts}
            self._refresh_stats()
        elif kind == "summary":
            self._completed = max(0, int(event.get("completed", self._completed)))
            self._refresh_stats()

    def _refresh_stats(self):
        self.stat_done.set_value(self._completed)
        self.stat_found.set_value(self._counts["Xuất hiện"])
        self.stat_absent.set_value(self._counts["Không xuất hiện"])
        self.stat_errors.set_value(self._counts["Lỗi"])
        maximum = max(1, self._total)
        self.progress.setRange(0, maximum)
        self.progress.setValue(min(maximum, self._completed))
        self.progress.setFormat(f"{self._completed} / {self._total}")

    def _add_result(self, event: dict):
        """GPT-style seven-column log, one row per (Excel prompt, provider)."""
        row_num = int(event.get("row", 0))
        provider = str(event.get("provider", "")).lower()
        check_index = max(1, int(event.get("check_index", 1) or 1))
        key = (row_num, provider, check_index)
        row = self._result_rows.get(key)
        if row is None:
            row = self.result_table.rowCount()
            self.result_table.insertRow(row)
            self._result_rows[key] = row
        pictures = event.get("images") or []
        uploads = event.get("remote_images") or []
        sources = event.get("links") or []
        # Prefer the public, copyable ImgBB URL; retain a local-path fallback.
        image_target = next((str(x) for x in uploads if x), "") or (
            str(pictures[0]) if pictures else "")
        source_target = "\n".join(str(x) for x in sources if x)
        status = str(event.get("status", ""))
        count = int(event.get("count", 0) or 0)
        keywords = ", ".join(event.get("matched") or []) or str(event.get("keywords", ""))
        # Search counts completed provider checks; Prompt is the original Excel row.
        # Check labels the AI provider, so no extra AI/User columns are needed.
        values = [str(row + 1), str(row_num), f"{provider.title()} #{check_index}", status,
                  keywords, image_target, source_target]
        tooltip = (
            f"{provider.title()} · Check {check_index} · {event.get('profile', '')} · "
            f"{count} lần · Ảnh: {event.get('capture_status', '')}"
        )
        if event.get('error'):
            tooltip += f"\nLỗi: {event['error']}"
        for column, value in enumerate(values):
            cell = QTableWidgetItem(value)
            if column in (0, 1, 2, 3):
                cell.setTextAlignment(Qt.AlignCenter)
            cell.setToolTip(tooltip if column < 5 else str(value or tooltip))
            if column in (5, 6) and value:
                cell.setData(Qt.UserRole, str(value).splitlines()[0].strip())
            self.result_table.setItem(row, column, cell)
        self.current_label.setText(
            f"Đã lưu dòng {row_num} · {provider.title()} · check {check_index} · {status} · {event.get('profile', '')}"
        )
        self.result_table.scrollToBottom()

    def _open_selected_result(self, index):
        row = index.row()
        # Same two clickable columns as GPT (URL ảnh, Link nguồn).
        candidates = [index.column(), 5, 6] if index.column() in (5, 6) else [5, 6]
        for col in dict.fromkeys(candidates):
            cell = self.result_table.item(row, col)
            target = str(cell.data(Qt.UserRole) or "") if cell else ""
            if not target:
                continue
            if re.match(r"^https?://", target, re.I):
                QDesktopServices.openUrl(QUrl(target))
                return
            candidate = Path(target)
            if candidate.is_file():
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(candidate)))
                return

    def _open_output(self):
        folder = (self._last_output.parent if self._last_output else
                  Path(self.output_picker.text() or str(default_workspace())).expanduser())
        if not folder.is_dir():
            return QMessageBox.information(self, "Output", "Thư mục output chưa tồn tại")
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder.resolve())))

    def _open_excel(self):
        candidate = self._last_output
        if not candidate:
            text = self.resume_picker.text()
            if text:
                candidate = Path(text).expanduser()
        if not candidate or not candidate.is_file():
            return QMessageBox.information(self, "Excel", "Chưa có file kết quả. Hãy chạy kiểm tra trước.")
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(candidate.resolve())))
