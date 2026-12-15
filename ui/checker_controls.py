"""Shared UI controls used by the provider checker pages."""
from __future__ import annotations
from pathlib import Path
from PySide6.QtCore import Qt, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QWidget, QLineEdit, QPushButton, QHBoxLayout, QVBoxLayout, QToolButton, QLabel, QFrame, QFileDialog, QMessageBox
from core.app_paths import resource_path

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
