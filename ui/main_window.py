from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QSizePolicy,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from core.app_paths import resource_path
from core.feature_registry import FeatureRegistry


class MainWindow(QMainWindow):
    def __init__(self, registry: FeatureRegistry) -> None:
        super().__init__()
        self.registry = registry
        self.setWindowTitle("Tool SEO")
        icon_path = resource_path("assets/cat_icon.png")
        if icon_path.exists():
            self.setWindowIcon(QIcon(str(icon_path)))
        self.resize(1360, 850)
        self.setMinimumSize(1080, 680)

        root = QWidget()
        self.setCentralWidget(root)
        layout = QHBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        sidebar = QWidget()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(235)
        side_layout = QVBoxLayout(sidebar)
        side_layout.setContentsMargins(16, 18, 16, 16)
        side_layout.setSpacing(12)

        brand = QLabel("Tool SEO")
        brand.setObjectName("BrandTitle")
        caption = QLabel("Tool SEO · Windows x64 · v18.4.6")
        caption.setObjectName("SidebarMuted")
        side_layout.addWidget(brand)
        side_layout.addWidget(caption)

        self.nav = QListWidget()
        self.nav.setObjectName("FeatureNav")
        self.nav.setSpacing(3)
        self.nav.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.nav.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        side_layout.addWidget(self.nav, 1)

        self.stack = QStackedWidget()
        self.stack.setObjectName("FeatureStack")

        layout.addWidget(sidebar)
        layout.addWidget(self.stack, 1)

        for spec in registry.all():
            item = QListWidgetItem(spec.title)
            item.setToolTip(spec.description)
            item.setData(Qt.UserRole, spec.feature_id)
            self.nav.addItem(item)
            page = spec.factory()
            page.setProperty("feature_id", spec.feature_id)
            self.stack.addWidget(page)

        self.nav.currentRowChanged.connect(self.stack.setCurrentIndex)
        if self.nav.count():
            self.nav.setCurrentRow(0)

    def closeEvent(self, event) -> None:
        # Give active feature pages a chance to refuse close while work is running.
        for index in range(self.stack.count()):
            page = self.stack.widget(index)
            runner = getattr(page, "runner", None)
            if runner is not None and runner.is_running():
                from PySide6.QtWidgets import QMessageBox

                answer = QMessageBox.question(
                    self,
                    "Tool đang chạy",
                    "Một tiến trình đang chạy. Dừng tiến trình và đóng ứng dụng?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                if answer != QMessageBox.Yes:
                    event.ignore()
                    return
                # DOC/PDF conversion may be in a non-interruptible Word COM call.
                # Let that page finish the current document and close safely.
                safe_stop = getattr(page, "request_safe_stop_for_close", None)
                if callable(safe_stop) and safe_stop(self.close):
                    event.ignore()
                    return
                runner.stop()
        event.accept()
