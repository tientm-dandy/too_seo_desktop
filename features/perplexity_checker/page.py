"""PER uses Gemini's actual controls, multi-user picker and monitor."""
from PySide6.QtWidgets import QLabel, QGroupBox
from features.gemini_grok_checker.page import GeminiGrokCheckerPage

class PerplexityCheckerPage(GeminiGrokCheckerPage):
    def __init__(self,parent=None):
        super().__init__(parent,provider='perplexity')
        for label in self.findChildren(QLabel):
            if label.text().startswith('Tick user theo THỨ TỰ dự phòng:'):
                label.setText('Tick nhiều AI User theo thứ tự phân công batch. Mỗi profile chỉ mở một tiến trình. Gặp quota/CAPTCHA sẽ dừng, không chuyển user để né giới hạn.')
        self.resume_picker.setToolTip('Chọn file PER 6 cột đã xuất. Checkpoint kỹ thuật được tìm tự động trong thư mục _Images cùng tên.')
        if self.settings.value('ggs_imgbb_link_type', None) is None:
            # Match the reference Google Sheet's https://ibb.co/... links.
            self.link_type_combo.setCurrentIndex(self.link_type_combo.findData('viewer'))
        self.link_type_combo.setToolTip('Chọn Viewer (ibb.co) để giống bảng mẫu; có thể chọn Direct image nếu cần.')
        self.tabs.setToolTip('PER xử lý TUẦN TỰ: hoàn tất gửi, đợi, xác minh, chụp ảnh và lưu tab 1 rồi mới sang tab 2; không kiểm tra song song.')
        for group in self.findChildren(QGroupBox):
            if group.title().startswith('Chrome — AI User'):
                group.setTitle('Chrome — AI User tham gia')
        self.profile_toggle.setToolTip('Các user được phân công lần lượt theo batch đã định trước')
        for label in self.findChildren(QLabel):
            if label.text().startswith('Resume chỉ chạy lại dòng lỗi/chưa hoàn thành'):
                label.setText('Resume từ file PER 6 cột; checkpoint chi tiết lưu riêng trong thư mục _Images. Báo cáo xuất chỉ có 1 sheet PER.')
            elif label.text().startswith('Khớp chính xác chữ hoa/thường'):
                label.setText('PER không phân biệt chữ hoa/thường; chỉ khớp nguyên từ/cụm từ, không khớp MB trong Techcombank / combank.')
    def _start(self):
        super()._start()
        if self.runner.is_running():
            self.current_label.setText(f'{len(self._selected())} user · {self.checks_spin.value()} check/prompt · tối đa {self.tabs.value()} tab/batch · chạy tuần tự')

    def _on_event(self, event: dict):
        super()._on_event(event)
        if event.get('type') == 'batch':
            self.current_label.setText(
                f"PER · Batch {event.get('batch', '')} · {event.get('profile', '')} "
                f"· {event.get('tabs', 0)} lượt · xử lý lần lượt từng tab")
