from pathlib import Path
import json
import uuid
from PySide6.QtCore import QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QFormLayout,
    QLabel, QGroupBox, QLineEdit, QPushButton, QFileDialog, QMessageBox,
    QProgressBar, QPlainTextEdit, QComboBox, QSpinBox, QTabWidget)
from core.app_paths import default_workspace, project_root
from core.process_runner import EngineProcessRunner
from core.settings_store import SettingsStore
from .engine import EVENT_PREFIX, inspect_workbook


class LightshotDownloaderPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.runner = EngineProcessRunner(self)
        self.settings = SettingsStore()
        self._log_path = None
        self._offset = 0
        self._buffer = b''
        self._stop_file = None
        self._output = ''
        self._finished_event = False
        self._timer = QTimer(self)
        self._timer.setInterval(150)
        self._timer.timeout.connect(self._read_log)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 18, 22, 18)
        title = QLabel('Tải ảnh Lightshot từ Excel ChatGPT')
        title.setObjectName('PageTitle')
        layout.addWidget(title)
        hint = QLabel('Chọn Excel, sheet, cột prompt và cột link ảnh. Tool tạo một thư mục cho mỗi prompt và đặt tên ảnh theo prompt kèm số check. Hỗ trợ Lightshot, ImgBB và link ảnh trực tiếp.')
        hint.setWordWrap(True)
        hint.setObjectName('MutedText')
        layout.addWidget(hint)
        self.group = QGroupBox('File Excel và nơi lưu ảnh')
        form = QFormLayout(self.group)
        self.excel_edit = QLineEdit(str(self.settings.value('lightshot/excel', '') or ''))
        self.output_edit = QLineEdit(str(self.settings.value('lightshot/output', str(default_workspace()/'images')) or ''))
        for label, edit, callback in [('Excel ChatGPT', self.excel_edit, self._choose_excel),
                                     ('Thư mục lưu ảnh', self.output_edit, self._choose_output)]:
            row = QWidget()
            line = QHBoxLayout(row)
            line.setContentsMargins(0, 0, 0, 0)
            line.addWidget(edit, 1)
            button = QPushButton('Chọn…')
            button.clicked.connect(callback)
            line.addWidget(button)
            form.addRow(label, row)
        self.sheet_combo = QComboBox()
        self.prompt_column_combo = QComboBox()
        self.image_column_combo = QComboBox()
        self.start_row_spin = QSpinBox()
        self.start_row_spin.setRange(1, 1048576)
        self.start_row_spin.setValue(2)
        self.start_row_spin.setToolTip('Có tiêu đề ở dòng 1: chọn 2. Không có tiêu đề: chọn 1.')
        form.addRow('Sheet', self.sheet_combo)
        form.addRow('Cột prompt', self.prompt_column_combo)
        form.addRow('Cột link ảnh', self.image_column_combo)
        form.addRow('Đọc từ dòng', self.start_row_spin)
        self.columns_hint = QLabel('Chọn file Excel để tải danh sách sheet và cột.')
        self.columns_hint.setWordWrap(True)
        self.columns_hint.setObjectName('MutedText')
        form.addRow(self.columns_hint)
        self._sheets = []
        self._loaded_excel = ''
        self.sheet_combo.currentIndexChanged.connect(self._update_columns)
        layout.addWidget(self.group)
        note = QLabel('Bắt đầu tải ảnh tạo thư mục mới; Resume và tải lại ảnh lỗi dùng lại thư mục cũ. Prompt dài hoặc có ký tự không hợp lệ sẽ được rút gọn tên trên Windows. Kết quả và lỗi từng link được lưu trong ket_qua_tai_anh.csv.')
        note.setWordWrap(True)
        note.setObjectName('MutedText')
        layout.addWidget(note)
        self.resume_group = QGroupBox('Tiếp tục lượt tải / tải lại ảnh lỗi')
        resume_layout = QVBoxLayout(self.resume_group)
        resume_row = QHBoxLayout()
        self.resume_edit = QLineEdit(str(self.settings.value('lightshot/resume', '') or ''))
        self.resume_edit.setPlaceholderText('Chọn thư mục Anh_ChatGPT_… của lượt tải trước')
        resume_row.addWidget(self.resume_edit, 1)
        choose_resume = QPushButton('Chọn thư mục…')
        choose_resume.clicked.connect(self._choose_resume)
        resume_row.addWidget(choose_resume)
        resume_layout.addLayout(resume_row)
        actions = QHBoxLayout()
        self.resume_button = QPushButton('Resume: tiếp tục ảnh còn thiếu / lỗi')
        self.retry_button = QPushButton('Chỉ tải lại ảnh lỗi')
        self.resume_button.clicked.connect(lambda: self._start_resume(False))
        self.retry_button.clicked.connect(lambda: self._start_resume(True))
        actions.addWidget(self.resume_button)
        actions.addWidget(self.retry_button)
        resume_layout.addLayout(actions)
        info = QLabel('Giữ ảnh đã tải thành công; tiếp tục vào cùng thư mục. Lượt cũ chưa có checkpoint cần chọn lại Excel và cột gốc ở trên.')
        info.setWordWrap(True)
        info.setObjectName('MutedText')
        resume_layout.addWidget(info)
        layout.addWidget(self.resume_group)
        buttons = QHBoxLayout()
        self.start_button = QPushButton('Bắt đầu tải ảnh')
        self.start_button.setObjectName('PrimaryButton')
        self.start_button.clicked.connect(self.start_run)
        self.stop_button = QPushButton('Dừng sau ảnh hiện tại')
        self.stop_button.setEnabled(False)
        self.stop_button.clicked.connect(self.stop_run)
        self.open_button = QPushButton('Mở thư mục ảnh')
        self.open_button.clicked.connect(self._open_output)
        for button in (self.start_button, self.stop_button, self.open_button):
            button.setMinimumHeight(40)
            buttons.addWidget(button)
        layout.addLayout(buttons)
        self.status = QLabel('Sẵn sàng')
        layout.addWidget(self.status)
        self.progress = QProgressBar()
        layout.addWidget(self.progress)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMaximumBlockCount(3000)
        self.log_tabs = QTabWidget()
        self.no_link_log = QPlainTextEdit()
        self.error_log = QPlainTextEdit()
        for box in (self.no_link_log,self.error_log):
            box.setReadOnly(True)
            box.setMaximumBlockCount(10000)
        self.log_tabs.addTab(self.log, 'Tất cả')
        self.log_tabs.addTab(self.no_link_log, 'Không có link')
        self.log_tabs.addTab(self.error_log, 'Lỗi tải')
        layout.addWidget(self.log_tabs, 1)
        self.runner.finished.connect(self._on_finished)
        self.runner.process.errorOccurred.connect(self._process_error)
        self._excel_timer = QTimer(self)
        self._excel_timer.setSingleShot(True)
        self._excel_timer.setInterval(300)
        self._excel_timer.timeout.connect(self._reload_columns)
        self.excel_edit.textChanged.connect(lambda: self._excel_timer.start())
        self._reload_columns()

    def _reload_columns(self):
        self._excel_timer.stop()
        path = Path(self.excel_edit.text().strip()).expanduser()
        self._loaded_excel = ''
        self._sheets = []
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.prompt_column_combo.clear()
        self.image_column_combo.clear()
        try:
            if not path.is_file() or path.suffix.lower() not in ('.xlsx', '.xlsm'):
                self.columns_hint.setText('Chọn file Excel .xlsx/.xlsm để tải danh sách sheet và cột.')
                return
            self._sheets = inspect_workbook(path)
            if not self._sheets:
                raise ValueError('Excel không có sheet hiển thị.')
            self._loaded_excel = str(path.resolve())
            for item in self._sheets:
                self.sheet_combo.addItem(item['name'], item['name'])
            self.start_row_spin.setValue(2)
            try:
                saved = json.loads(str(self.settings.value('lightshot/columns', '{}') or '{}'))
            except (ValueError, TypeError):
                saved = {}
            if not isinstance(saved, dict):
                saved = {}
            if saved.get('path') == self._loaded_excel:
                index = self.sheet_combo.findData(saved.get('sheet'))
                if index >= 0:
                    self.sheet_combo.setCurrentIndex(index)
            else:
                saved = {}
                # Prefer the existing ChatGPT result sheet when present.
                for i, item in enumerate(self._sheets):
                    headers = {c['header'].casefold() for c in item['columns']}
                    if {'prompt', 'url ảnh'} <= headers:
                        self.sheet_combo.setCurrentIndex(i)
                        break
            self._update_columns()
            for combo, key in ((self.prompt_column_combo, 'prompt'), (self.image_column_combo, 'image')):
                index = combo.findData(saved.get(key))
                if index >= 0:
                    combo.setCurrentIndex(index)
            if isinstance(saved.get('start_row'), int):
                self.start_row_spin.setValue(saved['start_row'])
        except Exception as error:
            self._loaded_excel = ''
            self.columns_hint.setText('Không đọc được Excel: ' + str(error))
        finally:
            self.sheet_combo.blockSignals(False)

    def _update_columns(self):
        self.prompt_column_combo.clear()
        self.image_column_combo.clear()
        index = self.sheet_combo.currentIndex()
        if not 0 <= index < len(self._sheets):
            return
        item = self._sheets[index]
        for col in item['columns']:
            self.prompt_column_combo.addItem(col['label'], col['index'])
            self.image_column_combo.addItem(col['label'], col['index'])
        self.image_column_combo.setCurrentIndex(min(1, len(item['columns'])-1))
        for combo, names in ((self.prompt_column_combo, ('prompt', 'promt', 'câu hỏi', 'question')),
                             (self.image_column_combo, ('url ảnh', 'link ảnh', 'image url', 'chatgpt'))):
            for name in names:
                found = next((c['index'] for c in item['columns'] if c['header'].casefold() == name), None)
                if found is not None:
                    combo.setCurrentIndex(combo.findData(found))
                    break
        self.columns_hint.setText(f'Sheet có {item["rows"]} dòng. Chọn đúng hai cột; có tiêu đề dòng 1 thì đọc từ dòng 2.')

    def _choose_excel(self):
        path, _ = QFileDialog.getOpenFileName(self, 'Chọn Excel đầu ra ChatGPT', self.excel_edit.text(), 'Excel (*.xlsx *.xlsm)')
        if path:
            self.excel_edit.setText(path)

    def _choose_output(self):
        path = QFileDialog.getExistingDirectory(self, 'Chọn thư mục lưu ảnh', self.output_edit.text())
        if path:
            self.output_edit.setText(path)

    def _open_output(self):
        path = self._output or self.output_edit.text().strip()
        if path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(path))

    def _busy(self, running):
        self.group.setEnabled(not running)
        self.resume_group.setEnabled(not running)
        self.start_button.setEnabled(not running)
        self.stop_button.setEnabled(running)

    def start_run(self):
        if self.runner.is_running():
            return
        excel = Path(self.excel_edit.text().strip())
        output_text = self.output_edit.text().strip()
        if not excel.is_file() or excel.suffix.lower() not in ('.xlsx', '.xlsm') or not output_text:
            QMessageBox.warning(self, 'Thiếu dữ liệu', 'Chọn file Excel .xlsx/.xlsm và thư mục lưu ảnh.')
            return
        self._excel_timer.stop()
        if self._loaded_excel != str(excel.resolve()):
            self._reload_columns()
        pc = self.prompt_column_combo.currentData()
        ic = self.image_column_combo.currentData()
        sheet = self.sheet_combo.currentData()
        if not self._loaded_excel or not sheet or pc is None or ic is None or pc == ic:
            QMessageBox.warning(self, 'Chọn cột Excel', 'Chọn sheet và hai cột khác nhau cho prompt và link ảnh.')
            return
        try:
            output = Path(output_text).expanduser().resolve()
            output.mkdir(parents=True, exist_ok=True)
            logs = output/'logs'
            logs.mkdir(exist_ok=True)
            run_id = uuid.uuid4().hex
            self._log_path = logs/f'{run_id}.log'
            self._stop_file = logs/f'{run_id}.stop'
            self._offset = 0
            self._buffer = b''
            self._finished_event = False
            self._output = str(output)
            self.log.clear()
            self.no_link_log.clear()
            self.error_log.clear()
            self.progress.setValue(0)
            self.status.setText('Đang đọc Excel…')
            self.settings.set_value('lightshot/excel', str(excel))
            self.settings.set_value('lightshot/output', str(output))
            self.settings.set_value('lightshot/columns', json.dumps(dict(path=self._loaded_excel,
                sheet=sheet, prompt=pc, image=ic, start_row=self.start_row_spin.value()), ensure_ascii=False))
            self._busy(True)
            self.runner.start(project_root()/'app.py', ['--excel', str(excel.resolve()),
                '--output', str(output), '--stop-file', str(self._stop_file),
                '--sheet', sheet, '--prompt-column', str(pc), '--image-column', str(ic),
                '--start-row', str(self.start_row_spin.value())], output,
                env_overrides={'GPT_TOOL_WORKER_LOG_FILE': str(self._log_path)},
                worker_marker='--lightshot-worker')
            self._timer.start()
        except Exception as error:
            self._busy(False)
            QMessageBox.warning(self, 'Không thể tải ảnh', str(error))

    def _choose_resume(self):
        path = QFileDialog.getExistingDirectory(self, 'Chọn thư mục lượt tải cũ', self.resume_edit.text())
        if path:
            self.resume_edit.setText(path)

    def _start_resume(self, retry_failed=False):
        if self.runner.is_running():
            return
        folder = Path(self.resume_edit.text().strip()).expanduser()
        if not self.resume_edit.text().strip() or not folder.is_dir():
            QMessageBox.warning(self, 'Resume', 'Chọn thư mục lượt tải cũ.')
            return
        folder = folder.resolve()
        args = ['--resume', str(folder)]
        if retry_failed:
            args.append('--retry-failed')
        if not (folder/'resume_download.json').is_file():
            excel = Path(self.excel_edit.text().strip()).expanduser()
            if self._loaded_excel != str(excel.resolve()):
                self._reload_columns()
            pc, ic = self.prompt_column_combo.currentData(), self.image_column_combo.currentData()
            if not (folder/'ket_qua_tai_anh.csv').is_file() or not self._loaded_excel or pc == ic or pc is None or ic is None:
                QMessageBox.warning(self, 'Resume bản cũ', 'Cần CSV kết quả trong thư mục cũ và chọn lại Excel/sheet/cột gốc ở trên.')
                return
            args += ['--excel', str(excel.resolve()), '--sheet', self.sheet_combo.currentData(),
                     '--prompt-column', str(pc), '--image-column', str(ic),
                     '--start-row', str(self.start_row_spin.value())]
        try:
            self._excel_timer.stop()
            logs = folder/'logs'
            logs.mkdir(exist_ok=True)
            run_id = uuid.uuid4().hex
            self._log_path = logs/f'{run_id}.log'
            self._stop_file = logs/f'{run_id}.stop'
            self._offset = 0
            self._buffer = b''
            self._finished_event = False
            self._output = str(folder)
            self.log.clear()
            self.no_link_log.clear()
            self.error_log.clear()
            self.progress.setValue(0)
            self.status.setText('Đang kiểm tra ảnh đã tải…')
            self.settings.set_value('lightshot/resume', str(folder))
            self._busy(True)
            self.runner.start(project_root()/'app.py', args+['--stop-file', str(self._stop_file)], folder,
                env_overrides={'GPT_TOOL_WORKER_LOG_FILE': str(self._log_path)}, worker_marker='--lightshot-worker')
            self._timer.start()
        except Exception as error:
            self._busy(False)
            QMessageBox.warning(self, 'Không thể Resume', str(error))

    def stop_run(self):
        if self._stop_file:
            self._stop_file.touch()
            self.status.setText('Đang dừng sau ảnh hiện tại…')
            self.stop_button.setEnabled(False)

    def _process_error(self, error):
        from PySide6.QtCore import QProcess
        if error == QProcess.FailedToStart:
            self._timer.stop()
            self._busy(False)
            self.status.setText('Không khởi động được tiến trình tải ảnh.')

    def _read_log(self):
        if not self._log_path or not self._log_path.exists():
            return
        with self._log_path.open('rb') as stream:
            stream.seek(self._offset)
            self._buffer += stream.read()
            self._offset = stream.tell()
        while b'\n' in self._buffer:
            line, self._buffer = self._buffer.split(b'\n', 1)
            line = line.decode('utf-8', errors='replace').strip()
            if not line.startswith(EVENT_PREFIX):
                if line:
                    self.log.appendPlainText(line)
                continue
            try:
                data = json.loads(line[len(EVENT_PREFIX):])
            except ValueError:
                continue
            event = data.get('event')
            if event == 'started':
                self._output = data['output']
                self.resume_edit.setText(self._output)
                self.settings.set_value('lightshot/resume', self._output)
                self.progress.setRange(0, max(1, data['total']))
                self.status.setText(f'Đang tải {data["total"]} mục · Giữ {data.get("skipped", 0)} ảnh đã có')
            elif event == 'progress':
                self.progress.setValue(data['done'])
                self.status.setText(f'{data["done"]}/{data["total"]} · Đã tải {data["success"]} · Không có link {data.get("no_link",0)} · Lỗi tải {data["failed"]}')
                self._append_record(data)
            elif event == 'record':
                self._append_record(data)
            elif event == 'categories':
                self.no_link_log.clear()
                self.error_log.clear()
                for record in data['records']:
                    self._append_record(record, overall=False)
            elif event == 'finished':
                self._finished_event = True
                label = 'Đã dừng' if data['stopped'] else 'Hoàn tất'
                self.status.setText(f'{label} · Đã tải {data["success"]} · Không có link {data.get("no_link",0)} · Lỗi tải {data["failed"]} · Còn {data["pending"]}')
            elif event == 'error':
                self._finished_event = True
                self.status.setText('Lỗi: ' + data['error'])
                self.log.appendPlainText(data['error'])

    def _append_record(self, data, overall=True):
        line = f'{data["status"]} | Dòng {data.get("row", "")} | {data["prompt"]} | Check {data["check"]}\n{data.get("url", "")}\n{data.get("file") or data.get("error", "")}'
        if overall:
            self.log.appendPlainText(line)
        if data['status'] == 'Không có link':
            self.no_link_log.appendPlainText(line)
        elif data['status'] == 'Lỗi':
            self.error_log.appendPlainText(line)

    def _on_finished(self, code):
        self._read_log()
        self._timer.stop()
        self._busy(False)
        if not self._finished_event:
            self.status.setText(f'Tiến trình đã dừng (mã {code}); xem nhật ký.')
        if self._stop_file:
            self._stop_file.unlink(missing_ok=True)
