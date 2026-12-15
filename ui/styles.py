APP_STYLESHEET = r"""
QMainWindow, QWidget {
    background: #f6f7f9;
    color: #1f2937;
    font-family: "Segoe UI";
    font-size: 10pt;
}

#Sidebar {
    background: #111827;
    color: white;
}

#BrandTitle {
    color: white;
    font-size: 20pt;
    font-weight: 700;
    background: transparent;
}

#SidebarMuted {
    color: #9ca3af;
    background: transparent;
}

#FeatureNav {
    background: transparent;
    border: none;
    color: #d1d5db;
    outline: none;
}

#FeatureNav::item {
    padding: 11px 12px;
    border-radius: 7px;
    margin: 2px 0;
}

#FeatureNav::item:selected {
    background: #2563eb;
    color: white;
}

#FeatureNav::item:hover:!selected {
    background: #1f2937;
}

#FeatureStack {
    background: #f6f7f9;
}

#PageTitle {
    font-size: 21pt;
    font-weight: 700;
}

#MutedText {
    color: #6b7280;
}

#StatusPill {
    background: #e5e7eb;
    border: 1px solid #d1d5db;
    border-radius: 10px;
    padding: 5px 10px;
    font-weight: 600;
}

QGroupBox {
    background: white;
    border: 1px solid #dfe3e8;
    border-radius: 8px;
    margin-top: 10px;
    padding-top: 9px;
    font-weight: 600;
}

QGroupBox::title {
    subcontrol-origin: margin;
    left: 11px;
    padding: 0 5px;
}

QLineEdit, QComboBox, QSpinBox, QPlainTextEdit, QTableWidget {
    background: white;
    border: 1px solid #d1d5db;
    border-radius: 6px;
}

/*
   Keep the painted control and its native hit-box on the same geometry.
   This is especially important on Windows at 125%/150% display scaling.
*/
QLineEdit, QComboBox, QSpinBox {
    min-height: 32px;
    max-height: 32px;
}

QLineEdit {
    padding: 0 8px;
}

QComboBox, QSpinBox {
    padding: 0 30px 0 8px;
}

QPlainTextEdit, QTableWidget {
    padding: 6px;
}

QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QPlainTextEdit:focus {
    border: 1px solid #2563eb;
}

/* ComboBox: the visible arrow area and clickable area are the same 30 px strip. */
QComboBox::drop-down {
    subcontrol-origin: border;
    subcontrol-position: top right;
    width: 30px;
    margin: 0;
    padding: 0;
    border-left: 1px solid #d1d5db;
    border-top-right-radius: 6px;
    border-bottom-right-radius: 6px;
    background: #f9fafb;
}

QComboBox::drop-down:hover {
    background: #f3f4f6;
}

QComboBox::drop-down:pressed {
    background: #e5e7eb;
}

QComboBox::down-arrow {
    image: url(__ARROW_DOWN__);
    width: 10px;
    height: 10px;
}

/* SpinBox: use one fixed right-side strip and split it exactly in half. */
QSpinBox::up-button, QSpinBox::down-button {
    subcontrol-origin: border;
    width: 30px;
    margin: 0;
    padding: 0;
    background: #f9fafb;
    border-left: 1px solid #d1d5db;
}

QSpinBox::up-button {
    subcontrol-position: top right;
    height: 16px;
    border-top-right-radius: 6px;
    border-bottom: 1px solid #d1d5db;
}

QSpinBox::down-button {
    subcontrol-position: bottom right;
    height: 16px;
    border-bottom-right-radius: 6px;
}

QSpinBox::up-button:hover, QSpinBox::down-button:hover {
    background: #f3f4f6;
}

QSpinBox::up-button:pressed, QSpinBox::down-button:pressed {
    background: #e5e7eb;
}

QSpinBox::up-arrow {
    image: url(__ARROW_UP__);
    width: 10px;
    height: 10px;
}

QSpinBox::down-arrow {
    image: url(__ARROW_DOWN__);
    width: 10px;
    height: 10px;
}

/* All buttons use the same visual height and therefore the same click target. */
QPushButton, QToolButton {
    background: white;
    border: 1px solid #cfd5dc;
    border-radius: 6px;
    min-height: 32px;
    padding: 0 11px;
}

QToolButton {
    min-width: 42px;
}

QPushButton:hover, QToolButton:hover {
    background: #f3f4f6;
}

QPushButton:disabled, QToolButton:disabled {
    color: #9ca3af;
    background: #f3f4f6;
}


#CollapsibleSectionButton {
    text-align: left;
    font-weight: 600;
    padding: 0 10px;
    min-height: 34px;
}

#CollapsibleSectionButton:hover {
    background: #f3f4f6;
}

#PrimaryButton {
    color: white;
    background: #2563eb;
    border: 1px solid #1d4ed8;
    font-weight: 700;
}

#PrimaryButton:hover {
    background: #1d4ed8;
}

#StatCard {
    background: white;
    border: 1px solid #dfe3e8;
    border-radius: 8px;
}

#StatValue {
    font-size: 18pt;
    font-weight: 700;
}

#StatLabel {
    color: #6b7280;
}

QProgressBar {
    border: 1px solid #d1d5db;
    border-radius: 6px;
    background: white;
    min-height: 20px;
    text-align: center;
}

QProgressBar::chunk {
    background: #2563eb;
    border-radius: 5px;
}

QHeaderView::section {
    background: #f3f4f6;
    border: none;
    border-bottom: 1px solid #d1d5db;
    padding: 7px;
    font-weight: 600;
}
#SampleButton {
    padding: 5px 7px;
    min-height: 28px;
    font-weight: 600;
}

#SampleButton:hover {
    background: #eef2ff;
    border-color: #93a5f8;
}



#SettingsScrollArea {
    background: transparent;
    border: none;
}

#SettingsScrollArea > QWidget > QWidget {
    background: transparent;
}


#ProfileToggleButton {
    text-align: left;
    font-weight: 700;
    color: #374151;
    background: #f9fafb;
    border: 1px solid #d1d5db;
    padding-left: 10px;
}

#ProfileToggleButton:hover {
    background: #f3f6fb;
    border-color: #9ca3af;
}

#ProfileToggleButton:checked {
    background: #eef4ff;
    border-color: #93b4f4;
}

#ProfileParticipantsPanel {
    background: transparent;
}

#ChromeParticipantHeader {
    background: transparent;
}

#ChromeParticipantTitle {
    font-weight: 700;
    color: #374151;
    background: transparent;
}

#ProfileHint {
    color: #6b7280;
    font-size: 9pt;
    background: transparent;
}

#ProfileParticipantList {
    background: white;
    border: 1px solid #d1d5db;
    border-radius: 6px;
    padding: 3px;
    outline: none;
}

#ProfileParticipantList::item {
    min-height: 29px;
    padding: 3px 7px;
    margin: 1px 0;
    border-radius: 4px;
}

#ProfileParticipantList::item:hover {
    background: #f3f6fb;
}

#ProfileParticipantList::item:selected {
    background: #eaf2ff;
    color: #1f2937;
}

#ProfileParticipantList::indicator {
    width: 16px;
    height: 16px;
}

#CompactButton {
    min-height: 30px;
    max-height: 30px;
    padding: 0 12px;
}

"""
