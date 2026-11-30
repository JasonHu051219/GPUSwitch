from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QColor, QPalette

from .config import APPLICATION_NAME, ORGANIZATION_NAME

LIGHT_STYLESHEET = '''
QTableWidget::item:hover, QTableView::item:hover {
    background-color: #0078d4;
    color: #ffffff;
}
'''

DARK_STYLESHEET = '''
QWidget {
    background-color: #202124;
    color: #e8eaed;
    selection-background-color: #3b6ea5;
    selection-color: #ffffff;
}
QMainWindow, QDialog, QMessageBox, QMenu, QMenuBar, QToolTip {
    background-color: #202124;
    color: #e8eaed;
}
QMenuBar {
    border-bottom: 1px solid #3c4043;
    padding: 2px;
}
QMenuBar::item {
    background: transparent;
    padding: 6px 10px;
    border-radius: 4px;
}
QMenuBar::item:selected {
    background-color: #3c4043;
}
QMenuBar::item:pressed {
    background-color: #4a4d50;
}
QMenu {
    background-color: #26282b;
    border: 1px solid #3c4043;
    padding: 6px;
}
QMenu::item {
    padding: 6px 28px 6px 22px;
    border-radius: 4px;
    background: transparent;
}
QMenu::item:selected {
    background-color: #3c4043;
}
QMenu::item:disabled {
    color: #7f8286;
}
QMenu::separator {
    height: 1px;
    background-color: #3c4043;
    margin: 5px 8px;
}
QTableWidget, QTableView {
    background-color: #26282b;
    alternate-background-color: #2b2d30;
    gridline-color: #3c4043;
    border: 1px solid #3c4043;
    border-radius: 6px;
}
QTableWidget::item, QTableView::item {
    padding: 4px;
}
QTableWidget::item:selected, QTableView::item:selected {
    background-color: #3b6ea5;
}
QTableWidget::item:hover, QTableView::item:hover {
    background-color: #ffffff;
    color: #202124;
}
QHeaderView::section {
    background-color: #2d2f31;
    color: #e8eaed;
    border: none;
    border-right: 1px solid #3c4043;
    border-bottom: 1px solid #3c4043;
    padding: 6px;
}
QTableCornerButton::section {
    background-color: #2d2f31;
    border: none;
}
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    background-color: #2d2f31;
    color: #e8eaed;
    border: 1px solid #4a4d50;
    border-radius: 5px;
    padding: 5px 8px;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus {
    border-color: #5b9bd5;
}
QComboBox QAbstractItemView {
    background-color: #2d2f31;
    color: #e8eaed;
    border: 1px solid #4a4d50;
    selection-background-color: #3b6ea5;
}
QPushButton {
    background-color: #2d2f31;
    color: #e8eaed;
    border: 1px solid #4a4d50;
    border-radius: 5px;
    padding: 6px 14px;
}
QPushButton:hover {
    background-color: #3c4043;
}
QPushButton:pressed {
    background-color: #1f2022;
}
QPushButton:disabled {
    color: #777b80;
    background-color: #26282b;
    border-color: #3c4043;
}
QPushButton:default {
    border-color: #5b9bd5;
}
QCheckBox {
    background: transparent;
    color: #e8eaed;
    spacing: 8px;
}
QCheckBox:disabled {
    color: #777b80;
}
QCheckBox::indicator {
    width: 16px;
    height: 16px;
    border: 1px solid #5f6368;
    border-radius: 3px;
    background-color: #2d2f31;
}
QCheckBox::indicator:checked {
    background-color: #5b9bd5;
    border-color: #5b9bd5;
}
QGroupBox {
    border: 1px solid #3c4043;
    border-radius: 8px;
    margin-top: 12px;
    padding-top: 12px;
    font-weight: bold;
}
QGroupBox::title {
    subcontrol-origin: margin;
    left: 12px;
    padding: 0 4px;
    color: #e8eaed;
}
QListWidget {
    background-color: #26282b;
    border: 1px solid #3c4043;
    border-radius: 8px;
    padding: 4px;
}
QListWidget::item {
    padding: 9px 12px;
    border-radius: 5px;
}
QListWidget::item:selected {
    background-color: #3b6ea5;
}
QScrollBar:vertical {
    background-color: #202124;
    width: 12px;
    margin: 0;
}
QScrollBar::handle:vertical {
    background-color: #4a4d50;
    min-height: 24px;
    border-radius: 6px;
}
QScrollBar::handle:vertical:hover {
    background-color: #5f6368;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
QScrollBar:horizontal {
    background-color: #202124;
    height: 12px;
    margin: 0;
}
QScrollBar::handle:horizontal {
    background-color: #4a4d50;
    min-width: 24px;
    border-radius: 6px;
}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
    width: 0;
}
QToolTip {
    background-color: #2d2f31;
    color: #e8eaed;
    border: 1px solid #4a4d50;
    padding: 4px;
}
'''


def build_dark_palette():
    palette = QPalette()
    colors = {
        QPalette.Window: '#202124',
        QPalette.WindowText: '#e8eaed',
        QPalette.Base: '#26282b',
        QPalette.AlternateBase: '#2b2d30',
        QPalette.ToolTipBase: '#2d2f31',
        QPalette.ToolTipText: '#e8eaed',
        QPalette.Text: '#e8eaed',
        QPalette.Button: '#2d2f31',
        QPalette.ButtonText: '#e8eaed',
        QPalette.BrightText: '#ff6b6b',
        QPalette.Link: '#5b9bd5',
        QPalette.Highlight: '#3b6ea5',
        QPalette.HighlightedText: '#ffffff',
        QPalette.PlaceholderText: '#9aa0a6',
    }
    for role, color in colors.items():
        palette.setColor(role, QColor(color))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        palette.setColor(QPalette.Disabled, role, QColor('#7f8286'))
    return palette


def apply_theme(app, mode=None):
    if app is None:
        return
    if mode is None:
        mode = QSettings(ORGANIZATION_NAME, APPLICATION_NAME).value('appearance/theme', 'system')
    if mode not in ('system', 'light', 'dark'):
        mode = 'system'

    hints = app.styleHints()
    try:
        if mode == 'dark':
            hints.setColorScheme(Qt.ColorScheme.Dark)
            dark = True
        elif mode == 'light':
            hints.setColorScheme(Qt.ColorScheme.Light)
            dark = False
        else:
            hints.setColorScheme(Qt.ColorScheme.Unknown)
            dark = hints.colorScheme() == Qt.ColorScheme.Dark
    except Exception:
        dark = mode == 'dark'

    if dark:
        app.setPalette(build_dark_palette())
        app.setStyleSheet(DARK_STYLESHEET)
    else:
        app.setPalette(QPalette())
        app.setStyleSheet(LIGHT_STYLESHEET)
    app.setProperty('gpusDarkTheme', dark)
