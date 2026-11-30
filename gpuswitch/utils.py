import os
import sys

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QMessageBox


def get_resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), relative_path)


def setting_bool(settings, key, default=False):
    value = settings.value(key, default)
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        return value.strip().lower() in ('1', 'true', 'yes', 'on')
    return bool(value)


def setting_int(settings, key, default):
    try:
        return int(settings.value(key, default))
    except (TypeError, ValueError):
        return default


def check_state_value(state):
    """Return the integer value of a Qt.CheckState or a plain int/bool."""
    return state.value if hasattr(state, 'value') else int(state)


def open_url(parent, url):
    if QDesktopServices.openUrl(QUrl(url)):
        return True
    QMessageBox.warning(parent, '无法打开链接', f'请手动在浏览器中访问：\n{url}')
    return False
