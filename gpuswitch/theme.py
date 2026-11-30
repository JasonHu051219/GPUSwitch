from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QColor

from .config import APPLICATION_NAME, ORGANIZATION_NAME


def accent_color(palette):
    """Return the system accent color from the palette."""
    return palette.highlight().color()


def contrasting_text(color):
    """Black or white text that stays readable on the given accent color."""
    return QColor('#ffffff') if color.lightness() < 160 else QColor('#000000')


def _use_modern_style(app):
    """Upgrade the legacy Windows 10 default style so dark mode works.

    Windows 10 still defaults to ``windowsvista``, which always draws a light
    palette.  The ``windows11`` style supports Windows 10 as of Qt 6.8.1 and
    is the native default on Windows 11.  An explicitly chosen style (for
    example ``-style fusion``) is left alone.
    """
    try:
        from PySide6.QtWidgets import QStyleFactory

        if app.style().name() == 'windowsvista' and 'windows11' in QStyleFactory.keys():
            app.setStyle('windows11')
    except Exception:
        pass


def apply_theme(app, mode=None):
    """Select the native light or dark appearance.

    The application deliberately keeps the platform style untouched (the
    ``windows11`` style on Windows 11), so widgets, menus, scroll bars and
    dialogs look exactly like the native ones.  ``QStyleHints.colorScheme``
    is the only knob used here: Qt then switches its built-in palette and,
    on Windows 11, the title bars as well.
    """
    if app is None:
        return
    if mode is None:
        mode = QSettings(ORGANIZATION_NAME, APPLICATION_NAME).value('appearance/theme', 'system')
    if mode not in ('system', 'light', 'dark'):
        mode = 'system'

    _use_modern_style(app)

    scheme = {
        'light': Qt.ColorScheme.Light,
        'dark': Qt.ColorScheme.Dark,
    }.get(mode, Qt.ColorScheme.Unknown)

    try:
        app.styleHints().setColorScheme(scheme)
    except Exception:
        pass

    # Drop any stylesheet left over from an earlier custom skin.
    app.setStyleSheet('')
