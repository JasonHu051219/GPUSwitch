import sys

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QGuiApplication
from PySide6.QtNetwork import QLocalSocket
from PySide6.QtWidgets import QApplication

from .config import APPLICATION_NAME, APP_VERSION, ORGANIZATION_NAME
from .main_window import GPUSwitch
from .theme import apply_theme


def create_application():
    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
    )
    app = QApplication(sys.argv)
    app.setOrganizationName(ORGANIZATION_NAME)
    app.setApplicationName(APPLICATION_NAME)
    app.setApplicationDisplayName(APPLICATION_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setQuitOnLastWindowClosed(False)

    # Use the system UI font family.  Setting a multi-family fallback list on
    # the application font makes Qt build large per-widget font fallback caches,
    # so only the point size and hinting are adjusted here.
    font = app.font()
    font.setPointSizeF(10.0)
    font.setHintingPreference(QFont.HintingPreference.PreferFullHinting)
    app.setFont(font)

    apply_theme(app)
    try:
        app.styleHints().colorSchemeChanged.connect(lambda *_: apply_theme(app))
    except Exception:
        pass
    return app


def notify_existing_instance(server_name='GPUSwitchSingleton'):
    socket = QLocalSocket()
    socket.connectToServer(server_name)
    if not socket.waitForConnected(300):
        return False

    socket.write(b'show')
    socket.flush()
    socket.waitForBytesWritten(300)
    socket.disconnectFromServer()
    return True


def main():
    app = create_application()
    if notify_existing_instance():
        return 0

    window = GPUSwitch()
    if '--minimized' in sys.argv or window.start_minimized:
        window.hide()
    else:
        window.show()

    return app.exec()
