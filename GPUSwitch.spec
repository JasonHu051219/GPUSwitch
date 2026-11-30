# -*- mode: python ; coding: utf-8 -*-
#
# Minimal onedir build for GPUSwitch.
# - onedir (not onefile): dependencies live in the separate _internal folder
# - optimize=2 removes docstrings/asserts from bytecode
# - unused Qt / pywin32 binaries and plugins are filtered out
# - UPX is enabled (pass --upx-dir to PyInstaller)

a = Analysis(
    ['GPUSwitch.py'],
    pathex=[],
    binaries=[],
    datas=[('app_icon.ico', '.')],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # --- unused third-party packages ---
        'tkinter', 'numpy', 'matplotlib', 'scipy', 'pandas', 'PIL',
        'IPython', 'pytest', 'jupyter',
        # --- unused stdlib / build helpers ---
        'unittest', 'doctest', 'pydoc', 'pdb', 'lib2to3',
        'distutils', 'setuptools', 'pkg_resources', 'pip', 'wheel',
        # --- unused pywin32 GUI bits (wmi only needs win32com/pythoncom) ---
        'pythonwin', 'win32ui', 'win32uiole', 'win32clipboard', 'win32console',
        # --- unused PySide6 modules ---
        'PySide6.QtQml', 'PySide6.QtQuick', 'PySide6.QtQuickWidgets',
        'PySide6.QtQuickControls2', 'PySide6.QtQuick3D', 'PySide6.QtQuickTest',
        'PySide6.QtWebEngineCore', 'PySide6.QtWebEngineWidgets', 'PySide6.QtWebEngineQuick',
        'PySide6.QtWebChannel', 'PySide6.QtWebSockets', 'PySide6.QtHttpServer',
        'PySide6.QtMultimedia', 'PySide6.QtMultimediaWidgets', 'PySide6.QtSpatialAudio',
        'PySide6.Qt3DCore', 'PySide6.Qt3DRender', 'PySide6.Qt3DInput',
        'PySide6.Qt3DLogic', 'PySide6.Qt3DAnimation', 'PySide6.Qt3DExtras',
        'PySide6.QtCharts', 'PySide6.QtDataVisualization',
        'PySide6.QtGraphs', 'PySide6.QtGraphsWidgets',
        'PySide6.QtSql', 'PySide6.QtTest', 'PySide6.QtOpenGL',
        'PySide6.QtOpenGLWidgets', 'PySide6.QtPrintSupport',
        'PySide6.QtSvg', 'PySide6.QtSvgWidgets', 'PySide6.QtDBus',
        'PySide6.QtXml', 'PySide6.QtConcurrent', 'PySide6.QtHelp',
        'PySide6.QtUiTools', 'PySide6.QtDesigner', 'PySide6.QtBluetooth',
        'PySide6.QtNfc', 'PySide6.QtPositioning', 'PySide6.QtLocation',
        'PySide6.QtSerialPort', 'PySide6.QtSensors', 'PySide6.QtStateMachine',
        'PySide6.QtScxml', 'PySide6.QtTextToSpeech', 'PySide6.QtRemoteObjects',
        'PySide6.QtNetworkAuth', 'PySide6.QtPdf', 'PySide6.QtPdfWidgets',
    ],
    noarchive=False,
    optimize=2,
)

# Drop binaries/data that the app never touches. Matching is on the
# destination path inside the bundle, lower-cased.
_DROP = (
    # Qt modules not used by a Widgets app
    'qt6quick', 'qt6qml', 'qt6pdf', 'qt6svg', 'qt6opengl', 'opengl32sw',
    'qt6virtualkeyboard',
    # Qt's own translations (app ships its own Chinese strings)
    'translations',
    # Windows 10/11 already provide the Universal CRT in System32
    'ucrtbase', 'api-ms-win-',
    # pywin32 GUI/mfc runtime (not imported by wmi/win32com)
    'pythonwin', 'win32ui', 'mfc140',
    # TLS backends + OpenSSL (only QLocalSocket/QtCore are used)
    'libcrypto', 'libssl',
    'qopensslbackend', 'qcertonlybackend', 'qschannelbackend',
    # extra platform / input / network plugins
    'qdirect2d', 'qoffscreen', 'qminimal',
    'qtuiotouchplugin', 'qtvirtualkeyboardplugin', 'qnetworklistmanager',
    # image/icon format plugins: keep only qico.dll
    'qjpeg', 'qwebp', 'qtiff', 'qgif', 'qicns', 'qtga', 'qwbmp',
    'qsvg', 'qpdf',
)
a.binaries = [b for b in a.binaries if not any(x in b[0].lower() for x in _DROP)]
a.datas = [d for d in a.datas if not any(x in d[0].lower() for x in _DROP)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='GPUSwitch',
    icon='app_icon.ico',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

# These DLLs must NEVER be UPX-compressed, even with --force:
#   Qt6Gui.dll / qwindows.dll            -> platform plugin fails to initialize
#   qmodernwindowsstyle.dll              -> Win11 style lost (falls back to old style)
#   VCRUNTIME140*.dll / MSVCP140*.dll    -> app fails to start
_UPX_NEVER = [
    'Qt6Gui.dll', 'qwindows.dll', 'qmodernwindowsstyle.dll',
    'VCRUNTIME140.dll', 'VCRUNTIME140_1.dll',
    'MSVCP140.dll', 'MSVCP140_1.dll', 'MSVCP140_2.dll',
]

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=_UPX_NEVER,
    name='GPUSwitch',
)
