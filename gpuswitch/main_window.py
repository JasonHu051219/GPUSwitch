import json
import os

from PySide6.QtCore import QEvent, QSettings, Qt, QTimer
from PySide6.QtGui import QAction, QActionGroup, QIcon, QKeySequence, QPainter, QPalette
from PySide6.QtNetwork import QLocalServer
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMenuBar,
    QMessageBox,
    QPushButton,
    QStyle,
    QSystemTrayIcon,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from .config import (
    APPLICATION_NAME,
    APP_VERSION,
    DEFAULT_COOLDOWN_SECONDS,
    GITHUB_URL,
    GPU_LABELS,
    ISSUES_URL,
    MAX_COOLDOWN_SECONDS,
    MIN_COOLDOWN_SECONDS,
    MONITOR_POLL_INTERVAL,
    ORGANIZATION_NAME,
    RELEASES_URL,
    TABLE_COMPACT_ROW_HEIGHT,
    TABLE_ROW_HEIGHT,
)
from .dialogs import AboutDialog, AskDialog, PathEditorDialog, SettingsDialog
from .monitor import ProcessMonitor
from .registry import GpuPreferences
from .table import (
    CheckBoxDelegate,
    DeleteButtonDelegate,
    GpuPreferenceDelegate,
    TableWidget,
    TextDelegate,
)
from .theme import apply_theme
from .utils import check_state_value, get_resource_path, open_url, setting_bool, setting_int


class BaseColorMenuBar(QMenuBar):
    """Menu bar tinted with the table background and a subtle separator."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.color_source = None
        self.setAutoFillBackground(True)

    def set_color_source(self, widget):
        if self.color_source is not None:
            self.color_source.removeEventFilter(self)
        self.color_source = widget
        if widget is not None:
            widget.installEventFilter(self)
        self._sync_palette()
        self.update()

    def _base_color(self):
        source = self.color_source or self
        return source.palette().base().color()

    def _line_color(self):
        base = self._base_color()
        if base.lightness() < 128:
            return base.lighter(130)
        return base.darker(112)

    def _sync_palette(self):
        base = self._base_color()
        palette = self.palette()
        palette.setColor(QPalette.Window, base)
        palette.setColor(QPalette.Base, base)
        palette.setColor(QPalette.Button, base)
        self.setPalette(palette)

    def eventFilter(self, obj, event):
        if obj is self.color_source and event.type() == QEvent.PaletteChange:
            self._sync_palette()
            self.update()
        return super().eventFilter(obj, event)

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        painter.fillRect(0, self.height() - 1, self.width(), 1, self._line_color())

    def changeEvent(self, event):
        if event.type() == QEvent.PaletteChange:
            self.update()
        super().changeEvent(event)


class GPUSwitch(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('GPUSwitch')
        self.setMinimumSize(1000, 650)
        self.resize(1180, 700)

        self.registry = GpuPreferences()
        self.ask_list = set()
        self.pending_changes = set()
        self.really_quit = False
        self.server_name = 'GPUSwitchSingleton'
        self.activation_server = None
        self.active_dialog = None
        self.is_loading = False

        self.settings = QSettings(ORGANIZATION_NAME, APPLICATION_NAME)
        self.settings.remove('appearance/accent')
        width = max(self.minimumWidth(), setting_int(self.settings, 'window/width', 1180))
        height = max(self.minimumHeight(), setting_int(self.settings, 'window/height', 700))
        self.resize(width, height)
        self.theme_mode = self.settings.value('appearance/theme', 'system')
        if self.theme_mode not in ('system', 'light', 'dark'):
            self.theme_mode = 'system'
        self.compact_rows = setting_bool(
            self.settings,
            'appearance/compact_rows',
            False,
        )
        self.cooldown_seconds = max(
            MIN_COOLDOWN_SECONDS,
            min(
                MAX_COOLDOWN_SECONDS,
                setting_int(self.settings, 'monitor/cooldown_seconds', DEFAULT_COOLDOWN_SECONDS),
            ),
        )
        self.poll_interval = setting_int(
            self.settings,
            'monitor/poll_interval',
            int(MONITOR_POLL_INTERVAL),
        )
        if self.poll_interval not in (1, 2, 5):
            self.poll_interval = 1
        self.start_minimized = setting_bool(self.settings, 'general/start_minimized', False)

        icon_path = get_resource_path('app_icon.ico')
        self.app_icon = QIcon(icon_path)
        self.setWindowIcon(self.app_icon)

        self.monitor = ProcessMonitor(self)
        self.monitor.set_cooldown_seconds(self.cooldown_seconds)
        self.monitor.set_poll_interval(self.poll_interval)
        self.monitor.request_ask.connect(self.show_ask_dialog)

        self.setup_menu_bar()
        self.setup_ui()
        self.load_apps()
        self.init_tray()
        self.tray_icon.setIcon(self.app_icon)

        self.setup_single_instance_server()
        self.monitor.start()

    def setup_menu_bar(self):
        self.menu_bar = BaseColorMenuBar(self)
        self.setMenuBar(self.menu_bar)
        menu_bar = self.menu_bar

        self.file_menu = menu_bar.addMenu('文件(&F)')
        action_add = QAction(self.style().standardIcon(QStyle.SP_DialogOpenButton), '添加新程序...', self)
        action_add.setShortcut(QKeySequence.Open)
        action_add.triggered.connect(self.add_new_app)
        self.file_menu.addAction(action_add)
        self.file_menu.addSeparator()

        action_import = QAction(
            self.style().standardIcon(QStyle.SP_DialogOpenButton),
            '导入 GPU 偏好...',
            self,
        )
        action_import.triggered.connect(self.import_preferences)
        self.file_menu.addAction(action_import)

        action_export = QAction(
            self.style().standardIcon(QStyle.SP_DialogSaveButton),
            '导出 GPU 偏好...',
            self,
        )
        action_export.triggered.connect(self.export_preferences)
        self.file_menu.addAction(action_export)

        action_export_all = QAction(
            self.style().standardIcon(QStyle.SP_DialogSaveButton),
            '导出全部配置...',
            self,
        )
        action_export_all.triggered.connect(self.export_all_config)
        self.file_menu.addAction(action_export_all)
        self.file_menu.addSeparator()

        action_refresh = QAction(self.style().standardIcon(QStyle.SP_BrowserReload), '刷新列表', self)
        action_refresh.setShortcut(QKeySequence.Refresh)
        action_refresh.triggered.connect(self.load_apps)
        self.file_menu.addAction(action_refresh)
        self.file_menu.addSeparator()

        action_minimize = QAction('最小化到系统托盘', self)
        action_minimize.triggered.connect(self.hide)
        self.file_menu.addAction(action_minimize)
        self.file_menu.addSeparator()

        action_quit = QAction(self.style().standardIcon(QStyle.SP_DialogCloseButton), '退出', self)
        action_quit.setShortcut(QKeySequence('Ctrl+Q'))
        action_quit.triggered.connect(lambda: self.quit_app())
        self.file_menu.addAction(action_quit)

        self.edit_menu = menu_bar.addMenu('编辑(&E)')
        action_find = QAction(self.style().standardIcon(QStyle.SP_FileDialogContentsView), '搜索程序', self)
        action_find.setShortcut(QKeySequence.Find)
        action_find.triggered.connect(self.focus_search)
        self.edit_menu.addAction(action_find)

        action_clear_search = QAction('清除搜索', self)
        action_clear_search.setShortcut(QKeySequence('Ctrl+L'))
        action_clear_search.triggered.connect(self.clear_search)
        self.edit_menu.addAction(action_clear_search)
        self.edit_menu.addSeparator()

        action_change_path = QAction(
            self.style().standardIcon(QStyle.SP_DirOpenIcon),
            '修改文件路径...',
            self,
        )
        action_change_path.triggered.connect(self.show_path_editor)
        self.edit_menu.addAction(action_change_path)
        self.edit_menu.addSeparator()

        self.action_apply = QAction(self.style().standardIcon(QStyle.SP_DialogApplyButton), '应用所有更改', self)
        self.action_apply.setShortcut(QKeySequence.Save)
        self.action_apply.setEnabled(False)
        self.action_apply.triggered.connect(self.apply_all_changes)
        self.edit_menu.addAction(self.action_apply)

        self.view_menu = menu_bar.addMenu('视图(&V)')
        self.appearance_menu = self.view_menu.addMenu('外观')
        self.theme_group = QActionGroup(self)
        self.theme_group.setExclusive(True)
        self.theme_actions = {}
        for text, mode in (('跟随系统', 'system'), ('浅色', 'light'), ('深色', 'dark')):
            action = QAction(text, self)
            action.setCheckable(True)
            action.setChecked(self.theme_mode == mode)
            action.triggered.connect(lambda checked=False, m=mode: self.set_theme(m))
            self.theme_group.addAction(action)
            self.appearance_menu.addAction(action)
            self.theme_actions[mode] = action

        self.view_menu.addSeparator()
        self.action_fullscreen = QAction('全屏', self)
        self.action_fullscreen.setCheckable(True)
        self.action_fullscreen.setShortcut(QKeySequence('F11'))
        self.action_fullscreen.triggered.connect(self.toggle_fullscreen)
        self.view_menu.addAction(self.action_fullscreen)

        self.action_settings = QAction('设置(&S)', self)
        self.action_settings.setShortcut(QKeySequence('Ctrl+,'))
        self.action_settings.triggered.connect(self.show_settings)
        menu_bar.addAction(self.action_settings)

        self.help_menu = menu_bar.addMenu('帮助(&H)')
        action_github = QAction('前往 GitHub 仓库', self)
        action_github.triggered.connect(self.open_github)
        self.help_menu.addAction(action_github)

        action_releases = QAction('查看最新版本', self)
        action_releases.triggered.connect(self.open_releases)
        self.help_menu.addAction(action_releases)

        action_issues = QAction('问题反馈', self)
        action_issues.triggered.connect(self.open_issues)
        self.help_menu.addAction(action_issues)
        self.help_menu.addSeparator()

        action_about = QAction(self.style().standardIcon(QStyle.SP_MessageBoxInformation), '关于 GPUSwitch', self)
        action_about.triggered.connect(self.show_about)
        self.help_menu.addAction(action_about)

    def setup_ui(self):
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QVBoxLayout(self.central_widget)
        self.main_layout.setContentsMargins(20, 20, 20, 20)
        self.main_layout.setSpacing(15)

        top_bar = QHBoxLayout()
        self.btn_add = QPushButton('添加新程序')
        self.btn_add.clicked.connect(self.add_new_app)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText('搜索程序名称或路径...')
        self.search_input.setFixedWidth(300)
        self.search_input.textChanged.connect(self.filter_table)

        self.btn_refresh = QPushButton('刷新列表')
        self.btn_refresh.clicked.connect(self.load_apps)

        top_bar.addWidget(self.btn_add)
        top_bar.addWidget(self.search_input)
        top_bar.addStretch()
        top_bar.addWidget(self.btn_refresh)
        self.main_layout.addLayout(top_bar)

        self.table = TableWidget()
        self.menu_bar.set_color_source(self.table)
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels(['程序名称', '文件完整路径', '显卡偏好设置', '运行时询问', '删除程序'])
        self.table.setSortingEnabled(True)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setWordWrap(False)
        self.table.setTextElideMode(Qt.ElideRight)
        self.table.verticalHeader().setDefaultSectionSize(self.row_height())

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        self.table.setColumnWidth(0, 180)
        self.table.setColumnWidth(2, 160)
        self.table.setColumnWidth(3, 100)
        self.table.setColumnWidth(4, 100)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        header.setStretchLastSection(False)

        self.text_delegate = TextDelegate(self.table)
        self.gpu_delegate = GpuPreferenceDelegate(self.table)
        self.check_delegate = CheckBoxDelegate(self.table)
        self.delete_delegate = DeleteButtonDelegate(self.table)
        self.table.setItemDelegateForColumn(0, self.text_delegate)
        self.table.setItemDelegateForColumn(1, self.text_delegate)
        self.table.setItemDelegateForColumn(2, self.gpu_delegate)
        self.table.setItemDelegateForColumn(3, self.check_delegate)
        self.table.setItemDelegateForColumn(4, self.delete_delegate)
        self.delete_delegate.delete_requested.connect(self.on_delete_requested)
        self.table.itemChanged.connect(self.on_table_item_changed)
        self.table.clicked.connect(self.on_table_clicked)
        self.main_layout.addWidget(self.table)

        bottom_bar = QHBoxLayout()
        self.status_label = QLabel('列表已更新')
        self.status_label.setStyleSheet('color: #31C950;')

        self.btn_apply = QPushButton('应用所有更改')
        self.btn_apply.setEnabled(False)
        self.btn_apply.clicked.connect(self.apply_all_changes)

        bottom_bar.addWidget(self.status_label)
        bottom_bar.addStretch()
        bottom_bar.addWidget(self.btn_apply)
        self.main_layout.addLayout(bottom_bar)

    def init_tray(self):
        self.tray_icon = QSystemTrayIcon(self)
        self.tray_icon.setToolTip('GPUSwitch')

        tray_menu = QMenu()
        show_action = QAction('显示主界面', self)
        show_action.triggered.connect(self.show_and_activate)
        settings_action = QAction('设置...', self)
        settings_action.triggered.connect(self.show_settings)
        about_action = QAction('关于 GPUSwitch', self)
        about_action.triggered.connect(self.show_about)
        quit_action = QAction('彻底退出', self)
        quit_action.triggered.connect(lambda: self.quit_app())

        tray_menu.addAction(show_action)
        tray_menu.addAction(settings_action)
        tray_menu.addAction(about_action)
        tray_menu.addSeparator()
        tray_menu.addAction(quit_action)

        self.tray_icon.setContextMenu(tray_menu)
        self.tray_icon.activated.connect(self.on_tray_icon_activated)
        self.tray_icon.show()

    def load_apps(self):
        self.is_loading = True
        self.table.setSortingEnabled(False)
        self.table.setRowCount(0)
        self.ask_list.clear()
        self.pending_changes.clear()
        self.btn_apply.setEnabled(False)
        self.action_apply.setEnabled(False)

        for entry in self.registry.list_entries():
            if entry.ask:
                self.ask_list.add(entry.path.lower())
            self.add_row(entry)

        self.monitor.set_watch_list(self.ask_list)
        self.status_label.setText('列表已更新')
        self.status_label.setStyleSheet('color: #31C950;')
        self.table.setSortingEnabled(True)
        self.is_loading = False
        self.filter_table()

    def add_row(self, entry):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setRowHeight(row, self.row_height())

        name_item = QTableWidgetItem(os.path.basename(entry.path))
        name_item.setFlags(name_item.flags() & ~Qt.ItemIsEditable)
        name_item.setToolTip(entry.path)
        self.table.setItem(row, 0, name_item)

        path_item = QTableWidgetItem(entry.path)
        path_item.setFlags(path_item.flags() & ~Qt.ItemIsEditable)
        path_item.setToolTip(entry.path)
        self.table.setItem(row, 1, path_item)

        gpu_item = QTableWidgetItem(GPU_LABELS[entry.gpu_index])
        gpu_item.setData(Qt.UserRole, entry.gpu_index)
        gpu_item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
        self.table.setItem(row, 2, gpu_item)

        ask_item = QTableWidgetItem()
        ask_item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        ask_item.setCheckState(Qt.Checked if entry.ask else Qt.Unchecked)
        self.table.setItem(row, 3, ask_item)

        delete_item = QTableWidgetItem()
        delete_item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.table.setItem(row, 4, delete_item)

    def on_table_clicked(self, index):
        if index.column() == 2:
            self.table.edit(index)
            QTimer.singleShot(0, self.gpu_delegate.open_popup)

    def on_delete_requested(self, row):
        path_item = self.table.item(row, 1)
        if path_item is not None:
            self.delete_app_confirm(path_item.text())

    def on_table_item_changed(self, item):
        if self.is_loading:
            return
        if item.column() in (2, 3):
            path_item = self.table.item(item.row(), 1)
            if path_item is not None:
                self.mark_as_changed(path_item.text())

    def mark_as_changed(self, path):
        self.pending_changes.add(path)
        self.status_label.setText(f'提示：有 {len(self.pending_changes)} 处待修改的项')
        self.status_label.setStyleSheet('color: #e67e22; font-weight: bold;')
        self.btn_apply.setEnabled(True)
        self.action_apply.setEnabled(True)

    def apply_all_changes(self):
        if not self.pending_changes:
            QMessageBox.information(self, '提示', '当前没有待应用的更改。')
            return

        for row in range(self.table.rowCount()):
            path_item = self.table.item(row, 1)
            if path_item is None or path_item.text() not in self.pending_changes:
                continue

            gpu_item = self.table.item(row, 2)
            gpu_index = gpu_item.data(Qt.UserRole) if gpu_item is not None else 0
            if not isinstance(gpu_index, int):
                gpu_index = 0

            ask_item = self.table.item(row, 3)
            is_ask = (
                ask_item is not None
                and check_state_value(ask_item.checkState()) == Qt.CheckState.Checked.value
            )
            self.registry.set_preference(path_item.text(), gpu_index, is_ask)

        QMessageBox.information(self, '成功', '所有更改已成功应用。')
        self.load_apps()

    def filter_table(self):
        text = self.search_input.text().lower()
        for row in range(self.table.rowCount()):
            name_item = self.table.item(row, 0)
            path_item = self.table.item(row, 1)
            name = name_item.text().lower() if name_item is not None else ''
            path = path_item.text().lower() if path_item is not None else ''
            self.table.setRowHidden(row, text not in name and text not in path)

    def add_new_app(self):
        file_path, _ = QFileDialog.getOpenFileName(self, '选择程序', '', 'EXE (*.exe)')
        if not file_path:
            return

        path = file_path.replace('/', '\\')
        gpu_index = setting_int(self.settings, 'defaults/gpu_index', 0)
        if gpu_index not in (0, 1, 2):
            gpu_index = 0
        ask = setting_bool(self.settings, 'defaults/ask', False)
        self.registry.set_preference(path, gpu_index, ask)
        self.load_apps()

    def export_preferences(self):
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            '导出 GPU 偏好',
            'GPUSwitch-GPU-Preferences.json',
            'JSON (*.json)',
        )
        if not file_path:
            return

        if not file_path.lower().endswith('.json'):
            file_path += '.json'

        entries = [
            {
                'path': entry.path,
                'gpu_index': entry.gpu_index,
                'ask': entry.ask,
            }
            for entry in self.registry.list_entries()
        ]
        try:
            with open(file_path, 'w', encoding='utf-8') as handle:
                json.dump({'entries': entries}, handle, ensure_ascii=False, indent=2)
        except OSError as exc:
            QMessageBox.warning(self, '导出失败', f'无法写入文件: {exc}')
            return

        QMessageBox.information(
            self,
            '导出成功',
            f'已导出 {len(entries)} 项 GPU 偏好。',
        )

    def export_all_config(self):
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            '导出全部配置',
            'GPUSwitch-All-Config.json',
            'JSON (*.json)',
        )
        if not file_path:
            return

        if not file_path.lower().endswith('.json'):
            file_path += '.json'

        settings_data = {}
        for key in self.settings.allKeys():
            value = self.settings.value(key)
            if isinstance(value, (bool, int, float, str)) or value is None:
                settings_data[key] = value
            else:
                settings_data[key] = str(value)

        gpu_entries = [
            {
                'path': entry.path,
                'gpu_index': entry.gpu_index,
                'ask': entry.ask,
            }
            for entry in self.registry.list_entries()
        ]
        data = {
            'app_version': APP_VERSION,
            'autostart': self.is_autostart_enabled(),
            'settings': settings_data,
            'gpu_preferences': gpu_entries,
        }

        try:
            with open(file_path, 'w', encoding='utf-8') as handle:
                json.dump(data, handle, ensure_ascii=False, indent=2)
        except OSError as exc:
            QMessageBox.warning(self, '导出失败', f'无法写入文件: {exc}')
            return

        QMessageBox.information(
            self,
            '导出成功',
            f'已导出 {len(settings_data)} 项设置和 {len(gpu_entries)} 项 GPU 偏好。',
        )

    def import_preferences(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            '导入 GPU 偏好',
            '',
            'JSON (*.json)',
        )
        if not file_path:
            return

        try:
            with open(file_path, 'r', encoding='utf-8') as handle:
                data = json.load(handle)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, '导入失败', f'无法读取文件: {exc}')
            return

        raw_entries = data.get('entries', []) if isinstance(data, dict) else data
        if not isinstance(raw_entries, list):
            QMessageBox.warning(self, '导入失败', '文件格式不正确。')
            return

        entries = {}
        for item in raw_entries:
            if not isinstance(item, dict):
                continue
            path = item.get('path')
            gpu_index = item.get('gpu_index', 0)
            ask = item.get('ask', False)
            if not isinstance(path, str) or not path.strip():
                continue
            if isinstance(gpu_index, bool) or not isinstance(gpu_index, int):
                continue
            if gpu_index not in (0, 1, 2):
                continue
            if isinstance(ask, str):
                ask = ask.strip().lower() in ('1', 'true', 'yes', 'on')
            else:
                ask = bool(ask)
            path = path.strip().replace('/', '\\')
            entries[path.lower()] = (path, gpu_index, ask)

        if not entries:
            QMessageBox.warning(self, '导入失败', '文件中没有有效的 GPU 偏好项。')
            return

        reply = QMessageBox.question(
            self,
            '确认导入',
            f'将导入 {len(entries)} 项 GPU 偏好，同路径项会被覆盖。\n是否继续？',
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if reply != QMessageBox.Yes:
            return

        try:
            for path, gpu_index, ask in entries.values():
                self.registry.set_preference(path, gpu_index, ask)
        except OSError as exc:
            QMessageBox.warning(self, '导入失败', f'写入注册表时出错: {exc}')
            return

        self.load_apps()
        QMessageBox.information(self, '导入成功', f'已导入 {len(entries)} 项 GPU 偏好。')

    def delete_app_confirm(self, path):
        reply = QMessageBox.question(
            self,
            '确认删除',
            f'确定要从列表中移除该程序吗？\n{os.path.basename(path)}',
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if reply != QMessageBox.Yes:
            return

        try:
            self.registry.delete(path)
            self.load_apps()
            QMessageBox.information(self, '成功', '已成功移除该项。')
        except Exception as exc:
            QMessageBox.warning(self, '错误', f'删除失败: {exc}')

    def show_ask_dialog(self, exe_path, pid):
        if self.active_dialog is not None and self.active_dialog.isVisible():
            self.active_dialog.close()

        dialog = AskDialog(exe_path, pid, self.registry, self.on_process_restarted)
        dialog.setWindowIcon(self.app_icon)
        dialog.destroyed.connect(lambda *_, d=dialog: self.on_ask_dialog_destroyed(d))
        self.active_dialog = dialog
        dialog.show()
        dialog.raise_()
        dialog.activateWindow()

    def on_ask_dialog_destroyed(self, dialog):
        if self.active_dialog is dialog:
            self.active_dialog = None

    def on_process_restarted(self, exe_path):
        self.monitor.suppress(exe_path)

    def is_autostart_enabled(self):
        return self.registry.is_autostart_enabled()

    def toggle_autostart(self, state):
        enabled = check_state_value(state) != 0
        try:
            self.registry.set_autostart(enabled)
            return True
        except Exception as exc:
            QMessageBox.warning(self, '权限错误', f'设置自启动失败: {exc}')
            return False

    def set_theme(self, mode):
        if mode not in ('system', 'light', 'dark'):
            return
        self.theme_mode = mode
        self.settings.setValue('appearance/theme', mode)
        apply_theme(QApplication.instance(), mode)
        action = self.theme_actions.get(mode)
        if action is not None and not action.isChecked():
            action.setChecked(True)

    def set_cooldown_seconds(self, seconds):
        self.cooldown_seconds = max(
            MIN_COOLDOWN_SECONDS,
            min(MAX_COOLDOWN_SECONDS, int(seconds)),
        )
        self.settings.setValue('monitor/cooldown_seconds', self.cooldown_seconds)
        self.monitor.set_cooldown_seconds(self.cooldown_seconds)

    def set_poll_interval(self, seconds):
        seconds = int(seconds)
        if seconds not in (1, 2, 5):
            seconds = 1
        self.poll_interval = seconds
        self.settings.setValue('monitor/poll_interval', seconds)
        self.monitor.set_poll_interval(seconds)

    def row_height(self):
        return TABLE_COMPACT_ROW_HEIGHT if self.compact_rows else TABLE_ROW_HEIGHT

    def set_compact_rows(self, enabled):
        self.compact_rows = bool(enabled)
        self.settings.setValue('appearance/compact_rows', self.compact_rows)
        height = self.row_height()
        self.table.verticalHeader().setDefaultSectionSize(height)
        for row in range(self.table.rowCount()):
            self.table.setRowHeight(row, height)

    def show_settings(self):
        SettingsDialog(self).exec()

    def show_path_editor(self):
        if self.pending_changes:
            QMessageBox.information(
                self,
                '提示',
                '当前有未应用的更改，请先应用更改后再修改文件路径。',
            )
            return
        dialog = PathEditorDialog(self)
        if dialog.exec() and dialog.path_changed:
            self.load_apps()

    def show_about(self):
        AboutDialog(self).exec()

    def open_github(self):
        open_url(self, GITHUB_URL)

    def open_releases(self):
        open_url(self, RELEASES_URL)

    def open_issues(self):
        open_url(self, ISSUES_URL)

    def focus_search(self):
        self.search_input.setFocus()
        self.search_input.selectAll()

    def clear_search(self):
        self.search_input.clear()

    def toggle_fullscreen(self, checked):
        if checked:
            self.showFullScreen()
        else:
            self.showNormal()

    def setup_single_instance_server(self):
        QLocalServer.removeServer(self.server_name)
        self.activation_server = QLocalServer(self)
        self.activation_server.newConnection.connect(self.handle_activation_connection)
        if not self.activation_server.listen(self.server_name):
            self.activation_server = None

    def handle_activation_connection(self):
        if not self.activation_server:
            return

        while self.activation_server.hasPendingConnections():
            socket = self.activation_server.nextPendingConnection()
            socket.readyRead.connect(lambda s=socket: self.handle_activation_socket(s))
            socket.disconnected.connect(socket.deleteLater)

    def handle_activation_socket(self, socket):
        try:
            socket.readAll()
        except Exception:
            pass
        self.show_and_activate()
        socket.disconnectFromServer()

    def show_and_activate(self):
        self.show()
        self.showNormal()
        if self.isMinimized():
            self.setWindowState(self.windowState() & ~Qt.WindowMinimized)
        self.activateWindow()
        self.raise_()

    def on_tray_icon_activated(self, reason):
        if reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            if self.isVisible():
                self.hide()
            else:
                self.show_and_activate()

    def save_window_size(self):
        size = self.normalGeometry().size()
        if size.isValid():
            self.settings.setValue('window/width', size.width())
            self.settings.setValue('window/height', size.height())

    def closeEvent(self, event):
        self.save_window_size()
        if self.really_quit:
            event.accept()
            return

        if setting_bool(self.settings, 'general/close_to_tray', True):
            event.ignore()
            self.hide()
            return

        msg_box = QMessageBox(self)
        msg_box.setWindowTitle('退出确认')
        msg_box.setText('您点击了关闭按钮，请选择操作：')
        btn_tray = msg_box.addButton('最小化到托盘', QMessageBox.AcceptRole)
        msg_box.addButton('完全退出程序', QMessageBox.DestructiveRole)
        msg_box.setDefaultButton(btn_tray)
        msg_box.exec()

        if msg_box.clickedButton() == btn_tray:
            self.settings.setValue('general/close_to_tray', True)
            event.ignore()
            self.hide()
        else:
            self.quit_app(ask=False)
            event.accept()

    def quit_app(self, ask=True):
        if ask:
            reply = QMessageBox.question(
                self,
                '确认退出',
                '退出后将停止所有进程监听，确定吗？',
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if reply != QMessageBox.Yes:
                return

        self.really_quit = True
        self.save_window_size()
        self.monitor.stop()
        if self.active_dialog is not None:
            self.active_dialog.close()
            self.active_dialog = None
        if self.activation_server is not None:
            self.activation_server.close()
            QLocalServer.removeServer(self.server_name)
        self.tray_icon.hide()
        QApplication.quit()
