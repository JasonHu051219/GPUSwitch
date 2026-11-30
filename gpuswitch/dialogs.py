import os

import psutil
from PySide6.QtCore import Qt
from PySide6.QtGui import QIcon, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QListWidget,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QStackedWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from .config import (
    APP_VERSION,
    GITHUB_URL,
    GPU_LABELS,
    ISSUES_URL,
    TABLE_COMPACT_ROW_HEIGHT,
    TABLE_ROW_HEIGHT,
)
from .table import TableWidget, TextDelegate
from .theme import accent_color, contrasting_text
from .utils import get_resource_path, open_url, setting_bool, setting_int


class AboutDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle('关于 GPUSwitch')
        self.setFixedSize(500, 460)
        if parent is not None:
            self.setWindowIcon(parent.windowIcon())
        self.build_ui()

    def build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(30, 26, 30, 20)
        layout.setSpacing(10)

        icon = self.windowIcon()
        if icon.isNull():
            icon = QIcon(get_resource_path('app_icon.ico'))
        icon_label = QLabel()
        icon_label.setAlignment(Qt.AlignCenter)
        icon_label.setPixmap(icon.pixmap(72, 72))
        layout.addWidget(icon_label)

        title = QLabel('GPUSwitch')
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet('font-size: 26px; font-weight: 700;')
        layout.addWidget(title)

        subtitle = QLabel('Windows 显卡首选项管理工具')
        subtitle.setAlignment(Qt.AlignCenter)
        subtitle.setForegroundRole(QPalette.PlaceholderText)
        layout.addWidget(subtitle)

        version = QLabel(f'版本 {APP_VERSION}')
        version.setAlignment(Qt.AlignCenter)
        version.setForegroundRole(QPalette.PlaceholderText)
        layout.addWidget(version)

        line = QFrame()
        line.setFrameShape(QFrame.HLine)
        line.setFrameShadow(QFrame.Sunken)
        layout.addWidget(line)

        description = QLabel(
            '一个轻量级的双显卡切换工具。通过进程监听与自动重启，'
            '让受监控的程序在启动时使用你选择的 GPU，兼顾性能与续航。'
        )
        description.setWordWrap(True)
        description.setAlignment(Qt.AlignCenter)
        layout.addWidget(description)

        features = QLabel('轻量进程轮询 · 显卡偏好注册表管理 · 系统托盘常驻')
        features.setWordWrap(True)
        features.setAlignment(Qt.AlignCenter)
        features.setForegroundRole(QPalette.PlaceholderText)
        layout.addWidget(features)

        link_color = self.palette().link().color().name()
        links = QLabel(
            f'<a href="{GITHUB_URL}" style="color: {link_color}; text-decoration: none;">GitHub 仓库</a>'
            f'&nbsp;&nbsp;·&nbsp;&nbsp;'
            f'<a href="{ISSUES_URL}" style="color: {link_color}; text-decoration: none;">问题反馈</a>'
        )
        links.setOpenExternalLinks(True)
        links.setAlignment(Qt.AlignCenter)
        layout.addWidget(links)

        license_label = QLabel('本项目基于 MIT License 开源。')
        license_label.setAlignment(Qt.AlignCenter)
        license_label.setForegroundRole(QPalette.PlaceholderText)
        layout.addWidget(license_label)
        layout.addStretch()

        button_row = QHBoxLayout()
        btn_github = QPushButton('前往 GitHub')
        btn_github.clicked.connect(lambda: open_url(self, GITHUB_URL))
        btn_ok = QPushButton('确定')
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(self.accept)
        button_row.addStretch()
        button_row.addWidget(btn_github)
        button_row.addWidget(btn_ok)
        layout.addLayout(button_row)


class SettingsDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.window_ref = window
        self.settings = window.settings
        self.setWindowTitle('GPUSwitch 设置')
        self.setMinimumSize(760, 540)
        self.resize(820, 580)
        self.build_ui()

    def build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(12)

        title = QLabel('设置')
        title.setStyleSheet('font-size: 20px; font-weight: 700;')
        root.addWidget(title)

        body = QHBoxLayout()
        body.setSpacing(14)

        self.nav = QListWidget()
        self.nav.setFixedWidth(150)
        self.nav.setFocusPolicy(Qt.NoFocus)
        for text in ('常规', '外观', '进程监听'):
            self.nav.addItem(text)

        self.stack = QStackedWidget()
        self.stack.addWidget(self.build_general_page())
        self.stack.addWidget(self.build_appearance_page())
        self.stack.addWidget(self.build_monitor_page())
        self.nav.currentRowChanged.connect(self.stack.setCurrentIndex)
        self.nav.setCurrentRow(0)

        body.addWidget(self.nav)
        body.addWidget(self.stack, 1)
        root.addLayout(body, 1)

        button_row = QHBoxLayout()
        btn_reset = QPushButton('恢复默认')
        btn_reset.clicked.connect(self.reset_defaults)
        btn_close = QPushButton('关闭')
        btn_close.setDefault(True)
        btn_close.clicked.connect(self.accept)
        button_row.addWidget(btn_reset)
        button_row.addStretch()
        button_row.addWidget(btn_close)
        root.addLayout(button_row)

    @staticmethod
    def hint_label(text):
        label = QLabel(text)
        label.setWordWrap(True)
        label.setForegroundRole(QPalette.PlaceholderText)
        return label

    def build_general_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(14)

        behavior_group = QGroupBox('启动与退出')
        behavior_layout = QVBoxLayout(behavior_group)
        behavior_layout.setContentsMargins(16, 20, 16, 14)
        behavior_layout.setSpacing(10)

        self.start_minimized_check = QCheckBox('启动 GPUSwitch 时最小化到系统托盘')
        self.start_minimized_check.setChecked(self.window_ref.start_minimized)
        self.start_minimized_check.toggled.connect(self.on_start_minimized_toggled)
        behavior_layout.addWidget(self.start_minimized_check)

        self.close_to_tray_check = QCheckBox('点击关闭按钮时最小化到系统托盘')
        self.close_to_tray_check.setChecked(
            setting_bool(self.settings, 'general/close_to_tray', True)
        )
        self.close_to_tray_check.toggled.connect(self.on_close_to_tray_toggled)
        behavior_layout.addWidget(self.close_to_tray_check)

        self.autostart_check = QCheckBox('开机自动启动 GPUSwitch')
        self.autostart_check.setChecked(self.window_ref.is_autostart_enabled())
        self.autostart_check.toggled.connect(self.on_autostart_toggled)
        behavior_layout.addWidget(self.autostart_check)

        layout.addWidget(behavior_group)

        defaults_group = QGroupBox('新程序默认策略')
        defaults_layout = QVBoxLayout(defaults_group)
        defaults_layout.setContentsMargins(16, 20, 16, 14)
        defaults_layout.setSpacing(10)
        defaults_form = QFormLayout()
        defaults_form.setContentsMargins(0, 0, 0, 0)
        defaults_form.setHorizontalSpacing(20)
        defaults_form.setVerticalSpacing(12)

        self.default_gpu_combo = QComboBox()
        for index, label in enumerate(GPU_LABELS):
            self.default_gpu_combo.addItem(label, index)
        default_gpu = setting_int(self.settings, 'defaults/gpu_index', 0)
        if default_gpu not in (0, 1, 2):
            default_gpu = 0
        self.default_gpu_combo.setCurrentIndex(default_gpu)
        self.default_gpu_combo.currentIndexChanged.connect(self.on_default_gpu_changed)
        defaults_form.addRow('默认显卡偏好', self.default_gpu_combo)
        defaults_layout.addLayout(defaults_form)

        self.default_ask_check = QCheckBox('默认开启“运行前询问”')
        self.default_ask_check.setChecked(
            setting_bool(self.settings, 'defaults/ask', False)
        )
        self.default_ask_check.toggled.connect(self.on_default_ask_toggled)
        defaults_layout.addWidget(self.default_ask_check)
        layout.addWidget(defaults_group)

        update_group = QGroupBox('更新')
        update_layout = QVBoxLayout(update_group)
        update_layout.setContentsMargins(16, 20, 16, 14)
        update_layout.setSpacing(10)

        self.auto_update_check = QCheckBox('自动检查更新')
        self.auto_update_check.setChecked(
            setting_bool(self.settings, 'update/auto_check', True)
        )
        self.auto_update_check.toggled.connect(self.on_auto_update_toggled)
        update_layout.addWidget(self.auto_update_check)

        frequency = QLabel('检查频率：每月')
        frequency.setForegroundRole(QPalette.PlaceholderText)
        update_layout.addWidget(frequency)
        layout.addWidget(update_group)

        layout.addStretch()
        return page

    def build_appearance_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(14)

        appearance_group = QGroupBox('外观')
        form = QFormLayout(appearance_group)
        form.setContentsMargins(16, 20, 16, 16)
        form.setHorizontalSpacing(20)
        form.setVerticalSpacing(12)

        self.theme_combo = QComboBox()
        self.theme_combo.addItem('跟随系统', 'system')
        self.theme_combo.addItem('浅色', 'light')
        self.theme_combo.addItem('深色', 'dark')
        theme_index = self.theme_combo.findData(self.window_ref.theme_mode)
        self.theme_combo.setCurrentIndex(max(0, theme_index))
        self.theme_combo.currentIndexChanged.connect(self.on_theme_changed)
        form.addRow('主题', self.theme_combo)

        self.compact_rows_check = QCheckBox('使用紧凑表格行高')
        self.compact_rows_check.setChecked(self.window_ref.compact_rows)
        self.compact_rows_check.toggled.connect(self.on_compact_rows_toggled)
        form.addRow(self.compact_rows_check)

        layout.addWidget(appearance_group)

        layout.addWidget(self.hint_label('主题选择会立即生效。'))
        layout.addStretch()
        return page

    def build_monitor_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(14)

        monitor_group = QGroupBox('进程监听')
        form = QFormLayout(monitor_group)
        form.setContentsMargins(16, 20, 16, 16)
        form.setHorizontalSpacing(20)
        form.setVerticalSpacing(12)

        self.poll_combo = QComboBox()
        for seconds in (1, 2, 5):
            self.poll_combo.addItem(f'{seconds} 秒', seconds)
        poll_index = self.poll_combo.findData(self.window_ref.poll_interval)
        self.poll_combo.setCurrentIndex(max(0, poll_index))
        self.poll_combo.currentIndexChanged.connect(self.on_poll_interval_changed)
        form.addRow('进程扫描间隔', self.poll_combo)
        form.addRow(self.hint_label(
                    '后台扫描目标程序的时间间隔，提高间隔有助于降低负载。'
                ))

        self.cooldown_spin = QSpinBox()
        self.cooldown_spin.setRange(3, 120)
        self.cooldown_spin.setSuffix(' 秒')
        self.cooldown_spin.setValue(self.window_ref.cooldown_seconds)
        self.cooldown_spin.valueChanged.connect(self.on_cooldown_changed)
        form.addRow('重启冷却时间', self.cooldown_spin)

        form.addRow(self.hint_label(
            '程序被 GPUSwitch 重启后，在此时间内不会再次触发同路径的询问弹窗。'
        ))
        layout.addWidget(monitor_group)

        layout.addStretch()
        return page

    def on_start_minimized_toggled(self, checked):
        self.window_ref.start_minimized = checked
        self.settings.setValue('general/start_minimized', checked)

    def on_close_to_tray_toggled(self, checked):
        self.settings.setValue('general/close_to_tray', checked)

    def on_autostart_toggled(self, checked):
        self.window_ref.toggle_autostart(Qt.Checked if checked else Qt.Unchecked)
        actual = self.window_ref.is_autostart_enabled()
        self.autostart_check.blockSignals(True)
        self.autostart_check.setChecked(actual)
        self.autostart_check.blockSignals(False)

    def on_auto_update_toggled(self, checked):
        self.settings.setValue('update/auto_check', checked)

    def on_default_gpu_changed(self, _index):
        value = self.default_gpu_combo.currentData()
        self.settings.setValue('defaults/gpu_index', int(value))

    def on_default_ask_toggled(self, checked):
        self.settings.setValue('defaults/ask', checked)

    def on_theme_changed(self, _index):
        mode = self.theme_combo.currentData()
        if mode:
            self.window_ref.set_theme(mode)

    def on_compact_rows_toggled(self, checked):
        self.window_ref.set_compact_rows(checked)

    def on_cooldown_changed(self, value):
        self.window_ref.set_cooldown_seconds(value)

    def on_poll_interval_changed(self, _index):
        seconds = self.poll_combo.currentData()
        if seconds:
            self.window_ref.set_poll_interval(seconds)

    def reset_defaults(self):
        reply = QMessageBox.question(
            self,
            '恢复默认设置',
            '确定要恢复常规、外观与进程监听的默认设置吗？\n（开机自动启动不会改变）',
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if reply != QMessageBox.Yes:
            return

        self.start_minimized_check.setChecked(False)
        self.close_to_tray_check.setChecked(True)
        self.auto_update_check.setChecked(True)
        self.default_gpu_combo.setCurrentIndex(0)
        self.default_ask_check.setChecked(False)
        self.cooldown_spin.setValue(10)
        self.poll_combo.setCurrentIndex(self.poll_combo.findData(1))
        self.compact_rows_check.setChecked(False)

        theme_index = self.theme_combo.findData('system')
        self.theme_combo.blockSignals(True)
        self.theme_combo.setCurrentIndex(theme_index)
        self.theme_combo.blockSignals(False)
        self.window_ref.set_theme('system')

        QMessageBox.information(self, '已恢复', '默认设置已恢复。')


class PathEditorDialog(QDialog):
    """Dialog for relocating the executable paths stored in the registry."""

    def __init__(self, window):
        super().__init__(window)
        self.window_ref = window
        self.registry = window.registry
        self.original_paths = []
        self.paths = []
        self.path_changed = False
        self.setWindowTitle('修改文件路径')
        if window is not None:
            self.setWindowIcon(window.windowIcon())
        self.setMinimumSize(760, 460)
        self.resize(900, 540)
        self.build_ui()
        self.load_entries()

    def build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        hint = QLabel('选择需要修改路径的程序，点击“修改”重新定位可执行文件。')
        hint.setWordWrap(True)
        hint.setForegroundRole(QPalette.PlaceholderText)
        layout.addWidget(hint)

        self.table = TableWidget()
        self.table.setColumnCount(3)
        self.table.setHorizontalHeaderLabels(['程序名称', '文件路径', '操作'])
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(False)
        self.table.setTextElideMode(Qt.ElideRight)
        self.row_height = (
            TABLE_COMPACT_ROW_HEIGHT
            if getattr(self.window_ref, 'compact_rows', False)
            else TABLE_ROW_HEIGHT
        )
        self.table.verticalHeader().setDefaultSectionSize(self.row_height)

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        self.table.setColumnWidth(0, 220)
        self.table.setColumnWidth(2, 100)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        header.setStretchLastSection(False)

        self.text_delegate = TextDelegate(self.table)
        self.table.setItemDelegateForColumn(0, self.text_delegate)
        self.table.setItemDelegateForColumn(1, self.text_delegate)
        layout.addWidget(self.table, 1)

        button_row = QHBoxLayout()
        btn_cancel = QPushButton('取消')
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton('确定')
        btn_ok.setDefault(True)
        btn_ok.clicked.connect(self.apply_changes)
        button_row.addStretch()
        button_row.addWidget(btn_cancel)
        button_row.addWidget(btn_ok)
        layout.addLayout(button_row)

    def load_entries(self):
        entries = sorted(
            self.registry.list_entries(),
            key=lambda entry: os.path.basename(entry.path).lower(),
        )
        self.original_paths = [entry.path for entry in entries]
        self.paths = list(self.original_paths)
        self.table.setRowCount(len(entries))

        accent = accent_color(self.palette())
        text_color = contrasting_text(accent).name()
        button_style = (
            f"QPushButton {{ background-color: {accent.name()}; color: {text_color};"
            f" border: none; border-radius: 4px; padding: 3px 12px; }}"
            f"QPushButton:hover {{ background-color: {accent.lighter(110).name()}; }}"
            f"QPushButton:pressed {{ background-color: {accent.darker(110).name()}; }}"
        )
        vertical_margin = 2 if self.row_height < TABLE_ROW_HEIGHT else 4

        for row, entry in enumerate(entries):
            self.table.setRowHeight(row, self.row_height)
            name_item = QTableWidgetItem(os.path.basename(entry.path))
            name_item.setFlags(name_item.flags() & ~Qt.ItemIsEditable)
            name_item.setToolTip(entry.path)
            self.table.setItem(row, 0, name_item)

            path_item = QTableWidgetItem(entry.path)
            path_item.setFlags(path_item.flags() & ~Qt.ItemIsEditable)
            path_item.setToolTip(entry.path)
            self.table.setItem(row, 1, path_item)

            btn_change = QPushButton('修改')
            btn_change.setStyleSheet(button_style)
            btn_change.clicked.connect(
                lambda checked=False, row=row: self.choose_path(row)
            )
            cell = QWidget()
            cell_layout = QHBoxLayout(cell)
            cell_layout.setContentsMargins(12, vertical_margin, 12, vertical_margin)
            cell_layout.addWidget(btn_change)
            self.table.setCellWidget(row, 2, cell)

    def choose_path(self, row):
        current = self.paths[row]
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            '选择新的程序路径',
            os.path.dirname(current),
            'EXE (*.exe)',
        )
        if not file_path:
            return

        file_path = file_path.replace('/', '\\')
        if file_path.lower() == current.lower():
            return

        self.paths[row] = file_path
        self.table.item(row, 0).setText(os.path.basename(file_path))
        self.table.item(row, 0).setToolTip(file_path)
        self.table.item(row, 1).setText(file_path)
        self.table.item(row, 1).setToolTip(file_path)

    def apply_changes(self):
        changes = [
            (old_path, new_path)
            for old_path, new_path in zip(self.original_paths, self.paths)
            if old_path.lower() != new_path.lower()
        ]
        if not changes:
            self.accept()
            return

        seen = {}
        for row, path in enumerate(self.paths):
            key = path.lower()
            if key in seen:
                QMessageBox.warning(
                    self,
                    '路径重复',
                    f'多个程序使用了同一个路径：\n{path}',
                )
                return
            seen[key] = row

        applied = []
        try:
            for old_path, new_path in changes:
                self.registry.rename_path(old_path, new_path)
                applied.append((old_path, new_path))
        except OSError as exc:
            for old_path, new_path in reversed(applied):
                try:
                    self.registry.rename_path(new_path, old_path)
                except OSError:
                    pass
            QMessageBox.warning(self, '错误', f'修改文件路径失败: {exc}')
            return

        self.path_changed = True
        self.accept()


class AskDialog(QDialog):
    """GPU selection prompt shown when a watched process starts."""

    def __init__(self, exe_path, pid, registry, on_restarted):
        super().__init__(None)
        self.exe_path = exe_path
        self.pid = pid
        self.registry = registry
        self.on_restarted = on_restarted
        self.setWindowTitle('模式切换确认')
        self.setWindowFlags(Qt.WindowStaysOnTopHint | Qt.Tool)
        self.setFixedSize(380, 220)
        self.setAttribute(Qt.WA_DeleteOnClose)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(25, 25, 25, 25)

        msg = QLabel(
            f'<b>检测到受监控程序启动：</b><br>{os.path.basename(exe_path)}<br><br>'
            '请选择显卡模式（程序将自动重启生效）：'
        )
        msg.setWordWrap(True)
        layout.addWidget(msg)

        btn_high = QPushButton('高性能 (独显) 模式并重启')
        btn_high.setFixedHeight(40)
        btn_high.clicked.connect(lambda: self.do_restart(2))

        btn_low = QPushButton('省电 (集显) 模式并重启')
        btn_low.setFixedHeight(40)
        btn_low.clicked.connect(lambda: self.do_restart(1))

        layout.addWidget(btn_high)
        layout.addWidget(btn_low)

    def do_restart(self, preference):
        try:
            self.registry.set_preference(self.exe_path, preference, True)
        except OSError as exc:
            QMessageBox.warning(self, '错误', f'无法写入显卡偏好: {exc}')
            return

        matching_procs = []
        launch_cmd = None
        launch_cwd = None
        try:
            target_proc = psutil.Process(self.pid)
            launch_cmd = target_proc.cmdline()
            launch_cwd = target_proc.cwd()
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            pass

        for proc in psutil.process_iter(['pid', 'exe']):
            try:
                if proc.info['exe'] and proc.info['exe'].lower() == self.exe_path.lower():
                    matching_procs.append(proc)
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                continue

        for proc in matching_procs:
            try:
                proc.terminate()
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                continue

        _, alive = psutil.wait_procs(matching_procs, timeout=3)

        for proc in alive:
            try:
                proc.kill()
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                continue

        if alive:
            psutil.wait_procs(alive, timeout=2)

        if self.on_restarted is not None:
            self.on_restarted(self.exe_path)

        try:
            if launch_cmd:
                launch_kwargs = {}
                if launch_cwd:
                    launch_kwargs['cwd'] = launch_cwd
                psutil.Popen(launch_cmd, **launch_kwargs)
            else:
                os.startfile(self.exe_path)
        except OSError as exc:
            QMessageBox.warning(self, '错误', f'无法重启程序: {exc}')
            return

        self.accept()
