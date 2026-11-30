from PySide6.QtCore import QEvent, QRect, Qt, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter, QPen
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableWidget,
)

from .config import GPU_LABELS
from .utils import check_state_value


def is_dark_theme():
    app = QApplication.instance()
    return bool(app.property('gpusDarkTheme')) if app is not None else False


def hover_colors():
    if is_dark_theme():
        return QColor('#ffffff'), QColor('#202124')
    return QColor('#0078d4'), QColor('#ffffff')


class HoverTableWidget(QTableWidget):
    """Table view that tracks the cell under the mouse for custom painting."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.hovered_cell = None
        self.viewport().setMouseTracking(True)
        self.viewport().installEventFilter(self)

    def set_hovered_cell(self, cell):
        if cell != self.hovered_cell:
            self.hovered_cell = cell
            self.viewport().update()

    def eventFilter(self, obj, event):
        if obj is self.viewport():
            if event.type() == QEvent.MouseMove:
                index = self.indexAt(event.position().toPoint())
                self.set_hovered_cell(
                    (index.row(), index.column()) if index.isValid() else None
                )
            elif event.type() == QEvent.Leave:
                self.set_hovered_cell(None)
        return super().eventFilter(obj, event)


class HoverTextDelegate(QStyledItemDelegate):
    def __init__(self, table):
        super().__init__(table)
        self.table = table

    def paint(self, painter, option, index):
        if self.table.hovered_cell != (index.row(), index.column()):
            super().paint(painter, option, index)
            return

        background, foreground = hover_colors()
        painter.save()
        painter.fillRect(option.rect, background)
        text = index.data(Qt.DisplayRole)
        text = '' if text is None else str(text)
        rect = option.rect.adjusted(6, 0, -6, 0)
        text = QFontMetrics(option.font).elidedText(text, Qt.ElideRight, rect.width())
        painter.setPen(foreground)
        painter.drawText(rect, Qt.AlignVCenter | Qt.AlignLeft, text)
        painter.restore()


class GpuPreferenceDelegate(HoverTextDelegate):
    """Combo-box editor created only while the cell is being edited."""

    def createEditor(self, parent, option, index):
        editor = QComboBox(parent)
        editor.addItems(GPU_LABELS)
        return editor

    def setEditorData(self, editor, index):
        value = index.data(Qt.UserRole)
        if isinstance(value, int):
            editor.setCurrentIndex(max(0, min(len(GPU_LABELS) - 1, value)))
        else:
            editor.setCurrentIndex(0)

    def setModelData(self, editor, model, index):
        value = editor.currentIndex()
        sorting = self.table.isSortingEnabled()
        if sorting:
            self.table.setSortingEnabled(False)
        model.setData(index, GPU_LABELS[value], Qt.DisplayRole)
        model.setData(index, value, Qt.UserRole)
        if sorting:
            self.table.setSortingEnabled(True)


class CheckBoxDelegate(QStyledItemDelegate):
    """Draws a theme-consistent check box for the "ask" column."""

    def __init__(self, table):
        super().__init__(table)
        self.table = table

    def _box_rect(self, option):
        size = 16
        return QRect(
            option.rect.center().x() - size // 2,
            option.rect.center().y() - size // 2,
            size,
            size,
        )

    def paint(self, painter, option, index):
        hovered = self.table.hovered_cell == (index.row(), index.column())
        if hovered:
            background, _ = hover_colors()
            painter.fillRect(option.rect, background)
        else:
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            opt.text = ''
            opt.features &= ~QStyleOptionViewItem.ViewItemFeature.HasCheckIndicator
            style = opt.widget.style() if opt.widget else QApplication.style()
            style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)

        rect = self._box_rect(option)
        checked = check_state_value(index.data(Qt.CheckStateRole)) == check_state_value(Qt.Checked)
        palette = option.palette
        dark = is_dark_theme()
        accent = palette.highlight().color()
        if checked:
            border = accent
            background = accent
        elif dark:
            border = QColor('#6b7075')
            background = QColor('#2d2f31')
        else:
            border = palette.mid().color()
            background = palette.base().color()
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(border, 1))
        painter.setBrush(background)
        painter.drawRoundedRect(rect, 3, 3)
        if checked:
            painter.setPen(QPen(palette.highlightedText().color(), 2))
            painter.drawLine(rect.left() + 4, rect.top() + 8, rect.left() + 7, rect.top() + 11)
            painter.drawLine(rect.left() + 7, rect.top() + 11, rect.left() + 12, rect.top() + 5)
        painter.restore()

    def editorEvent(self, event, model, option, index):
        if event.type() != QEvent.MouseButtonRelease:
            return False
        if not self._box_rect(option).adjusted(-4, -4, 4, 4).contains(event.position().toPoint()):
            return False
        checked = check_state_value(index.data(Qt.CheckStateRole)) == check_state_value(Qt.Checked)
        model.setData(index, Qt.Unchecked if checked else Qt.Checked, Qt.CheckStateRole)
        return True


class DeleteButtonDelegate(QStyledItemDelegate):
    """Paints a small button and reports clicks without creating a widget."""

    delete_requested = Signal(int)

    def __init__(self, table):
        super().__init__(table)
        self.table = table

    def paint(self, painter, option, index):
        hovered = self.table.hovered_cell == (index.row(), index.column())
        if hovered:
            background, _ = hover_colors()
            painter.fillRect(option.rect, background)
        else:
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            opt.text = ''
            style = opt.widget.style() if opt.widget else QApplication.style()
            style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)

        rect = option.rect.adjusted(10, 6, -10, -6)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor('#ff7875' if hovered else '#ff4d4f'))
        painter.drawRoundedRect(rect, 4, 4)
        font = QFont(option.font)
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(QColor('#ffffff'))
        painter.drawText(rect, Qt.AlignCenter, '删除')
        painter.restore()

    def editorEvent(self, event, model, option, index):
        if event.type() != QEvent.MouseButtonRelease:
            return False
        if not option.rect.adjusted(10, 6, -10, -6).contains(event.position().toPoint()):
            return False
        self.delete_requested.emit(index.row())
        return True
