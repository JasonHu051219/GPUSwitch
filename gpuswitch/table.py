from PySide6.QtCore import QEvent, QRect, Qt, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter, QPen
from PySide6.QtWidgets import (
    QComboBox,
    QStyle,
    QStyledItemDelegate,
    QTableWidget,
)

from .config import GPU_LABELS
from .theme import accent_color, contrasting_text
from .utils import check_state_value

ACCENT_BAR_WIDTH = 3
ACCENT_BAR_MARGIN = 4


def blend(base, other, ratio):
    """Mix two colors; ratio 0 returns base, 1 returns other."""
    ratio = max(0.0, min(1.0, float(ratio)))
    return QColor(
        round(base.red() * (1 - ratio) + other.red() * ratio),
        round(base.green() * (1 - ratio) + other.green() * ratio),
        round(base.blue() * (1 - ratio) + other.blue() * ratio),
    )


def selected_row_color(option):
    """Subtle gray used for the selected row in both light and dark mode."""
    palette = option.palette
    return blend(palette.base().color(), palette.text().color(), 0.10)


class TableWidget(QTableWidget):
    """Plain table view that suppresses the native mouse-over highlight."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.viewport().installEventFilter(self)

    def eventFilter(self, obj, event):
        if obj is self.viewport() and event.type() in (
            QEvent.HoverEnter,
            QEvent.HoverMove,
            QEvent.HoverLeave,
        ):
            return True
        return super().eventFilter(obj, event)


class RowAwareDelegate(QStyledItemDelegate):
    """Base delegate that paints the row selection and the accent bar."""

    def __init__(self, table):
        super().__init__(table)
        self.table = table

    def is_current_cell(self, index):
        current = self.table.currentIndex()
        if not current.isValid() or current != index:
            return False
        model = self.table.selectionModel()
        return model is not None and model.isSelected(index)

    def paint_row_background(self, painter, option, index):
        if option.state & QStyle.State_Selected:
            painter.fillRect(option.rect, selected_row_color(option))

    @staticmethod
    def without_hover(option):
        """Native item views still highlight rows under the mouse."""
        option.state &= ~QStyle.State_MouseOver
        return option

    def paint_accent_bar(self, painter, option, index):
        if not self.is_current_cell(index):
            return
        height = max(4, option.rect.height() - 14)
        rect = QRect(
            option.rect.left() + ACCENT_BAR_MARGIN,
            option.rect.top() + (option.rect.height() - height) // 2,
            ACCENT_BAR_WIDTH,
            height,
        )
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(accent_color(option.palette))
        painter.drawRoundedRect(rect, ACCENT_BAR_WIDTH / 2, ACCENT_BAR_WIDTH / 2)
        painter.restore()


class TextDelegate(RowAwareDelegate):
    def paint(self, painter, option, index):
        option = self.without_hover(option)
        if not (option.state & QStyle.State_Selected):
            super().paint(painter, option, index)
            return

        self.paint_row_background(painter, option, index)
        painter.save()
        text = index.data(Qt.DisplayRole)
        text = '' if text is None else str(text)
        rect = option.rect.adjusted(10, 0, -6, 0)
        text = QFontMetrics(option.font).elidedText(text, Qt.ElideRight, rect.width())
        painter.setPen(option.palette.text().color())
        painter.drawText(rect, Qt.AlignVCenter | Qt.AlignLeft, text)
        painter.restore()
        self.paint_accent_bar(painter, option, index)


class GpuPreferenceDelegate(TextDelegate):
    """Combo-box editor created only while the cell is being edited."""

    def __init__(self, table):
        super().__init__(table)
        self.editor = None
        self.editing_cell = None

    def createEditor(self, parent, option, index):
        editor = QComboBox(parent)
        editor.addItems(GPU_LABELS)
        self.editor = editor
        self.editing_cell = (index.row(), index.column())
        editor.destroyed.connect(self._on_editor_destroyed)
        return editor

    def destroyEditor(self, editor, index):
        if self.editing_cell == (index.row(), index.column()):
            self.editing_cell = None
        super().destroyEditor(editor, index)

    def _on_editor_destroyed(self, *_args):
        self.editor = None
        self.editing_cell = None

    def paint(self, painter, option, index):
        option = self.without_hover(option)
        if self.editing_cell == (index.row(), index.column()):
            # The combo box editor already shows the item; painting the
            # delegate text underneath would draw it twice.
            self.paint_row_background(painter, option, index)
            self.paint_accent_bar(painter, option, index)
            return
        super().paint(painter, option, index)

    def open_popup(self):
        """Open the combo popup immediately after the first click."""
        editor = self.editor
        if editor is not None and editor.isVisible():
            editor.showPopup()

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


class CheckBoxDelegate(RowAwareDelegate):
    """Draws a theme-consistent check box for the "ask" column."""

    def _box_rect(self, option):
        size = 16
        return QRect(
            option.rect.center().x() - size // 2,
            option.rect.center().y() - size // 2,
            size,
            size,
        )

    def paint(self, painter, option, index):
        self.paint_row_background(painter, option, index)

        rect = self._box_rect(option)
        checked = check_state_value(index.data(Qt.CheckStateRole)) == check_state_value(Qt.Checked)
        palette = option.palette
        accent = accent_color(palette)
        base = palette.base().color()
        if checked:
            border = accent
            background = accent
        else:
            border = QColor('#ffffff') if base.lightness() < 128 else palette.mid().color()
            background = base
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(border, 1))
        painter.setBrush(background)
        painter.drawRoundedRect(rect, 3, 3)
        if checked:
            painter.setPen(QPen(contrasting_text(accent), 2))
            painter.drawLine(rect.left() + 4, rect.top() + 8, rect.left() + 7, rect.top() + 11)
            painter.drawLine(rect.left() + 7, rect.top() + 11, rect.left() + 12, rect.top() + 5)
        painter.restore()
        self.paint_accent_bar(painter, option, index)

    def editorEvent(self, event, model, option, index):
        if event.type() != QEvent.MouseButtonRelease:
            return False
        if not self._box_rect(option).adjusted(-4, -4, 4, 4).contains(event.position().toPoint()):
            return False
        checked = check_state_value(index.data(Qt.CheckStateRole)) == check_state_value(Qt.Checked)
        model.setData(index, Qt.Unchecked if checked else Qt.Checked, Qt.CheckStateRole)
        return True


class DeleteButtonDelegate(RowAwareDelegate):
    """Paints a small button and reports clicks without creating a widget."""

    delete_requested = Signal(int)

    @staticmethod
    def _button_rect(option):
        margin_y = 4 if option.rect.height() <= 30 else 6
        return option.rect.adjusted(10, margin_y, -10, -margin_y)

    def paint(self, painter, option, index):
        self.paint_row_background(painter, option, index)

        rect = self._button_rect(option)
        accent = accent_color(option.palette)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(accent)
        painter.drawRoundedRect(rect, 4, 4)
        font = QFont(option.font)
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(contrasting_text(accent))
        painter.drawText(rect, Qt.AlignCenter, '删除')
        painter.restore()
        self.paint_accent_bar(painter, option, index)

    def editorEvent(self, event, model, option, index):
        if event.type() != QEvent.MouseButtonRelease:
            return False
        if not self._button_rect(option).contains(event.position().toPoint()):
            return False
        self.delete_requested.emit(index.row())
        return True
