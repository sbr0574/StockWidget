"""Designer 设置控件：开关、共用勾选框、快捷键输入与状态、自定义图标选择。"""

import sys

from PySide6.QtCore import QEvent, QPoint, Qt, QRect, QRectF, QPointF, QSize, Signal
from PySide6.QtGui import QColor, QFont, QFontInfo, QFontMetrics, QPainter, QPainterPath, QPalette, QPen, QIcon
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QDialog, QFrame, QHBoxLayout, QLabel, QStyleOptionButton,
    QKeySequenceEdit, QListWidget, QStyle, QStyledItemDelegate, QStyleOptionViewItem,
    QVBoxLayout, QWidget, QPushButton,
)


class FilledCheckBox(QCheckBox):
    """保留 Qt 原生布局和交互，仅覆盖指示器的状态填充。"""

    _INDICATOR_SIZE = 13
    _INDICATOR_TEXT_GAP = 3
    _HOVER_HORIZONTAL_PADDING = 4
    _HOVER_VERTICAL_PADDING = 3
    _SUBTEXT_VERTICAL_PADDING = 2
    _SUBTEXT_GAP = 1

    def __init__(self, text="", parent=None):
        if isinstance(text, QWidget):
            parent, text = text, ""
        super().__init__(text, parent)
        self._subtext = None
        self._hovered = False
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setMouseTracking(True)
        self.set_theme(False)

    def enterEvent(self, event):
        self._hovered = True
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._hovered = False
        self.update()
        super().leaveEvent(event)

    def event(self, event):
        if event.type() == QEvent.Type.HoverEnter:
            self._hovered = True
            self.update()
        elif event.type() == QEvent.Type.HoverLeave:
            self._hovered = False
            self.update()
        return super().event(event)

    def subtext(self) -> str | None:
        return self._subtext

    def set_subtext(self, text: str | None):
        value = None if text is None else str(text)
        toggled_mode = (self._subtext is None) != (value is None)
        if self._subtext == value:
            return
        self._subtext = value
        if toggled_mode:
            self.updateGeometry()
        self.update()

    def _subtext_font(self):
        font = QFont(self.font())
        pixel_size = QFontInfo(font).pixelSize()
        if pixel_size > 0:
            font.setPixelSize(max(9, pixel_size - 1))
        elif font.pointSizeF() > 0:
            font.setPointSizeF(max(7.5, font.pointSizeF() - 0.75))
        return font

    def _top_row_height(self):
        return max(self._INDICATOR_SIZE, self.fontMetrics().height())

    def hitButton(self, pos):
        if self._subtext is not None:
            return self.rect().contains(pos)
        return super().hitButton(pos)

    def set_theme(self, dark: bool):
        from stockwidget.ui.controls.style import accent_color

        if dark:
            self._indicator_border = QColor(255, 255, 255, 115)
            self._unchecked_fill = QColor(255, 255, 255, 31)
        else:
            self._indicator_border = QColor(0, 0, 0, 97)
            self._unchecked_fill = QColor(0, 0, 0, 20)
        self._checked_fill = accent_color()
        self._partial_fill = QColor(self._checked_fill)
        self._partial_fill.setAlpha(148)
        self._hover_fill = QColor(self._checked_fill)
        self._hover_fill.setAlphaF(0.12 if dark else 0.08)
        self.update()

    def sizeHint(self):
        metrics = self.fontMetrics()
        width = (
            2 * self._HOVER_HORIZONTAL_PADDING
            + self._INDICATOR_SIZE
            + self._INDICATOR_TEXT_GAP
            + metrics.horizontalAdvance(self.text())
        )
        if self._subtext is not None:
            sub_metrics = QFontMetrics(self._subtext_font())
            height = (
                2 * self._SUBTEXT_VERTICAL_PADDING
                + self._top_row_height()
                + self._SUBTEXT_GAP
                + sub_metrics.height()
            )
            return QSize(width, height)
        height = (
            max(self._INDICATOR_SIZE, metrics.height())
            + 2 * self._HOVER_VERTICAL_PADDING
        )
        return QSize(width, height)

    def minimumSizeHint(self):
        return self.sizeHint()

    def _indicator_rect(self):
        if self._subtext is not None:
            top_height = self._top_row_height()
            return QRect(
                self._HOVER_HORIZONTAL_PADDING,
                self._SUBTEXT_VERTICAL_PADDING + (top_height - self._INDICATOR_SIZE) // 2,
                self._INDICATOR_SIZE,
                self._INDICATOR_SIZE,
            )
        return QRect(
            self._HOVER_HORIZONTAL_PADDING,
            (self.height() - self._INDICATOR_SIZE) // 2,
            self._INDICATOR_SIZE,
            self._INDICATOR_SIZE,
        )

    def _text_rect(self, indicator: QRect):
        left = indicator.right() + 1 + self._INDICATOR_TEXT_GAP
        if self._subtext is not None:
            return QRect(
                left,
                self._SUBTEXT_VERTICAL_PADDING,
                max(0, self.width() - self._HOVER_HORIZONTAL_PADDING - left),
                self._top_row_height(),
            )
        return QRect(
            left,
            0,
            max(0, self.width() - self._HOVER_HORIZONTAL_PADDING - left),
            self.height(),
        )

    def _subtext_rect(self):
        top = self._SUBTEXT_VERTICAL_PADDING + self._top_row_height() + self._SUBTEXT_GAP
        return QRect(
            self._HOVER_HORIZONTAL_PADDING,
            top,
            max(0, self.width() - 2 * self._HOVER_HORIZONTAL_PADDING),
            max(0, self.height() - self._SUBTEXT_VERTICAL_PADDING - top),
        )

    def paintEvent(self, event):
        option = QStyleOptionButton()
        self.initStyleOption(option)
        style = self.style()
        indicator = self._indicator_rect()
        contents = self._text_rect(indicator)
        state = self.checkState()
        if state == Qt.CheckState.Checked:
            fill = QColor(self._checked_fill)
        elif state == Qt.CheckState.PartiallyChecked:
            fill = QColor(self._partial_fill)
        else:
            fill = QColor(self._unchecked_fill)
        border = QColor(
            self._checked_fill
            if state != Qt.CheckState.Unchecked
            else self._indicator_border
        )
        if not self.isEnabled():
            fill.setAlpha(round(fill.alpha() * 0.45))
            border.setAlpha(round(border.alpha() * 0.45))

        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if self.isEnabled() and (self._hovered or self.underMouse()):
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(self._hover_fill)
            hover_rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
            painter.drawRoundedRect(hover_rect, 4, 4)

        # 不调用原生 CE_CheckBox，彻底避免系统 indicator 的阴影边缘残留。
        painter.setPen(QPen(border, 1))
        painter.setBrush(fill)
        indicator_rect = QRectF(indicator).adjusted(0.5, 0.5, -0.5, -0.5)
        painter.drawRoundedRect(indicator_rect, 3, 3)

        mark_color = QColor(Qt.GlobalColor.white)
        if not self.isEnabled():
            mark_color.setAlpha(160)
        mark_pen = QPen(mark_color, max(1.5, indicator_rect.height() * 0.13))
        mark_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        mark_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(mark_pen)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        left, top = indicator_rect.left(), indicator_rect.top()
        width, height = indicator_rect.width(), indicator_rect.height()
        if state == Qt.CheckState.Checked:
            path = QPainterPath(QPointF(left + width * 0.22, top + height * 0.52))
            path.lineTo(left + width * 0.43, top + height * 0.72)
            path.lineTo(left + width * 0.80, top + height * 0.30)
            painter.drawPath(path)
        elif state == Qt.CheckState.PartiallyChecked:
            painter.drawLine(
                QPointF(left + width * 0.25, top + height * 0.50),
                QPointF(left + width * 0.75, top + height * 0.50),
            )

        painter.setFont(self.font())
        style.drawItemText(
            painter,
            contents,
            Qt.AlignmentFlag.AlignLeft
            | Qt.AlignmentFlag.AlignVCenter
            | Qt.TextFlag.TextShowMnemonic
            | Qt.TextFlag.TextSingleLine,
            option.palette,
            self.isEnabled(),
            option.text,
            QPalette.ColorRole.WindowText,
        )
        if self._subtext is not None:
            sub_rect = self._subtext_rect()
            sub_font = self._subtext_font()
            sub_metrics = QFontMetrics(sub_font)
            text_width = sub_metrics.horizontalAdvance(self._subtext)
            if sub_rect.width() > 4 and text_width > sub_rect.width():
                scale = sub_rect.width() / text_width
                sub_px = QFontInfo(sub_font).pixelSize()
                if sub_px > 0:
                    sub_font.setPixelSize(max(7, int(sub_px * scale)))
                elif sub_font.pointSizeF() > 0:
                    sub_font.setPointSizeF(max(6.0, sub_font.pointSizeF() * scale))
            painter.setFont(sub_font)
            style.drawItemText(
                painter,
                sub_rect,
                Qt.AlignmentFlag.AlignHCenter
                | Qt.AlignmentFlag.AlignVCenter
                | Qt.TextFlag.TextSingleLine,
                option.palette,
                self.isEnabled(),
                self._subtext,
                QPalette.ColorRole.WindowText,
            )


class MaToggleButton(QPushButton):
    """日 K 均线双行切换按钮：标题前以均线色圆点标识启用态，无外围高亮边框，下方数值保留均线色。"""

    _HORIZONTAL_PADDING = 6
    _VERTICAL_PADDING = 3
    _SUBTEXT_GAP = 1
    _DOT_SIZE = 5
    _DOT_GAP = 4

    def __init__(self, text="", parent=None):
        if isinstance(text, QWidget):
            parent, text = text, ""
        super().__init__(text, parent)
        self.setCheckable(True)
        self.setAutoDefault(False)
        self.setProperty("maToggle", True)
        self._subtext = "—"
        self._subtext_color = QColor()

    def subtext(self) -> str:
        return self._subtext

    def set_subtext(self, text: str | None):
        value = "—" if text is None else str(text)
        if self._subtext == value:
            return
        self._subtext = value
        self.update()

    def subtext_color(self) -> QColor:
        return QColor(self._subtext_color)

    def set_subtext_color(self, color: QColor | str):
        parsed = QColor(color)
        if self._subtext_color != parsed:
            self._subtext_color = parsed
            self.update()

    def _subtext_font(self) -> QFont:
        return QFont(self.font())

    def _title_height(self) -> int:
        return max(self._DOT_SIZE, self.fontMetrics().height())

    def sizeHint(self):
        title_w = self._DOT_SIZE + self._DOT_GAP + self.fontMetrics().horizontalAdvance(self.text())
        sub_metrics = QFontMetrics(self._subtext_font())
        sample_w = sub_metrics.horizontalAdvance("999.99")
        width = max(46, max(title_w, sample_w) + 2 * self._HORIZONTAL_PADDING)
        height = (
            2 * self._VERTICAL_PADDING
            + self._title_height()
            + self._SUBTEXT_GAP
            + sub_metrics.height()
        )
        return QSize(width, height)

    def minimumSizeHint(self):
        return self.sizeHint()

    def _title_rect(self) -> QRect:
        return QRect(
            self._HORIZONTAL_PADDING,
            self._VERTICAL_PADDING,
            max(0, self.width() - 2 * self._HORIZONTAL_PADDING),
            self._title_height(),
        )

    def _subtext_rect(self) -> QRect:
        top = self._VERTICAL_PADDING + self._title_height() + self._SUBTEXT_GAP
        return QRect(
            self._HORIZONTAL_PADDING,
            top,
            max(0, self.width() - 2 * self._HORIZONTAL_PADDING),
            max(0, self.height() - self._VERTICAL_PADDING - top),
        )

    def indicator_dot_rect(self) -> QRectF | None:
        """启用态时返回标题前彩色小圆点的绘制矩形，未启用返回 None。"""
        if not self.isChecked():
            return None
        title_rect = self._title_rect()
        text_w = self.fontMetrics().horizontalAdvance(self.text())
        total_w = self._DOT_SIZE + self._DOT_GAP + text_w
        start_x = title_rect.x() + max(0.0, (title_rect.width() - total_w) / 2.0)
        dot_y = title_rect.y() + (title_rect.height() - self._DOT_SIZE) / 2.0
        return QRectF(start_x, dot_y, float(self._DOT_SIZE), float(self._DOT_SIZE))

    def paintEvent(self, event):
        option = QStyleOptionButton()
        self.initStyleOption(option)
        option.text = ""
        option.icon = QIcon()
        option.state &= ~QStyle.StateFlag.State_On

        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        self.style().drawControl(QStyle.ControlElement.CE_PushButtonBevel, option, painter, self)

        title_color = option.palette.color(QPalette.ColorRole.ButtonText)
        if not self.isEnabled():
            title_color.setAlpha(round(title_color.alpha() * 0.45))

        title_rect = self._title_rect()
        dot_rect = self.indicator_dot_rect()
        painter.setFont(self.font())
        if dot_rect is not None:
            dot_color = QColor(self._subtext_color) if self._subtext_color.isValid() else QColor(title_color)
            if not self.isEnabled():
                dot_color.setAlpha(round(dot_color.alpha() * 0.45))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(dot_color)
            painter.drawEllipse(dot_rect)
            text_left = dot_rect.right() + self._DOT_GAP
            text_rect = QRectF(
                text_left,
                float(title_rect.y()),
                max(0.0, float(title_rect.right() + 1) - text_left),
                float(title_rect.height()),
            )
            painter.setPen(title_color)
            painter.drawText(
                text_rect,
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextSingleLine,
                self.text(),
            )
        else:
            painter.setPen(title_color)
            painter.drawText(
                title_rect,
                Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextSingleLine,
                self.text(),
            )

        sub_rect = self._subtext_rect()
        sub_font = self._subtext_font()
        sub_metrics = QFontMetrics(sub_font)
        text_width = sub_metrics.horizontalAdvance(self._subtext)
        if sub_rect.width() > 4 and text_width > sub_rect.width():
            scale = sub_rect.width() / text_width
            sub_px = QFontInfo(sub_font).pixelSize()
            if sub_px > 0:
                sub_font.setPixelSize(max(7, int(sub_px * scale)))
            elif sub_font.pointSizeF() > 0:
                sub_font.setPointSizeF(max(6.0, sub_font.pointSizeF() * scale))
        sub_color = QColor(self._subtext_color) if self._subtext_color.isValid() else QColor(title_color)
        if not self.isEnabled():
            sub_color.setAlpha(round(sub_color.alpha() * 0.45))
        painter.setFont(sub_font)
        painter.setPen(sub_color)
        painter.drawText(
            sub_rect,
            Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextSingleLine,
            self._subtext,
        )


class _HideTimeDelegate(QStyledItemDelegate):
    def sizeHint(self, option, index):
        return QSize(160, 26)

    @staticmethod
    def delete_rect(rect):
        return QRect(rect.right() + 1 - 24, rect.top() + (rect.height() - 20) // 2, 20, 20)

    def paint(self, painter, option, index):
        item = QStyleOptionViewItem(option)
        self.initStyleOption(item, index)
        button = self.delete_rect(item.rect)
        item.rect.setRight(button.left() - 5)
        option.widget.style().drawControl(QStyle.CE_ItemViewItem, item, painter, option.widget)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        color = option.palette.color(QPalette.Text)
        if not option.state & QStyle.State_Enabled:
            painter.setOpacity(0.4)
        background = QColor(220, 60, 60, 41)
        painter.setPen(Qt.NoPen)
        painter.setBrush(background)
        painter.drawRoundedRect(button, 4, 4)
        cross = QColor("#ffaaaa" if color.lightness() > 128 else "#b73333")
        painter.setPen(QPen(cross, 1.4, Qt.SolidLine, Qt.RoundCap))
        center = QRectF(button).center()
        painter.drawLine(center + QPointF(-3, -3), center + QPointF(3, 3))
        painter.drawLine(center + QPointF(-3, 3), center + QPointF(3, -3))
        painter.restore()

    def editorEvent(self, event, model, option, index):
        if (event.type() == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton
                and option.state & QStyle.State_Enabled
                and self.delete_rect(option.rect).contains(event.position().toPoint())):
            self.parent().remove_requested.emit(index.data())
            return True
        return super().editorEvent(event, model, option, index)


class HideTimeList(QListWidget):
    """Native three-row time list with a delete action on each row."""

    remove_requested = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setItemDelegate(_HideTimeDelegate(self))

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace) and self.currentItem():
            self.remove_requested.emit(self.currentItem().text())
            event.accept()
            return
        super().keyPressEvent(event)


class ToggleSwitch(QCheckBox):
    """保留原生勾选、键盘与无障碍语义，仅将指示器绘制为开关。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def sizeHint(self):
        return QSize(44, 26)

    def hitButton(self, position):
        return self.rect().contains(position)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        if not self.isEnabled():
            painter.setOpacity(0.45)
        track = QRectF(2, (self.height() - 22) / 2, self.width() - 4, 22)
        color = self.palette().color(QPalette.ColorRole.Accent)
        if not self.isChecked():
            color = self.palette().color(QPalette.ColorRole.WindowText)
            color.setAlpha(75)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawRoundedRect(track, 11, 11)
        knob_x = track.right() - 20 if self.isChecked() else track.left() + 2
        painter.setBrush(Qt.GlobalColor.white)
        painter.drawEllipse(QRectF(knob_x, track.top() + 2, 18, 18))
        if self.hasFocus():
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.setPen(QPen(self.palette().color(QPalette.ColorRole.Accent), 1,
                                Qt.PenStyle.DotLine))
            painter.drawRoundedRect(track.adjusted(-1, -1, 1, 1), 12, 12)


class HotkeySequenceEdit(QKeySequenceEdit):
    # 系统可能截获已注册组合的主键，只把 Ctrl/Alt 等事件交给输入框。
    # 等收到实际主键再开始编辑，避免仅按修饰键就清空已有组合。
    _MODIFIERS = {Qt.Key_Control, Qt.Key_Shift, Qt.Key_Alt, Qt.Key_Meta, Qt.Key_AltGr}

    def keyPressEvent(self, event):
        if event.key() in self._MODIFIERS:
            event.accept()
            return
        super().keyPressEvent(event)

    def keyReleaseEvent(self, event):
        if event.key() in self._MODIFIERS:
            event.accept()
            return
        super().keyReleaseEvent(event)


class HotkeyStatus(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(28, 28)
        self.active = False

    def set_result(self, result, message):
        self.active = bool(result)
        self.setToolTip(message)
        self.setAccessibleName(message)
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.translate(4, 4)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor("#28a745" if self.active else "#dc3545"))
        painter.drawEllipse(QRectF(1, 1, 18, 18))
        painter.setPen(QPen(Qt.white, 1.8, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        if self.active:
            painter.drawLine(QPointF(5.5, 10), QPointF(8.5, 13))
            painter.drawLine(QPointF(8.5, 13), QPointF(14.5, 7))
        else:
            painter.drawLine(QPointF(6.5, 6.5), QPointF(13.5, 13.5))
            painter.drawLine(QPointF(13.5, 6.5), QPointF(6.5, 13.5))


class CustomIconButton(QPushButton):
    """显示自定义图标，并在悬停时提供右上角删除热区。"""

    deleteRequested = Signal()
    _DELETE_SIZE = 16

    def __init__(self, parent=None):
        super().__init__(parent)
        self._has_custom_icon = False
        self._delete_hovered = False
        self._delete_pressed = False
        self.setMouseTracking(True)

    def set_custom_icon(self, icon: QIcon):
        self._has_custom_icon = not icon.isNull()
        self.setIcon(icon if self._has_custom_icon else QIcon())
        self.setText("" if self._has_custom_icon else "+")
        self.update()

    def clear_custom_icon(self):
        self.set_custom_icon(QIcon())

    def has_custom_icon(self) -> bool:
        return self._has_custom_icon

    def delete_rect(self) -> QRectF:
        size = self._DELETE_SIZE
        return QRectF(self.width() - size, 0, size, size)

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._has_custom_icon or not self.underMouse():
            return

        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        circle = self.delete_rect().adjusted(0.75, 0.75, -0.75, -0.75)
        if self._delete_pressed:
            fill = QColor(190, 38, 32)
        elif self._delete_hovered:
            fill = QColor(255, 69, 58)
        else:
            fill = QColor(225, 52, 45)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(fill)
        painter.drawEllipse(circle)

        inset = 4.5
        cross = circle.adjusted(inset, inset, -inset, -inset)
        painter.setPen(QPen(Qt.GlobalColor.white, 1.5, Qt.PenStyle.SolidLine,
                            Qt.PenCapStyle.RoundCap))
        painter.drawLine(cross.topLeft(), cross.bottomRight())
        painter.drawLine(cross.topRight(), cross.bottomLeft())
        painter.end()

    def mouseMoveEvent(self, event):
        hovered = self._has_custom_icon and self.delete_rect().contains(event.position())
        if hovered != self._delete_hovered:
            self._delete_hovered = hovered
            self.update()
        super().mouseMoveEvent(event)

    def leaveEvent(self, event):
        self._delete_hovered = False
        self._delete_pressed = False
        self.update()
        super().leaveEvent(event)

    def mousePressEvent(self, event):
        if (self._has_custom_icon
                and event.button() == Qt.MouseButton.LeftButton
                and self.delete_rect().contains(event.position())):
            self._delete_pressed = True
            self.update()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if self._delete_pressed:
            should_delete = (
                event.button() == Qt.MouseButton.LeftButton
                and self.delete_rect().contains(event.position())
            )
            self._delete_pressed = False
            self.update()
            event.accept()
            if should_delete:
                self.deleteRequested.emit()
            return
        super().mouseReleaseEvent(event)


class _WindowCaptionButton(QPushButton):
    """Windows 无顶栏窗口右上角最小化 / 最大化 / 关闭矢量按钮。"""

    def __init__(self, role: str, parent=None):
        super().__init__(parent)
        self._role = role
        self._dark = False
        self._maximized = False
        self._hovered = False
        self.setFixedSize(46, 32)
        self.setFlat(True)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.setAttribute(Qt.WidgetAttribute.WA_MacShowFocusRect, False)
        self.setProperty("windowCaptionButton", True)

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        self.update()

    def set_maximized(self, maximized: bool):
        self._maximized = bool(maximized)
        self.setToolTip("还原" if self._maximized else "最大化")
        self.update()

    def enterEvent(self, event):
        self._hovered = True
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._hovered = False
        self.update()
        super().leaveEvent(event)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        is_close = self._role == "close"
        pressed = self.isDown()
        if pressed:
            bg = QColor("#b3271a") if is_close else (
                QColor(255, 255, 255, 34) if self._dark else QColor(0, 0, 0, 24)
            )
            painter.fillRect(self.rect(), bg)
        elif self._hovered:
            bg = QColor("#c42b1c") if is_close else (
                QColor(255, 255, 255, 22) if self._dark else QColor(0, 0, 0, 15)
            )
            painter.fillRect(self.rect(), bg)

        if is_close and (self._hovered or pressed):
            fg = QColor(255, 255, 255)
        else:
            fg = QColor(238, 238, 242) if self._dark else QColor(32, 32, 36)
        painter.setPen(QPen(fg, 1.15, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
        painter.setBrush(Qt.BrushStyle.NoBrush)

        cx = self.width() / 2.0
        cy = self.height() / 2.0
        if self._role == "minimize":
            painter.drawLine(QPointF(cx - 5.0, cy), QPointF(cx + 5.0, cy))
        elif self._role == "maximize":
            if self._maximized:
                front = QRectF(cx - 4.5, cy - 2.5, 7.5, 7.5)
                painter.drawRect(front)
                painter.drawLine(QPointF(cx - 2.5, cy - 4.5), QPointF(cx + 5.0, cy - 4.5))
                painter.drawLine(QPointF(cx + 5.0, cy - 4.5), QPointF(cx + 5.0, cy + 3.0))
                painter.drawLine(QPointF(cx - 2.5, cy - 4.5), QPointF(cx - 2.5, cy - 2.5))
                painter.drawLine(QPointF(cx + 3.0, cy + 3.0), QPointF(cx + 5.0, cy + 3.0))
            else:
                painter.drawRect(QRectF(cx - 4.5, cy - 4.5, 9.0, 9.0))
        elif self._role == "close":
            painter.drawLine(QPointF(cx - 4.5, cy - 4.5), QPointF(cx + 4.5, cy + 4.5))
            painter.drawLine(QPointF(cx + 4.5, cy - 4.5), QPointF(cx - 4.5, cy + 4.5))
        painter.end()


class WindowCaptionBar(QWidget):
    """Windows 无顶栏设置窗口右侧顶部的极简窗口控制栏（与内容区同底色无分隔线）。"""

    def __init__(self, target_window: QWidget, parent=None):
        super().__init__(parent)
        self.setObjectName("settings_window_caption_bar")
        self.setFixedHeight(32)
        self._target = target_window
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addStretch(1)

        self.btn_minimize = _WindowCaptionButton("minimize", self)
        self.btn_minimize.setObjectName("btn_window_minimize")
        self.btn_minimize.setToolTip("最小化")
        self.btn_minimize.clicked.connect(target_window.showMinimized)

        self.btn_maximize = _WindowCaptionButton("maximize", self)
        self.btn_maximize.setObjectName("btn_window_maximize")
        self.btn_maximize.setToolTip("最大化")
        self.btn_maximize.clicked.connect(self._toggle_maximize)

        self.btn_close = _WindowCaptionButton("close", self)
        self.btn_close.setObjectName("btn_window_close")
        self.btn_close.setToolTip("关闭")
        self.btn_close.clicked.connect(target_window.close)

        for button in (self.btn_minimize, self.btn_maximize, self.btn_close):
            layout.addWidget(button)

    def _toggle_maximize(self):
        if self._target.isMaximized():
            self._target.showNormal()
        else:
            self._target.showMaximized()

    def set_theme(self, dark: bool):
        for button in (self.btn_minimize, self.btn_maximize, self.btn_close):
            button.set_theme(dark)

    def sync_window_state(self):
        self.btn_maximize.set_maximized(self._target.isMaximized())

    def contains_button_at(self, pos) -> bool:
        return any(button.geometry().contains(pos) for button in (self.btn_minimize, self.btn_maximize, self.btn_close))


class HideTimeChip(QWidget):
    """跑道形定时隐藏时间卡片：右侧圆形叉号按钮同心嵌入右半圆内（留 3px 匀称边距）。"""

    remove_requested = Signal(str)
    _HEIGHT = 26
    _LEFT_PAD = 11
    _TEXT_CLOSE_GAP = 6
    _CLOSE_SIZE = 20
    _CLOSE_MARGIN = 3

    def __init__(self, time_text: str, parent=None):
        super().__init__(parent)
        self._time_text = str(time_text)
        self._dark = False
        self._close_hovered = False
        self._close_pressed = False
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setFixedHeight(self._HEIGHT)
        self.setAccessibleName(f"定时隐藏 {self._time_text}")
        self.setToolTip(f"点击右侧 × 移除 {self._time_text}")
        self._update_size()

    @property
    def time_text(self) -> str:
        return self._time_text

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        self.update()

    def _update_size(self):
        text_w = self.fontMetrics().horizontalAdvance(self._time_text)
        width = self._LEFT_PAD + text_w + self._TEXT_CLOSE_GAP + self._CLOSE_SIZE + self._CLOSE_MARGIN
        self.setFixedWidth(max(72, width))

    def sizeHint(self) -> QSize:
        text_w = self.fontMetrics().horizontalAdvance(self._time_text)
        width = self._LEFT_PAD + text_w + self._TEXT_CLOSE_GAP + self._CLOSE_SIZE + self._CLOSE_MARGIN
        return QSize(max(72, width), self._HEIGHT)

    def delete_rect(self) -> QRectF:
        x = self.width() - self._CLOSE_MARGIN - self._CLOSE_SIZE
        y = (self.height() - self._CLOSE_SIZE) / 2.0
        return QRectF(x, y, float(self._CLOSE_SIZE), float(self._CLOSE_SIZE))

    def _hit_close(self, pos: QPointF) -> bool:
        rect = self.delete_rect()
        center = rect.center()
        dx = pos.x() - center.x()
        dy = pos.y() - center.y()
        radius = rect.width() / 2.0
        return dx * dx + dy * dy <= radius * radius

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if not self.isEnabled():
            painter.setOpacity(0.45)

        pill = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        radius = pill.height() / 2.0
        if self._dark:
            bg = QColor(255, 255, 255, 26)
            border = QColor(255, 255, 255, 42)
            fg = QColor(242, 242, 247)
            close_bg = QColor(255, 255, 255, 32)
            close_hover = QColor(255, 92, 92, 165)
            close_press = QColor(220, 60, 60, 210)
            cross_fg = QColor(242, 242, 247)
        else:
            bg = QColor(0, 0, 0, 14)
            border = QColor(0, 0, 0, 24)
            fg = QColor(28, 28, 30)
            close_bg = QColor(0, 0, 0, 22)
            close_hover = QColor(225, 62, 56, 200)
            close_press = QColor(195, 45, 40, 230)
            cross_fg = QColor(60, 60, 67)

        painter.setPen(QPen(border, 1.0))
        painter.setBrush(bg)
        painter.drawRoundedRect(pill, radius, radius)

        circle = self.delete_rect()
        if self.isEnabled() and self._close_pressed:
            btn_fill = close_press
            cross_color = QColor(Qt.GlobalColor.white)
        elif self.isEnabled() and self._close_hovered:
            btn_fill = close_hover
            cross_color = QColor(Qt.GlobalColor.white)
        else:
            btn_fill = close_bg
            cross_color = cross_fg
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(btn_fill)
        painter.drawEllipse(circle)

        center = circle.center()
        arm = 3.2
        painter.setPen(QPen(cross_color, 1.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        painter.drawLine(center + QPointF(-arm, -arm), center + QPointF(arm, arm))
        painter.drawLine(center + QPointF(-arm, arm), center + QPointF(arm, -arm))

        text_rect = QRectF(
            float(self._LEFT_PAD),
            0.0,
            max(0.0, circle.left() - float(self._LEFT_PAD) - float(self._TEXT_CLOSE_GAP) + 2.0),
            float(self.height()),
        )
        painter.setFont(self.font())
        painter.setPen(fg)
        painter.drawText(text_rect, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, self._time_text)
        painter.end()

    def mouseMoveEvent(self, event):
        hovered = self.isEnabled() and self._hit_close(event.position())
        if hovered != self._close_hovered:
            self._close_hovered = hovered
            self.setCursor(Qt.CursorShape.PointingHandCursor if hovered else Qt.CursorShape.ArrowCursor)
            self.update()
        super().mouseMoveEvent(event)

    def leaveEvent(self, event):
        self._close_hovered = False
        self._close_pressed = False
        self.unsetCursor()
        self.update()
        super().leaveEvent(event)

    def mousePressEvent(self, event):
        if self.isEnabled() and event.button() == Qt.MouseButton.LeftButton and self._hit_close(event.position()):
            self._close_pressed = True
            self.update()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if self._close_pressed:
            fire = self.isEnabled() and event.button() == Qt.MouseButton.LeftButton and self._hit_close(event.position())
            self._close_pressed = False
            self.update()
            event.accept()
            if fire:
                self.remove_requested.emit(self._time_text)
            return
        super().mouseReleaseEvent(event)

    def keyPressEvent(self, event):
        if self.isEnabled() and event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            self.remove_requested.emit(self._time_text)
            event.accept()
            return
        super().keyPressEvent(event)


class HideTimeChipBar(QWidget):
    """横向排列最多 3 个跑道形定时隐藏时间卡片。"""

    remove_requested = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._times: list[str] = []
        self._chips: list[HideTimeChip] = []
        self._dark = False
        self._layout = QHBoxLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)
        self._layout.setSpacing(6)
        self._layout.addStretch(1)
        self.setFixedHeight(HideTimeChip._HEIGHT)

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        for chip in self._chips:
            chip.set_theme(self._dark)

    def times(self) -> list[str]:
        return list(self._times)

    def chips(self) -> list[HideTimeChip]:
        return list(self._chips)

    def set_times(self, times):
        normalized = [str(item) for item in (times or [])]
        if normalized == self._times:
            return
        self._times = normalized
        for chip in self._chips:
            self._layout.removeWidget(chip)
            chip.deleteLater()
        self._chips = []
        for idx, text in enumerate(self._times):
            chip = HideTimeChip(text, self)
            chip.set_theme(self._dark)
            chip.remove_requested.connect(self.remove_requested)
            self._layout.insertWidget(idx, chip)
            self._chips.append(chip)


class PillToggleButton(QPushButton):
    """跑道形双态切换按钮，明确区分未激活、悬停、激活三种视觉状态。"""

    _HEIGHT = 26
    _MIN_WIDTH = 54
    _H_PADDING = 12

    def __init__(self, text="自动", parent=None):
        if isinstance(text, QWidget):
            parent, text = text, "自动"
        super().__init__(text, parent)
        self._dark = False
        self._hovered = False
        self.setCheckable(True)
        self.setAutoDefault(False)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.setMouseTracking(True)
        self.set_theme(False)

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        self.update()

    def visual_state(self) -> str:
        hovered = self._hovered or self.underMouse()
        if self.isChecked():
            return "active_hover" if hovered else "active"
        return "hover" if hovered else "inactive"

    def sizeHint(self) -> QSize:
        width = max(self._MIN_WIDTH, self.fontMetrics().horizontalAdvance(self.text()) + self._H_PADDING * 2)
        return QSize(width, self._HEIGHT)

    def minimumSizeHint(self) -> QSize:
        return self.sizeHint()

    def enterEvent(self, event):
        self._hovered = True
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._hovered = False
        self.update()
        super().leaveEvent(event)

    def event(self, event):
        if event.type() == QEvent.Type.HoverEnter:
            self._hovered = True
            self.update()
        elif event.type() == QEvent.Type.HoverLeave:
            self._hovered = False
            self.update()
        return super().event(event)

    def paintEvent(self, _event):
        from stockwidget.ui.controls.style import accent_color, contrast_text

        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if not self.isEnabled():
            painter.setOpacity(0.45)

        accent = accent_color()
        state = self.visual_state()
        rect = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        radius = rect.height() / 2.0

        if state in ("active", "active_hover"):
            fill = (
                accent.lighter(112) if (state == "active_hover" and self._dark)
                else accent.darker(108) if state == "active_hover"
                else QColor(accent)
            )
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(fill)
            text_color = contrast_text(fill)
            weight = QFont.Weight.Medium
        elif state == "hover":
            fill = QColor(accent)
            fill.setAlphaF(0.24 if self._dark else 0.14)
            border = QColor(accent)
            border.setAlphaF(0.62 if self._dark else 0.48)
            painter.setPen(QPen(border, 1.0))
            painter.setBrush(fill)
            text_color = QColor("#FFFFFF") if self._dark else accent.darker(115)
            weight = QFont.Weight.Normal
        else:
            fill = QColor(255, 255, 255, 22) if self._dark else QColor(0, 0, 0, 15)
            border = QColor(255, 255, 255, 38) if self._dark else QColor(0, 0, 0, 32)
            painter.setPen(QPen(border, 1.0))
            painter.setBrush(fill)
            text_color = QColor("#EEEEEE") if self._dark else QColor("#202020")
            weight = QFont.Weight.Normal

        painter.drawRoundedRect(rect, radius, radius)
        font = QFont(self.font())
        font.setWeight(weight)
        painter.setFont(font)
        painter.setPen(text_color)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, self.text())
        painter.end()


class StatusDot(QWidget):
    """用于展示版本或证券数据状态的实心小圆点（绿/黄/红）。"""

    _COLORS = {
        "green": "#34C759",
        "yellow": "#F5A623",
        "red": "#FF3B30",
    }

    def __init__(self, parent=None):
        super().__init__(parent)
        self._status = "yellow"
        self.setFixedSize(12, 12)

    @property
    def status(self) -> str:
        return self._status

    def set_status(self, status: str, tooltip: str = "") -> None:
        normalized = status if status in self._COLORS else "yellow"
        changed = normalized != self._status
        self._status = normalized
        if tooltip is not None:
            self.setToolTip(tooltip)
            if tooltip:
                self.setAccessibleName(tooltip)
        if changed:
            self.update()

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(self._COLORS[self._status]))
        diameter = 8.0
        x = (self.width() - diameter) / 2.0
        y = (self.height() - diameter) / 2.0
        painter.drawEllipse(QRectF(x, y, diameter, diameter))
        painter.end()


class _RoundedAppIconTile(QWidget):
    """圆角方形应用图标容器，用于更新检查弹窗左上角。"""

    def __init__(self, icon: QIcon, *, dark: bool = False, parent=None):
        super().__init__(parent)
        self._icon = icon
        self._dark = bool(dark)
        self.setFixedSize(56, 56)

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        tile = QRectF(0.5, 0.5, self.width() - 1.0, self.height() - 1.0)
        bg = QColor("#3A3A3C") if self._dark else QColor("#FFFFFF")
        border = QColor(255, 255, 255, 36) if self._dark else QColor(0, 0, 0, 22)
        painter.setPen(QPen(border, 1.0))
        painter.setBrush(bg)
        painter.drawRoundedRect(tile, 13.0, 13.0)
        if not self._icon.isNull():
            icon_size = 42
            ratio = max(1.0, self.devicePixelRatioF())
            pixmap = self._icon.pixmap(QSize(icon_size, icon_size), ratio)
            x = (self.width() - icon_size) / 2.0
            y = (self.height() - icon_size) / 2.0
            painter.drawPixmap(QRectF(x, y, icon_size, icon_size), pixmap, QRectF(pixmap.rect()))
        painter.end()


class UpdateCheckDialog(QDialog):
    """现代圆角卡片风格的检查更新结果弹窗。"""

    def __init__(
        self,
        parent=None,
        *,
        has_update: bool,
        current_version: str,
        latest_version: str | None = None,
        error: str = "",
        state: str = "idle",
        supported: bool = False,
        download_url: str = "",
        icon: QIcon | None = None,
        dark: bool = False,
    ):
        super().__init__(parent, Qt.Dialog | Qt.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setModal(True)
        self.action_chosen = "close"
        self.download_url = str(download_url or "")
        self._drag_offset: QPoint | None = None

        app = QApplication.instance()
        resolved_icon = icon if (icon is not None and not icon.isNull()) else (
            app.windowIcon() if app is not None else QIcon()
        )
        close_text = "关闭" if sys.platform == "win32" else "好"

        if has_update and latest_version:
            headline = "发现新版本！"
            if state == "ready":
                body = f"StockWidget {latest_version} 已下载完成（当前版本 {current_version}），可以立即重启安装。"
            elif supported:
                body = f"发现新版本 StockWidget {latest_version}（当前版本 {current_version}），是否立即下载并安装？"
            else:
                body = f"发现新版本 StockWidget {latest_version}（当前版本 {current_version}），可前往发布页下载更新。"
        elif latest_version:
            headline = "您使用的就是最新版！"
            body = f"StockWidget {current_version} 是当前的最新版本。"
        else:
            headline = "检查更新失败"
            body = error or "未获取到版本信息，请稍后重试。"

        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(0)

        card = QFrame(self)
        card.setObjectName("update_check_card")
        card.setFixedWidth(304)
        card_bg = "#2C2C2E" if dark else "#FFFFFF"
        card_border = "rgba(255, 255, 255, 0.14)" if dark else "rgba(0, 0, 0, 0.10)"
        title_fg = "#F5F5F7" if dark else "#1D1D1F"
        body_fg = "#D1D1D6" if dark else "#1D1D1F"
        accent_bg = "#0A84FF" if dark else "#007AFF"
        accent_hover = "#2997FF" if dark else "#0066D6"
        secondary_bg = "rgba(255, 255, 255, 0.12)" if dark else "rgba(0, 0, 0, 0.06)"
        secondary_hover = "rgba(255, 255, 255, 0.18)" if dark else "rgba(0, 0, 0, 0.11)"
        secondary_fg = "#F5F5F7" if dark else "#1D1D1F"

        card.setStyleSheet(
            f"""
            QFrame#update_check_card {{
                background-color: {card_bg};
                border: 1px solid {card_border};
                border-radius: 20px;
            }}
            QLabel#update_check_title {{
                color: {title_fg};
                font-size: 15px;
                font-weight: 700;
                background: transparent;
            }}
            QLabel#update_check_body {{
                color: {body_fg};
                font-size: 13px;
                background: transparent;
            }}
            QPushButton#update_check_primary {{
                background-color: {accent_bg};
                color: #FFFFFF;
                border: none;
                border-radius: 18px;
                font-size: 14px;
                font-weight: 600;
                padding: 0px 16px;
            }}
            QPushButton#update_check_primary:hover {{
                background-color: {accent_hover};
            }}
            QPushButton#update_check_secondary {{
                background-color: {secondary_bg};
                color: {secondary_fg};
                border: none;
                border-radius: 18px;
                font-size: 14px;
                font-weight: 500;
                padding: 0px 16px;
            }}
            QPushButton#update_check_secondary:hover {{
                background-color: {secondary_hover};
            }}
            """
        )

        layout = QVBoxLayout(card)
        layout.setContentsMargins(22, 22, 22, 20)
        layout.setSpacing(0)

        self.icon_label = _RoundedAppIconTile(resolved_icon, dark=dark, parent=card)
        layout.addWidget(self.icon_label, 0, Qt.AlignmentFlag.AlignLeft)
        layout.addSpacing(16)

        self.title_label = QLabel(headline, card)
        self.title_label.setObjectName("update_check_title")
        self.title_label.setWordWrap(True)
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        layout.addWidget(self.title_label)
        layout.addSpacing(8)

        self.message_label = QLabel(body, card)
        self.message_label.setObjectName("update_check_body")
        self.message_label.setWordWrap(True)
        self.message_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        layout.addWidget(self.message_label)
        layout.addSpacing(20)

        buttons_row = QHBoxLayout()
        buttons_row.setContentsMargins(0, 0, 0, 0)
        buttons_row.setSpacing(10)

        self.btn_update_now = None
        if has_update and latest_version:
            self.btn_update_now = QPushButton("立即更新", card)
            self.btn_update_now.setObjectName("update_check_primary")
            self.btn_update_now.setFixedHeight(36)
            self.btn_update_now.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_update_now.setDefault(True)
            self.btn_update_now.clicked.connect(self._accept_update)
            buttons_row.addWidget(self.btn_update_now, 1)

            self.btn_close = QPushButton(close_text, card)
            self.btn_close.setObjectName("update_check_secondary")
            self.btn_close.setFixedHeight(36)
            self.btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_close.clicked.connect(self.reject)
            buttons_row.addWidget(self.btn_close, 1)
        else:
            self.btn_close = QPushButton(close_text, card)
            self.btn_close.setObjectName("update_check_primary")
            self.btn_close.setFixedHeight(36)
            self.btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_close.setDefault(True)
            self.btn_close.clicked.connect(self.reject)
            buttons_row.addWidget(self.btn_close, 1)

        layout.addLayout(buttons_row)
        root.addWidget(card)
        self.adjustSize()
        self._center_on_parent()

    def _accept_update(self):
        self.action_chosen = "update"
        self.accept()

    def _center_on_parent(self):
        parent = self.parentWidget()
        if parent is None:
            return
        center = parent.frameGeometry().center()
        geo = self.frameGeometry()
        geo.moveCenter(center)
        self.move(geo.topLeft())

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_offset = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._drag_offset is not None and (event.buttons() & Qt.MouseButton.LeftButton):
            self.move(event.globalPosition().toPoint() - self._drag_offset)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self._drag_offset = None
        super().mouseReleaseEvent(event)
