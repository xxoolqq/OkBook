# -*- coding: utf-8 -*-
"""屏幕抓取与区域选择（PyQt6）。

流程：抓取光标所在屏幕的整屏截图 → 全屏压暗遮罩上框选 → 按「物理像素/逻辑
像素」比例把选区换算回截图坐标并裁剪。

注意：抓屏发生在调用方隐藏主窗口之后，否则主窗口会出现在截图里。高分屏
（缩放 125%/150%）下截图是物理像素，而 Qt 控件坐标是逻辑像素，故必须做比例
换算，不能直接用选区矩形裁剪。
"""
from __future__ import annotations

from PyQt6.QtCore import QByteArray, QBuffer, QEventLoop, QIODevice, QPoint, QRect, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QCursor, QGuiApplication, QPainter, QPen, QPixmap
from PyQt6.QtWidgets import QWidget

# 选区最小边长（物理像素），小于此视为误触
_MIN_SIDE = 4


class RegionSelector(QWidget):
    """全屏遮罩选择窗：显示截图并压暗，拖拽框选，Esc 取消。"""

    selected = pyqtSignal(QRect)   # 选区（物理像素，可直接用于截图裁剪）
    canceled = pyqtSignal()

    def __init__(self, screenshot: QPixmap, screen):
        super().__init__(
            None,
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool,
        )
        self._shot = screenshot
        self._geo = screen.geometry()            # 逻辑像素
        # 物理/逻辑像素比（高分屏 >1）：用于把选区换算回截图坐标
        self._scale = screenshot.width() / max(1, self._geo.width())
        self._origin = QPoint()
        self._current = QPoint()
        self._selecting = False
        self.setGeometry(self._geo)
        self.setMouseTracking(True)
        self.setCursor(Qt.CursorShape.CrossCursor)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)

    # ---------------- 选区计算 ----------------
    def _logical_rect(self) -> QRect:
        return QRect(self._origin, self._current).normalized()

    def _physical_rect(self) -> QRect:
        r = self._logical_rect()
        s = self._scale
        return QRect(
            int(r.x() * s), int(r.y() * s),
            int(r.width() * s), int(r.height() * s),
        )

    # ---------------- 绘制 ----------------
    def paintEvent(self, event):  # noqa: N802 (Qt 命名)
        painter = QPainter(self)
        painter.drawPixmap(self.rect(), self._shot)      # 整屏（自动缩放）
        painter.fillRect(self.rect(), QColor(0, 0, 0, 120))   # 压暗
        rect = self._logical_rect()
        if self._selecting and not rect.isEmpty():
            # 选区内恢复原亮度
            painter.drawPixmap(rect, self._shot, self._physical_rect())
            painter.setPen(QPen(QColor("#409EFF"), 2))
            painter.drawRect(rect)

    # ---------------- 交互 ----------------
    def mousePressEvent(self, event):  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self._origin = event.position().toPoint()
            self._current = self._origin
            self._selecting = True
            self.update()

    def mouseMoveEvent(self, event):  # noqa: N802
        if self._selecting:
            self._current = event.position().toPoint()
            self.update()

    def mouseReleaseEvent(self, event):  # noqa: N802
        if event.button() != Qt.MouseButton.LeftButton or not self._selecting:
            return
        self._selecting = False
        rect = self._physical_rect()
        if rect.width() < _MIN_SIDE or rect.height() < _MIN_SIDE:
            self._emit_cancel()
            return
        self.selected.emit(rect)
        self.close()

    def keyPressEvent(self, event):  # noqa: N802
        if event.key() == Qt.Key.Key_Escape:
            self._emit_cancel()

    def _emit_cancel(self) -> None:
        self.canceled.emit()
        self.close()


def grab_screen_at_cursor() -> tuple[QPixmap, object]:
    """抓取光标所在屏幕的整屏截图（物理像素），返回 (截图, 所在屏幕)。"""
    screen = (QGuiApplication.screenAt(QCursor.pos())
              or QGuiApplication.primaryScreen())
    return screen.grabWindow(0), screen


def select_region() -> QPixmap | None:
    """抓屏并等待用户框选，返回选区的物理像素截图；取消返回 None。

    调用方应先隐藏主窗口再调用，否则主窗口会被抓进截图。
    """
    shot, screen = grab_screen_at_cursor()
    if shot.isNull():
        raise RuntimeError("屏幕抓取失败（Qt 平台插件或会话限制）")

    selector = RegionSelector(shot, screen)
    loop = QEventLoop()
    result: dict[str, QPixmap] = {}

    def on_selected(rect: QRect) -> None:
        result["pixmap"] = shot.copy(rect)
        loop.quit()

    selector.selected.connect(on_selected)
    selector.canceled.connect(loop.quit)
    selector.show()
    selector.raise_()
    selector.activateWindow()
    loop.exec()
    selector.close()
    return result.get("pixmap")


def pixmap_to_png_bytes(pixmap: QPixmap) -> bytes:
    """QPixmap → PNG 字节流（供识别后端读取）。"""
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    pixmap.save(buffer, "PNG")
    buffer.close()
    return bytes(data)
