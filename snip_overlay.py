"""Fullscreen High-DPI formula snipping overlay and click-through corner toast."""

from __future__ import annotations

import io
from typing import Optional

from PIL import Image
from PyQt5.QtCore import QBuffer, QIODevice, QPoint, QRect, QTimer, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QCursor, QFont, QGuiApplication, QPainter, QPen, QPixmap
from PyQt5.QtWidgets import QLabel, QVBoxLayout, QWidget


def _get_screen_at_cursor():
    """Return the QScreen containing the cursor, compatible with Qt 5.9+."""
    pos = QCursor.pos()
    if hasattr(QGuiApplication, "screenAt"):
        scr = QGuiApplication.screenAt(pos)
        if scr is not None:
            return scr
    for scr in QGuiApplication.screens():
        if scr.geometry().contains(pos):
            return scr
    return QGuiApplication.primaryScreen()


def _text_width(fm, text: str) -> int:
    """Return pixel width of text, compatible with Qt 5.9+."""
    if hasattr(fm, "horizontalAdvance"):
        return fm.horizontalAdvance(text)
    return fm.width(text)


class CornerToast(QWidget):
    """Non-intrusive, click-through toast notification in the bottom-right corner."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowFlags(
            Qt.Tool
            | Qt.FramelessWindowHint
            | Qt.WindowStaysOnTopHint
            | Qt.WindowDoesNotAcceptFocus
            | Qt.WindowTransparentForInput
        )
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self._label = QLabel(self)
        self._label.setWordWrap(True)
        self._label.setMaximumWidth(420)
        self._label.setStyleSheet(
            """
            QLabel {
                background-color: rgba(15, 23, 42, 232);
                color: #F8FAFC;
                border: 1px solid rgba(96, 165, 250, 140);
                border-radius: 10px;
                padding: 10px 16px;
                font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                font-size: 13px;
                font-weight: 500;
            }
            """
        )
        layout.addWidget(self._label)

        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self.hide)

    def show_message(self, text: str, duration_ms: int = 1800, is_error: bool = False) -> None:
        border_col = "rgba(248, 113, 113, 180)" if is_error else "rgba(96, 165, 250, 150)"
        self._label.setStyleSheet(
            f"""
            QLabel {{
                background-color: rgba(15, 23, 42, 232);
                color: #F8FAFC;
                border: 1px solid {border_col};
                border-radius: 10px;
                padding: 10px 16px;
                font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                font-size: 13px;
                font-weight: 500;
            }}
            """
        )
        self._label.setText(text)
        self.adjustSize()

        screen = _get_screen_at_cursor()
        if screen is not None:
            geo = screen.availableGeometry()
            self.move(geo.right() - self.width() - 20, geo.bottom() - self.height() - 20)
        self.show()
        self.raise_()
        if duration_ms > 0:
            self._hide_timer.start(duration_ms)


class SnipOverlay(QWidget):
    """Fullscreen snipping overlay for capturing any on-screen formula."""

    captured = pyqtSignal(object)  # PIL.Image.Image
    cancelled = pyqtSignal()

    def __init__(self) -> None:
        super().__init__(None)
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self.setCursor(Qt.CrossCursor)
        self.setMouseTracking(True)

        screen = _get_screen_at_cursor()
        assert screen is not None
        self._screen_geo = screen.geometry()
        self._pixmap: QPixmap = screen.grabWindow(0)

        self._dragging = False
        self._start = QPoint()
        self._end = QPoint()

        self.setGeometry(self._screen_geo)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.activateWindow()
        self.raise_()
        self.setFocus()

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key_Escape:
            self.close()
            self.cancelled.emit()
            return
        super().keyPressEvent(event)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.RightButton:
            self.close()
            self.cancelled.emit()
            return
        if event.button() == Qt.LeftButton:
            self._dragging = True
            self._start = event.pos()
            self._end = event.pos()
            self.update()

    def mouseMoveEvent(self, event) -> None:
        if self._dragging:
            self._end = event.pos()
            self.update()

    def mouseReleaseEvent(self, event) -> None:
        if event.button() != Qt.LeftButton or not self._dragging:
            return
        self._dragging = False
        self._end = event.pos()
        rect = QRect(self._start, self._end).normalized()
        self.close()

        if rect.width() < 8 or rect.height() < 8:
            self.cancelled.emit()
            return

        dpr = self._pixmap.devicePixelRatio() or 1.0
        phys_rect = QRect(
            int(round(rect.x() * dpr)),
            int(round(rect.y() * dpr)),
            int(round(rect.width() * dpr)),
            int(round(rect.height() * dpr)),
        ).intersected(self._pixmap.rect())

        if phys_rect.width() < 4 or phys_rect.height() < 4:
            self.cancelled.emit()
            return

        cropped = self._pixmap.copy(phys_rect)
        qbuf = QBuffer()
        qbuf.open(QIODevice.WriteOnly)
        cropped.save(qbuf, "PNG")
        pil_img = Image.open(io.BytesIO(bytes(qbuf.data()))).convert("RGB")
        self.captured.emit(pil_img)

    def paintEvent(self, event) -> None:
        painter = QPainter(self)
        painter.drawPixmap(self.rect(), self._pixmap)

        # Dimmed backdrop
        painter.fillRect(self.rect(), QColor(0, 0, 0, 110))

        # Top instruction pill
        hint = "拖拽框选任意公式，松开即静默识别并复制 MathType 源码（ESC / 右键取消）"
        painter.setFont(QFont("Microsoft YaHei UI", 11, QFont.Bold))
        fm = painter.fontMetrics()
        tw = _text_width(fm, hint) + 32
        th = fm.height() + 16
        tx = max(16, (self.width() - tw) // 2)
        painter.setBrush(QColor(15, 23, 42, 220))
        painter.setPen(QPen(QColor(59, 130, 246), 1))
        painter.drawRoundedRect(tx, 18, tw, th, 8, 8)
        painter.setPen(QColor(248, 250, 252))
        painter.drawText(QRect(tx, 18, tw, th), Qt.AlignCenter, hint)

        if self._dragging or not self._start.isNull():
            sel = QRect(self._start, self._end).normalized()
            if sel.width() > 2 and sel.height() > 2:
                dpr = self._pixmap.devicePixelRatio() or 1.0
                src_rect = QRect(
                    int(round(sel.x() * dpr)),
                    int(round(sel.y() * dpr)),
                    int(round(sel.width() * dpr)),
                    int(round(sel.height() * dpr)),
                )
                painter.drawPixmap(sel, self._pixmap, src_rect)
                painter.setBrush(Qt.NoBrush)
                painter.setPen(QPen(QColor(37, 99, 235), 2))
                painter.drawRect(sel)

                dim_txt = f"{sel.width()} × {sel.height()}"
                painter.setFont(QFont("Consolas", 10))
                dw = _text_width(painter.fontMetrics(), dim_txt) + 14
                dh = painter.fontMetrics().height() + 6
                dy = max(0, sel.top() - dh - 4)
                painter.fillRect(sel.left(), dy, dw, dh, QColor(37, 99, 235, 230))
                painter.setPen(QColor(255, 255, 255))
                painter.drawText(QRect(sel.left(), dy, dw, dh), Qt.AlignCenter, dim_txt)
