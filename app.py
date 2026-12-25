"""WebMath2Word — 网页公式转 Word 论文排版 + 双击/截图抓取 MathType 源码 (PyQt5)."""

from __future__ import annotations

import ctypes
import ctypes.wintypes
import os
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Optional

from PyQt5.QtCore import QAbstractNativeEventFilter, QThread, QTimer, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPixmap
from PyQt5.QtWidgets import (
    QAction,
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QSystemTrayIcon,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from clipboard_win import (
    read_clipboard,
    send_ctrl_v,
    write_mathtype_clipboard,
    write_word_clipboard,
)
from local_bridge import LocalBridgeServer
from math_converter import (
    ConversionResult,
    DEFAULT_MATHTYPE_FORMAT,
    DEFAULT_RENDER_MODE,
    MathConverter,
    clean_latex_formula,
)
from ocr_engine import FormulaOCREngine
from snip_overlay import CornerToast, SnipOverlay

SAMPLE_TEXT = (
    r"If \(\mu=b_--\|\mathbf H\|_2\rho>0\), the disturbance-free projected updates "
    r"with \(0<a\leq1/b_+\) share a unique fixed point \(\boldsymbol\theta^*\). "
    r"For \(0\leq a_k\leq1/b_+\), the error \(E_k=\|\boldsymbol\theta_k-\boldsymbol\theta^*\|_2\) satisfies"
    "\n\n"
    r"$$E_{k+1} \leq \left(1 - a_k \mu\right) E_k + a_k \|\mathbf{w}_k\|_2$$"
)

MATHTYPE_FORMAT_LABELS = {
    "mathml": "MathML",
    "latex_raw": "纯 LaTeX",
    "latex_inline": "LaTeX ($...$)",
    "latex_display": r"LaTeX (\[...\])",
}

WM_HOTKEY = 0x0312
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
MOD_NOREPEAT = 0x4000
VK_M = 0x4D
VK_V = 0x56
VK_Q = 0x51


def create_app_icon() -> QIcon:
    """Render a crisp programmatic icon without external image files."""
    pix = QPixmap(64, 64)
    pix.fill(Qt.transparent)
    painter = QPainter(pix)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setBrush(QColor("#2563EB"))
    painter.setPen(Qt.NoPen)
    painter.drawRoundedRect(4, 4, 56, 56, 14, 14)

    painter.setPen(QColor("#FFFFFF"))
    font = QFont("Cambria Math", 28, QFont.Bold)
    painter.setFont(font)
    painter.drawText(pix.rect(), Qt.AlignCenter, "∑")
    painter.end()
    return QIcon(pix)


class HotkeyEventFilter(QAbstractNativeEventFilter):
    """Listen for Win32 WM_HOTKEY messages."""

    def __init__(self, on_hotkey) -> None:
        super().__init__()
        self._on_hotkey = on_hotkey

    def nativeEventFilter(self, event_type, message):
        if event_type == b"windows_generic_MSG" or event_type == "windows_generic_MSG":
            msg = ctypes.wintypes.MSG.from_address(int(message))
            if msg.message == WM_HOTKEY:
                hid = int(msg.wParam)
                QTimer.singleShot(0, lambda h=hid: self._safe_dispatch(h))
                return True, 0
        return False, 0

    def _safe_dispatch(self, hotkey_id: int) -> None:
        try:
            self._on_hotkey(hotkey_id)
        except Exception:
            pass


class OcrWorkerThread(QThread):
    """Run offline formula OCR in a background thread so GUI stays responsive."""

    finished_ocr = pyqtSignal(str, str)  # (tex, error)

    def __init__(self, engine: FormulaOCREngine, pil_img) -> None:
        super().__init__()
        self._engine = engine
        self._pil_img = pil_img

    def run(self) -> None:
        try:
            tex = self._engine.recognize(self._pil_img)
            self.finished_ocr.emit(tex, "")
        except Exception as exc:
            self.finished_ocr.emit("", str(exc))


class MainWindow(QMainWindow):
    _ocr_preload_signal = pyqtSignal(bool, str)
    _bridge_grab_signal = pyqtSignal(object, object)  # (payload_dict, result_holder_dict)

    def __init__(
        self,
        converter: MathConverter,
        ocr_engine: Optional[FormulaOCREngine] = None,
        enable_bridge: bool = True,
        preload_ocr: bool = False,
    ) -> None:
        super().__init__()
        self.converter = converter
        self.ocr_engine = ocr_engine or FormulaOCREngine()
        self._force_quit = False
        self._tray_notified = False
        self._ignore_next_clipboard = False
        self._last_result: Optional[ConversionResult] = None
        self._snip_overlay: Optional[SnipOverlay] = None
        self._ocr_thread: Optional[OcrWorkerThread] = None
        self._toast = CornerToast()
        self.bridge: Optional[LocalBridgeServer] = None
        self.snip_hotkey_label = "Alt+Q"

        self.setWindowTitle("WebMath2Word — 网页公式转 Word 排版 & MathType 源码抓取")
        self.resize(1040, 700)
        self.setWindowIcon(create_app_icon())

        self._debounce_timer = QTimer(self)
        self._debounce_timer.setSingleShot(True)
        self._debounce_timer.setInterval(150)
        self._debounce_timer.timeout.connect(self._on_clipboard_debounced)

        self._idle_reclaim_timer = QTimer(self)
        self._idle_reclaim_timer.setInterval(30_000)
        self._idle_reclaim_timer.timeout.connect(self._on_idle_reclaim)
        self._idle_reclaim_timer.start()

        self._ocr_preload_signal.connect(self._on_ocr_preload_done, Qt.QueuedConnection)
        self._bridge_grab_signal.connect(self._on_bridge_grab_on_main, Qt.QueuedConnection)

        self._build_ui()
        self._apply_styles()
        self._setup_tray()
        self._setup_clipboard_watcher()
        self._register_hotkeys()

        if enable_bridge:
            self._start_bridge()
        if preload_ocr:
            self.ocr_engine.preload_async(
                lambda ok, err: self._ocr_preload_signal.emit(ok, err or "")
            )

    def _build_ui(self) -> None:
        root = QWidget(self)
        self.setCentralWidget(root)
        outer = QVBoxLayout(root)
        outer.setContentsMargins(12, 12, 12, 12)
        outer.setSpacing(8)

        self.tabs = QTabWidget(self)
        outer.addWidget(self.tabs)

        # ==============================================================
        # Tab 1: Word 论文排版 (preserved cleanly)
        # ==============================================================
        tab1 = QWidget()
        main_layout = QVBoxLayout(tab1)
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(12)

        top_card = QFrame()
        top_card.setObjectName("Card")
        top_layout = QVBoxLayout(top_card)
        top_layout.setContentsMargins(14, 12, 14, 12)
        top_layout.setSpacing(8)

        toggles_row = QHBoxLayout()
        lbl_mode = QLabel("渲染模式：")
        lbl_mode.setStyleSheet("font-weight: 600; background: transparent;")
        self.combo_mode = QComboBox()
        self.combo_mode.addItem("论文纯文字模式（行内不撑行距，推荐）", "hybrid_text")
        self.combo_mode.addItem("强制全纯文字模式（零公式框）", "all_text")
        self.combo_mode.addItem("全部 Word 原生公式（OMML）", "omml")
        self.combo_mode.currentIndexChanged.connect(self._on_mode_changed)

        self.chk_auto_watch = QCheckBox("自动监听剪贴板（复制后直接到 Word 按 Ctrl+V）")
        self.chk_auto_watch.setChecked(True)
        self.chk_parse_md = QCheckBox("解析 Markdown 格式")
        self.chk_parse_md.setChecked(True)
        toggles_row.addWidget(lbl_mode)
        toggles_row.addWidget(self.combo_mode)
        toggles_row.addSpacing(14)
        toggles_row.addWidget(self.chk_auto_watch)
        toggles_row.addSpacing(10)
        toggles_row.addWidget(self.chk_parse_md)
        toggles_row.addStretch()
        top_layout.addLayout(toggles_row)

        status_row = QHBoxLayout()
        self.lbl_status = QLabel("就绪：等待复制含公式的内容，或在下方粘贴后点击转换。")
        self.lbl_status.setObjectName("StatusLabel")
        self.lbl_status.setWordWrap(True)
        self.lbl_shortcuts = QLabel("快捷键：Ctrl+Shift+M 转换 ｜ Ctrl+Alt+V 转换并粘贴 ｜ Alt+Q 截图识公式")
        self.lbl_shortcuts.setObjectName("HintLabel")
        status_row.addWidget(self.lbl_status, 1)
        status_row.addWidget(self.lbl_shortcuts)
        top_layout.addLayout(status_row)

        main_layout.addWidget(top_card)

        splitter = QSplitter(Qt.Horizontal)

        left_card = QFrame()
        left_card.setObjectName("Card")
        left_layout = QVBoxLayout(left_card)
        left_layout.setContentsMargins(12, 12, 12, 12)
        left_layout.setSpacing(8)

        left_header = QHBoxLayout()
        left_title = QLabel("输入文本 / LaTeX 源码")
        left_title.setObjectName("SectionTitle")
        btn_read_clip = QPushButton("从剪贴板读取")
        btn_read_clip.clicked.connect(self.load_from_clipboard)
        btn_sample = QPushButton("填入示例")
        btn_sample.clicked.connect(self.fill_sample)
        btn_clear = QPushButton("清空")
        btn_clear.clicked.connect(self.clear_editor)

        left_header.addWidget(left_title)
        left_header.addStretch()
        left_header.addWidget(btn_read_clip)
        left_header.addWidget(btn_sample)
        left_header.addWidget(btn_clear)
        left_layout.addLayout(left_header)

        self.editor = QPlainTextEdit()
        self.editor.setPlaceholderText(
            "在此粘贴从网页（ChatGPT / Gemini / 知乎 / 博客等）复制的含公式文本，\n"
            r"例如：If \(\mu=b_--\|\mathbf H\|_2\rho>0\) ... 或 $$E=mc^2$$"
        )
        self.editor.setFont(QFont("Consolas", 10))
        left_layout.addWidget(self.editor)

        right_card = QFrame()
        right_card.setObjectName("Card")
        right_layout = QVBoxLayout(right_card)
        right_layout.setContentsMargins(12, 12, 12, 12)
        right_layout.setSpacing(8)

        right_title = QLabel("公式识别与转换状态")
        right_title.setObjectName("SectionTitle")
        right_layout.addWidget(right_title)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["#", "类型", "输出方式", "LaTeX 公式", "状态"])
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.Stretch)
        header.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        right_layout.addWidget(self.table)

        splitter.addWidget(left_card)
        splitter.addWidget(right_card)
        splitter.setSizes([520, 460])
        main_layout.addWidget(splitter, 1)

        action_row = QHBoxLayout()
        action_row.setSpacing(10)

        self.btn_convert = QPushButton("转换并复制到剪贴板（粘贴到 Word）")
        self.btn_convert.setObjectName("PrimaryBtn")
        self.btn_convert.clicked.connect(self.convert_editor_to_clipboard)

        self.btn_export = QPushButton("导出为 Word 文档 (.docx)")
        self.btn_export.clicked.connect(self.export_docx)

        self.btn_tray = QPushButton("最小化到托盘")
        self.btn_tray.clicked.connect(self.hide_to_tray)

        action_row.addWidget(self.btn_convert, 2)
        action_row.addWidget(self.btn_export, 1)
        action_row.addWidget(self.btn_tray)
        main_layout.addLayout(action_row)

        self.tabs.addTab(tab1, "网页公式 → Word 论文排版")

        # ==============================================================
        # Tab 2: 公式抓取 → MathType 源码 (网页双击 + Alt+Q 截图)
        # ==============================================================
        tab2 = QWidget()
        t2_layout = QVBoxLayout(tab2)
        t2_layout.setContentsMargins(10, 10, 10, 10)
        t2_layout.setSpacing(12)

        mt_top_card = QFrame()
        mt_top_card.setObjectName("Card")
        mt_top_layout = QVBoxLayout(mt_top_card)
        mt_top_layout.setContentsMargins(14, 12, 14, 12)
        mt_top_layout.setSpacing(10)

        mt_ctrl_row = QHBoxLayout()
        lbl_mt_fmt = QLabel("MathType 源码格式：")
        lbl_mt_fmt.setStyleSheet("font-weight: 600; background: transparent;")
        self.combo_mt_format = QComboBox()
        self.combo_mt_format.addItem("MathML（贴进 MathType 6.9 零报错，推荐）", "mathml")
        self.combo_mt_format.addItem("LaTeX 纯源码", "latex_raw")
        self.combo_mt_format.addItem("LaTeX 行内 ($...$)", "latex_inline")
        self.combo_mt_format.addItem(r"LaTeX 行间 (\[...\])", "latex_display")

        self.btn_snip = QPushButton("📷 框选截图识别公式 (Alt+Q)")
        self.btn_snip.setObjectName("PrimaryBtn")
        self.btn_snip.clicked.connect(self.start_screen_snip)

        self.btn_open_ext = QPushButton("🧩 打开浏览器插件文件夹")
        self.btn_open_ext.clicked.connect(self.open_extension_folder)

        mt_ctrl_row.addWidget(lbl_mt_fmt)
        mt_ctrl_row.addWidget(self.combo_mt_format)
        mt_ctrl_row.addStretch()
        mt_ctrl_row.addWidget(self.btn_snip)
        mt_ctrl_row.addWidget(self.btn_open_ext)
        mt_top_layout.addLayout(mt_ctrl_row)

        mt_info_row = QHBoxLayout()
        self.lbl_bridge_status = QLabel("本地桥接：127.0.0.1:17892 未启动")
        self.lbl_bridge_status.setObjectName("StatusLabel")
        self.lbl_ocr_status = QLabel("离线公式 OCR：省内存待机（按 Alt+Q 时自动加载，闲置 3 分钟自动释放）")
        self.lbl_ocr_status.setObjectName("HintLabel")
        mt_info_row.addWidget(self.lbl_bridge_status, 1)
        mt_info_row.addWidget(self.lbl_ocr_status)
        mt_top_layout.addLayout(mt_info_row)

        ext_hint = QLabel(
            "浏览器插件安装（Chrome / Edge 一次配置）：打开扩展管理页（chrome://extensions 或 edge://extensions）→ "
            "开启右上角「开发者模式」→ 点击「加载已解压的扩展程序」→ 选择本工具的 browser_extension 文件夹。"
            "之后在任意网页双击公式，或在 PDF/PPT/软件中按 Alt+Q 框选截图，源码自动静默复制到剪贴板！"
        )
        ext_hint.setObjectName("HintLabel")
        ext_hint.setWordWrap(True)
        mt_top_layout.addWidget(ext_hint)
        t2_layout.addWidget(mt_top_card)

        # History table
        hist_card = QFrame()
        hist_card.setObjectName("Card")
        hist_layout = QVBoxLayout(hist_card)
        hist_layout.setContentsMargins(12, 12, 12, 12)
        hist_layout.setSpacing(8)

        hist_hdr = QHBoxLayout()
        hist_title = QLabel("抓取历史记录（已静默写入剪贴板，可直接到 MathType 窗口按 Ctrl+V）")
        hist_title.setObjectName("SectionTitle")
        btn_clear_hist = QPushButton("清空历史")
        btn_clear_hist.clicked.connect(lambda: self.history_table.setRowCount(0))
        hist_hdr.addWidget(hist_title)
        hist_hdr.addStretch()
        hist_hdr.addWidget(btn_clear_hist)
        hist_layout.addLayout(hist_hdr)

        self.history_table = QTableWidget(0, 5)
        self.history_table.setHorizontalHeaderLabels(["时间", "来源", "格式", "LaTeX 源码", "操作"])
        hh = self.history_table.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(3, QHeaderView.Stretch)
        hh.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.history_table.verticalHeader().setVisible(False)
        self.history_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.history_table.setSelectionBehavior(QTableWidget.SelectRows)
        self.history_table.cellClicked.connect(self._on_history_row_clicked)
        hist_layout.addWidget(self.history_table, 1)

        # Bottom preview + quick re-copy
        prev_lbl = QLabel("最近抓取的 LaTeX 源码（可微调后重新复制）：")
        prev_lbl.setStyleSheet("font-weight: 600; background: transparent;")
        hist_layout.addWidget(prev_lbl)

        self.mt_preview = QPlainTextEdit()
        self.mt_preview.setMaximumHeight(92)
        self.mt_preview.setFont(QFont("Consolas", 10))
        self.mt_preview.setPlaceholderText("双击网页公式或按 Alt+Q 框选截图后，这里会显示识别到的 LaTeX 源码...")
        hist_layout.addWidget(self.mt_preview)

        recopy_row = QHBoxLayout()
        btn_copy_mml = QPushButton("复制 MathML（推荐贴 MathType）")
        btn_copy_mml.setObjectName("PrimaryBtn")
        btn_copy_mml.clicked.connect(lambda: self._recopy_preview("mathml"))

        btn_copy_raw = QPushButton("复制纯 LaTeX")
        btn_copy_raw.clicked.connect(lambda: self._recopy_preview("latex_raw"))

        btn_copy_inl = QPushButton("复制 $...$")
        btn_copy_inl.clicked.connect(lambda: self._recopy_preview("latex_inline"))

        recopy_row.addWidget(btn_copy_mml)
        recopy_row.addWidget(btn_copy_raw)
        recopy_row.addWidget(btn_copy_inl)
        recopy_row.addStretch()
        hist_layout.addLayout(recopy_row)

        t2_layout.addWidget(hist_card, 1)
        self.tabs.addTab(tab2, "公式抓取 → MathType 源码")

    def _apply_styles(self) -> None:
        self.setStyleSheet(
            """
            QWidget {
                font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                font-size: 13px;
                color: #1E293B;
                background-color: #F8FAFC;
            }
            QFrame#Card {
                background-color: #FFFFFF;
                border: 1px solid #E2E8F0;
                border-radius: 10px;
            }
            QLabel#SectionTitle {
                font-weight: 600;
                font-size: 14px;
                color: #0F172A;
                background: transparent;
            }
            QLabel#StatusLabel {
                color: #1D4ED8;
                font-weight: 600;
                background-color: #EFF6FF;
                border: 1px solid #BFDBFE;
                border-radius: 6px;
                padding: 6px 10px;
            }
            QLabel#HintLabel {
                color: #64748B;
                font-size: 12px;
                background: transparent;
            }
            QPlainTextEdit, QTableWidget {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 6px;
            }
            QPushButton {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 6px;
                padding: 7px 14px;
            }
            QPushButton:hover {
                background-color: #F1F5F9;
                border-color: #94A3B8;
            }
            QPushButton#PrimaryBtn {
                background-color: #2563EB;
                color: #FFFFFF;
                border: none;
                font-weight: 600;
                padding: 9px 16px;
                font-size: 13px;
            }
            QPushButton#PrimaryBtn:hover {
                background-color: #1D4ED8;
            }
            QCheckBox {
                background: transparent;
            }
            """
        )

    def _setup_tray(self) -> None:
        self.tray = QSystemTrayIcon(create_app_icon(), self)
        self.tray.setToolTip("WebMath2Word — 网页公式转 Word & MathType 源码抓取")

        menu = QMenu(self)
        act_show = QAction("显示主窗口", self)
        act_show.triggered.connect(self.show_and_activate)

        self.act_tray_snip = QAction("📷 框选截图识别公式 (Alt+Q)", self)
        self.act_tray_snip.triggered.connect(self.start_screen_snip)

        self.act_tray_watch = QAction("自动监听剪贴板", self, checkable=True)
        self.act_tray_watch.setChecked(True)
        self.act_tray_watch.triggered.connect(self.chk_auto_watch.setChecked)
        self.chk_auto_watch.toggled.connect(self.act_tray_watch.setChecked)

        act_convert_now = QAction("立即转换当前剪贴板", self)
        act_convert_now.triggered.connect(lambda: self.convert_clipboard(auto=False))

        act_quit = QAction("退出", self)
        act_quit.triggered.connect(self.quit_app)

        menu.addAction(act_show)
        menu.addAction(self.act_tray_snip)
        menu.addAction(self.act_tray_watch)
        menu.addAction(act_convert_now)
        menu.addSeparator()
        menu.addAction(act_quit)

        self.tray.setContextMenu(menu)
        self.tray.activated.connect(self._on_tray_activated)
        self.tray.show()

    def _on_tray_activated(self, reason) -> None:
        if reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            self.show_and_activate()

    def show_and_activate(self) -> None:
        self.showNormal()
        self.activateWindow()
        self.raise_()

    def hide_to_tray(self) -> None:
        self.hide()
        if not self._tray_notified:
            self._tray_notified = True
            self.tray.showMessage(
                "WebMath2Word 已最小化到托盘",
                "网页双击公式或按 Alt+Q 框选截图即可静默复制 MathType 源码；复制段落可直接到 Word 按 Ctrl+V。",
                QSystemTrayIcon.Information,
                2500,
            )

    def closeEvent(self, event) -> None:
        if not self._force_quit and self.tray.isVisible():
            event.ignore()
            self.hide_to_tray()
            return
        self._cleanup()
        event.accept()

    def quit_app(self) -> None:
        self._force_quit = True
        self._cleanup()
        QApplication.quit()

    def _cleanup(self) -> None:
        self._idle_reclaim_timer.stop()
        self._unregister_hotkeys()
        if self.bridge is not None:
            self.bridge.stop()
            self.bridge = None
        if self._toast is not None:
            self._toast.close()
        self.converter.close()

    def _on_idle_reclaim(self) -> None:
        if self.ocr_engine.is_loaded and (self._ocr_thread is None or not self._ocr_thread.isRunning()):
            if self.ocr_engine.last_used_monotonic > 0.0 and (time.monotonic() - self.ocr_engine.last_used_monotonic) >= 180.0:
                if self.ocr_engine.unload():
                    self.lbl_ocr_status.setText("离线公式 OCR：省内存待机（已自动释放内存）")
        self.converter.worker.close_if_idle(300.0)

    # ------------------------------------------------------------------
    # Clipboard watching & global hotkeys
    # ------------------------------------------------------------------

    def _setup_clipboard_watcher(self) -> None:
        QApplication.clipboard().dataChanged.connect(self._on_clipboard_signal)

    def _on_clipboard_signal(self) -> None:
        if not self.chk_auto_watch.isChecked():
            return
        if self._ignore_next_clipboard:
            self._ignore_next_clipboard = False
            return
        self._debounce_timer.start()

    def _on_clipboard_debounced(self) -> None:
        if self.chk_auto_watch.isChecked():
            self.convert_clipboard(auto=True)

    def _register_hotkeys(self) -> None:
        self._hotkey_filter = HotkeyEventFilter(self._handle_hotkey)
        QApplication.instance().installNativeEventFilter(self._hotkey_filter)
        user32 = ctypes.windll.user32
        hwnd = int(self.winId())
        user32.RegisterHotKey(hwnd, 1, MOD_CONTROL | MOD_SHIFT | MOD_NOREPEAT, VK_M)
        user32.RegisterHotKey(hwnd, 2, MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, VK_V)
        if user32.RegisterHotKey(hwnd, 3, MOD_ALT | MOD_NOREPEAT, VK_Q):
            self.snip_hotkey_label = "Alt+Q"
        elif user32.RegisterHotKey(hwnd, 3, MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, VK_Q):
            self.snip_hotkey_label = "Ctrl+Alt+Q"
        else:
            self.snip_hotkey_label = "热键冲突(可点按钮)"
        self.btn_snip.setText(f"📷 框选截图识别公式 ({self.snip_hotkey_label})")
        self.act_tray_snip.setText(f"📷 框选截图识别公式 ({self.snip_hotkey_label})")
        self.lbl_shortcuts.setText(
            f"快捷键：Ctrl+Shift+M 转换 ｜ Ctrl+Alt+V 转换并粘贴 ｜ {self.snip_hotkey_label} 截图识公式"
        )

    def _unregister_hotkeys(self) -> None:
        try:
            user32 = ctypes.windll.user32
            hwnd = int(self.winId())
            user32.UnregisterHotKey(hwnd, 1)
            user32.UnregisterHotKey(hwnd, 2)
            user32.UnregisterHotKey(hwnd, 3)
        except Exception:
            pass

    def _handle_hotkey(self, hotkey_id: int) -> None:
        if hotkey_id == 1:
            self.convert_clipboard(auto=False)
        elif hotkey_id == 2:
            ok = self.convert_clipboard(auto=False)
            if ok:
                send_ctrl_v()
        elif hotkey_id == 3:
            self.start_screen_snip()

    # ------------------------------------------------------------------
    # Tab 2: Bridge, OCR Snip, and MathType silent copy
    # ------------------------------------------------------------------

    def current_mathtype_format(self) -> str:
        data = self.combo_mt_format.currentData()
        return str(data) if data else DEFAULT_MATHTYPE_FORMAT

    def _start_bridge(self) -> None:
        self.bridge = LocalBridgeServer(
            on_grab=self._handle_bridge_grab_threadsafe,
            get_status=lambda: {
                "mathtype_format": self.current_mathtype_format(),
                "ocr_loaded": self.ocr_engine.is_loaded,
            },
        )
        if self.bridge.start():
            self.lbl_bridge_status.setText(f"本地桥接：http://127.0.0.1:{self.bridge.port} 运行中（等待网页双击）")
        else:
            self.lbl_bridge_status.setText(f"本地桥接启动失败：{self.bridge.start_error}")

    def _on_ocr_preload_done(self, ok: bool, err: str) -> None:
        if ok:
            self.lbl_ocr_status.setText("离线公式 OCR：已就绪（本地 ONNX 模型）")
        else:
            self.lbl_ocr_status.setText(f"离线公式 OCR 加载失败：{err}")

    def _handle_bridge_grab_threadsafe(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        holder: Dict[str, Any] = {"event": threading.Event(), "response": None}
        self._bridge_grab_signal.emit(payload, holder)
        holder["event"].wait(timeout=10.0)
        return holder["response"] or {"ok": False, "error": "桌面端处理超时"}

    def _on_bridge_grab_on_main(self, payload: Dict[str, Any], holder: Dict[str, Any]) -> None:
        try:
            tex = str(payload.get("tex") or "").strip()
            raw_mml = str(payload.get("mathml") or "").strip() or None
            display = bool(payload.get("display", False))
            source = str(payload.get("source") or "网页双击")
            fmt_override = payload.get("format_override")
            fmt = str(fmt_override) if fmt_override else self.current_mathtype_format()

            res = self._process_mathtype_grab(
                tex=tex,
                raw_mathml=raw_mml,
                display=display,
                source=source,
                fmt=fmt,
                show_corner_toast=False,  # Browser extension shows its own toast next to the formula
            )
            holder["response"] = res
        except Exception as exc:
            holder["response"] = {"ok": False, "error": str(exc)}
        finally:
            holder["event"].set()

    def _process_mathtype_grab(
        self,
        tex: str,
        raw_mathml: Optional[str],
        display: bool,
        source: str,
        fmt: str,
        show_corner_toast: bool = True,
    ) -> Dict[str, Any]:
        cleaned_tex = clean_latex_formula(tex, strip_eq_number=True) if tex else ""
        copied_text, mml_payload = self.converter.format_for_mathtype(
            tex=cleaned_tex, fmt=fmt, display=display, raw_mathml=raw_mathml
        )
        self._ignore_next_clipboard = True
        write_mathtype_clipboard(copied_text, mathml_str=mml_payload)

        label = MATHTYPE_FORMAT_LABELS.get(fmt, fmt)
        display_tex = cleaned_tex or "[MathML]"
        self.mt_preview.setPlainText(display_tex)
        self._append_history_row(source=source, fmt_label=label, fmt_code=fmt, tex=display_tex)

        if show_corner_toast:
            self._toast.show_message(f"✓ 已静默复制 MathType 源码（{label}），可直接 Ctrl+V")
        return {
            "ok": True,
            "format": fmt,
            "format_label": label,
            "tex": display_tex,
            "copied_text": copied_text,
        }

    def _append_history_row(self, source: str, fmt_label: str, fmt_code: str, tex: str) -> None:
        now_str = datetime.now().strftime("%H:%M:%S")
        self.history_table.insertRow(0)
        self.history_table.setItem(0, 0, QTableWidgetItem(now_str))
        self.history_table.setItem(0, 1, QTableWidgetItem(source))
        self.history_table.setItem(0, 2, QTableWidgetItem(fmt_label))
        self.history_table.setItem(0, 3, QTableWidgetItem(tex))

        btn_copy = QPushButton("复制")
        btn_copy.setStyleSheet("padding: 3px 10px; font-size: 12px;")
        btn_copy.clicked.connect(
            lambda _checked=False, t=tex, fc=fmt_code: self._copy_specific(t, fc)
        )
        self.history_table.setCellWidget(0, 4, btn_copy)

        if self.history_table.rowCount() > 50:
            self.history_table.removeRow(50)

    def _on_history_row_clicked(self, row: int, _col: int) -> None:
        item = self.history_table.item(row, 3)
        if item:
            self.mt_preview.setPlainText(item.text())

    def _copy_specific(self, tex: str, fmt: str) -> None:
        try:
            copied_text, mml_payload = self.converter.format_for_mathtype(tex=tex, fmt=fmt)
            self._ignore_next_clipboard = True
            write_mathtype_clipboard(copied_text, mathml_str=mml_payload)
            label = MATHTYPE_FORMAT_LABELS.get(fmt, fmt)
            self._toast.show_message(f"✓ 已复制 {label} 源码")
        except Exception as exc:
            self._toast.show_message(f"复制失败：{exc}", is_error=True)

    def _recopy_preview(self, fmt: str) -> None:
        tex = self.mt_preview.toPlainText().strip()
        if not tex:
            self._toast.show_message("请先抓取或输入一条公式源码", is_error=True)
            return
        self._copy_specific(tex, fmt)

    def start_screen_snip(self) -> None:
        if self._snip_overlay is not None:
            return
        try:
            self._snip_overlay = SnipOverlay()
            self._snip_overlay.captured.connect(self._on_snip_captured)
            self._snip_overlay.cancelled.connect(self._on_snip_cancelled)
            self._snip_overlay.show()
            # Warm up OCR in parallel while user drags mouse (~0.9s load hidden behind drag)
            if not self.ocr_engine.is_loaded:
                self.ocr_engine.preload_async(
                    lambda ok, err: self._ocr_preload_signal.emit(ok, err or "")
                )
        except Exception as exc:
            self._snip_overlay = None
            self._toast.show_message(f"截图启动失败：{exc}", duration_ms=2600, is_error=True)

    def _on_snip_cancelled(self) -> None:
        self._snip_overlay = None

    def _on_snip_captured(self, pil_img) -> None:
        self._snip_overlay = None
        self._toast.show_message("正在离线识别公式...", duration_ms=4000)
        self._ocr_thread = OcrWorkerThread(self.ocr_engine, pil_img)
        self._ocr_thread.finished_ocr.connect(self._on_ocr_finished)
        self._ocr_thread.start()

    def _on_ocr_finished(self, tex: str, err: str) -> None:
        if err or not tex:
            self._toast.show_message(f"公式识别失败：{err or '未识别到内容'}", duration_ms=2600, is_error=True)
            return
        try:
            self._process_mathtype_grab(
                tex=tex,
                raw_mathml=None,
                display=False,
                source="截图识别",
                fmt=self.current_mathtype_format(),
                show_corner_toast=True,
            )
        except Exception as exc:
            self._toast.show_message(f"生成 MathType 源码失败：{exc}", duration_ms=2600, is_error=True)

    def open_extension_folder(self) -> None:
        ext_dir = Path(__file__).resolve().parent / "browser_extension"
        if ext_dir.is_dir():
            os.startfile(str(ext_dir))

    # ------------------------------------------------------------------
    # Tab 1 Actions
    # ------------------------------------------------------------------

    def _set_status(self, msg: str, is_error: bool = False) -> None:
        self.lbl_status.setText(msg)
        if is_error:
            self.lbl_status.setStyleSheet(
                "color: #B91C1C; font-weight: 600; background-color: #FEF2F2;"
                "border: 1px solid #FECACA; border-radius: 6px; padding: 6px 10px;"
            )
        else:
            self.lbl_status.setStyleSheet(
                "color: #1D4ED8; font-weight: 600; background-color: #EFF6FF;"
                "border: 1px solid #BFDBFE; border-radius: 6px; padding: 6px 10px;"
            )

    def current_render_mode(self) -> str:
        data = self.combo_mode.currentData()
        return str(data) if data else DEFAULT_RENDER_MODE

    def _on_mode_changed(self) -> None:
        mode_text = self.combo_mode.currentText()
        if self.editor.toPlainText().strip():
            self._set_status(f"已切换为「{mode_text}」，点击下方按钮即可按新模式转换。")
        else:
            self._set_status(f"当前模式：{mode_text}，等待复制含公式的内容。")

    def _format_conversion_summary(self, prefix: str, result: ConversionResult) -> str:
        parts = []
        if result.text_math_count > 0:
            parts.append(f"纯文字 {result.text_math_count} 个")
        if result.omml_math_count > 0:
            parts.append(f"Word公式 {result.omml_math_count} 个")
        detail = f"（{' + '.join(parts)}）" if parts else ""
        return f"{prefix} {result.success_count}/{result.formula_count} 个公式{detail}，可直接到 Word 按 Ctrl+V 粘贴！"

    def _populate_formula_table(self, result: ConversionResult) -> None:
        self.table.setRowCount(0)
        for idx, item in enumerate(result.formulas, start=1):
            row = self.table.rowCount()
            self.table.insertRow(row)
            self.table.setItem(row, 0, QTableWidgetItem(str(idx)))
            self.table.setItem(row, 1, QTableWidgetItem("行间" if item.display else "行内"))
            self.table.setItem(row, 2, QTableWidgetItem(item.render_kind))
            self.table.setItem(row, 3, QTableWidgetItem(item.tex))
            status_str = "✅ 成功" if item.ok else f"❌ 失败: {item.error or ''}"
            self.table.setItem(row, 4, QTableWidgetItem(status_str))

    def _write_result_to_clipboard(self, result: ConversionResult) -> None:
        self._ignore_next_clipboard = True
        write_word_clipboard(result.word_html, result.plain_text)

    def convert_clipboard(self, auto: bool = False) -> bool:
        try:
            if auto:
                snap = read_clipboard(skip_if_marked=True, max_text_chars=200_000, max_html_bytes=1_000_000)
            else:
                snap = read_clipboard()
        except Exception as exc:
            if not auto:
                self._set_status(f"读取剪贴板失败：{exc}", is_error=True)
            return False

        if snap.has_our_marker or snap.is_from_word:
            return False
        if not snap.text and not snap.cf_html:
            if not auto:
                self._set_status("剪贴板中没有文本或网页公式内容。")
            return False

        try:
            result = self.converter.extract_from_clipboard_data(
                snap.text,
                snap.cf_html,
                parse_markdown=self.chk_parse_md.isChecked(),
                render_mode=self.current_render_mode(),
                require_math=auto,
            )
        except Exception as exc:
            if not auto:
                self._set_status(f"转换出错：{exc}", is_error=True)
            return False

        if not result.has_math:
            if not auto:
                self._set_status("未检测到 LaTeX / 网页公式。")
            return False

        self._last_result = result
        self._populate_formula_table(result)
        if snap.text and not self.editor.hasFocus():
            self.editor.setPlainText(snap.text)

        try:
            self._write_result_to_clipboard(result)
        except Exception as exc:
            self._set_status(f"写入剪贴板失败：{exc}", is_error=True)
            return False

        prefix = "已自动转换" if auto else "已转换"
        msg = self._format_conversion_summary(prefix, result)
        self._set_status(msg, is_error=(result.success_count == 0))
        self.tray.setToolTip(f"WebMath2Word — {msg}")
        return result.success_count > 0

    def load_from_clipboard(self) -> None:
        try:
            snap = read_clipboard()
            if snap.text:
                self.editor.setPlainText(snap.text)
                self._set_status("已从剪贴板读取文本，点击下方按钮即可转换。")
            else:
                self._set_status("剪贴板中没有纯文本内容。")
        except Exception as exc:
            self._set_status(f"读取剪贴板失败：{exc}", is_error=True)

    def fill_sample(self) -> None:
        self.editor.setPlainText(SAMPLE_TEXT)
        self._set_status("已填入示例文本，点击下方“转换并复制到剪贴板”即可测试。")

    def clear_editor(self) -> None:
        self.editor.clear()
        self.table.setRowCount(0)
        self._last_result = None
        self._set_status("已清空。")

    def convert_editor_to_clipboard(self) -> None:
        text = self.editor.toPlainText()
        if not text.strip():
            self._set_status("请先输入或粘贴包含公式的文本。")
            return
        try:
            result = self.converter.extract_from_clipboard_data(
                text,
                None,
                parse_markdown=self.chk_parse_md.isChecked(),
                render_mode=self.current_render_mode(),
            )
            self._last_result = result
            self._populate_formula_table(result)
            self._write_result_to_clipboard(result)
            if result.has_math:
                self._set_status(self._format_conversion_summary("已转换", result))
            else:
                self._set_status("未检测到公式，已按纯文本/格式写入剪贴板。")
        except Exception as exc:
            self._set_status(f"转换失败：{exc}", is_error=True)

    def export_docx(self) -> None:
        text = self.editor.toPlainText()
        if not text.strip() and self._last_result is None:
            self._set_status("请先输入文本或先转换一段含公式的内容。")
            return

        default_path = str(Path.home() / "Desktop" / "公式转换结果.docx")
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            "导出为 Word 文档",
            default_path,
            "Word 文档 (*.docx)",
        )
        if not out_path:
            return

        try:
            source = text if text.strip() else self._last_result
            result = self.converter.export_to_docx(
                source,
                out_path,
                parse_markdown=self.chk_parse_md.isChecked(),
                render_mode=self.current_render_mode(),
            )
            self._last_result = result
            self._populate_formula_table(result)
            self._set_status(f"已导出 {result.success_count} 个公式到：{out_path}")
            ans = QMessageBox.question(
                self,
                "导出成功",
                f"已成功导出到：\n{out_path}\n\n是否立即打开该 Word 文档？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if ans == QMessageBox.Yes:
                os.startfile(out_path)
        except Exception as exc:
            self._set_status(f"导出失败：{exc}", is_error=True)


def _is_already_running(port: int = 17892) -> bool:
    import urllib.request

    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/ping", timeout=0.6) as resp:
            return resp.status == 200
    except Exception:
        return False


def main() -> int:
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)

    if _is_already_running():
        QMessageBox.information(
            None,
            "WebMath2Word 已在运行",
            "WebMath2Word 已在后台运行中，请查看屏幕右下角系统托盘图标。",
        )
        return 0

    try:
        converter = MathConverter()
    except Exception as exc:
        QMessageBox.critical(None, "初始化失败", f"无法启动公式转换引擎：\n{exc}")
        return 1

    win = MainWindow(converter)
    win.show()
    exit_code = app.exec_()
    converter.close()
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
