# -*- coding: utf-8 -*-
"""WordSciAI: Docked PyQt5 Sidebar for SCI Paper Polishing & Reviewer Comments."""

from __future__ import annotations

import copy
import os
import sys
import threading
import winreg
from typing import Dict, List, Optional

from PyQt5.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPixmap
from PyQt5.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDoubleSpinBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QSystemTrayIcon,
    QTabWidget,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)
import win32gui

from config_store import (
    DEFAULT_PROFILES,
    get_active_profile,
    load_config,
    save_config,
)
from diff_utils import format_text_for_display, render_html_diff, validate_placeholders
from dsh_backend import EFFORT_LABELS, EFFORT_ORDER, load_dsh_model_catalog
from llm_client import stream_llm, test_llm_connection
from local_server import send_local_command, start_command_server
from prompts import (
    POLISH_LEVELS,
    REVIEW_FOCUSES,
    SECTION_CONTEXTS,
    build_polish_messages,
    build_review_messages,
    parse_polish_response,
    parse_review_response,
)
from window_docker import (
    compute_dock_geometry,
    find_active_word_window,
    set_window_topmost,
)
from word_bridge import (
    SelectionSnapshot,
    WordBridgeError,
    apply_polished_with_track_changes,
    apply_reviewer_comments,
    apply_single_comment_on_selection,
    extract_selection,
)

STYLESHEET = """
QMainWindow, QWidget#RootWidget {
    background-color: #F8FAFC;
    color: #1E293B;
    font-family: "Segoe UI", "Microsoft YaHei UI", sans-serif;
    font-size: 13px;
}
QTabWidget::pane {
    border: none;
    background-color: #F8FAFC;
}
QTabBar::tab {
    background: #E2E8F0;
    color: #475569;
    padding: 8px 14px;
    margin-right: 4px;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    font-weight: 600;
}
QTabBar::tab:selected {
    background: #FFFFFF;
    color: #2563EB;
    border-bottom: 2px solid #2563EB;
}
QFrame.Card {
    background-color: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
}
QPushButton {
    background-color: #FFFFFF;
    color: #1E293B;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 6px 12px;
    font-weight: 500;
}
QPushButton:hover {
    background-color: #F1F5F9;
    border-color: #94A3B8;
}
QPushButton:disabled {
    background-color: #F1F5F9;
    color: #94A3B8;
}
QPushButton#PrimaryBtn {
    background-color: #2563EB;
    color: #FFFFFF;
    border: none;
    font-weight: 600;
    padding: 8px 14px;
}
QPushButton#PrimaryBtn:hover {
    background-color: #1D4ED8;
}
QPushButton#PrimaryBtn:disabled {
    background-color: #93C5FD;
}
QPushButton#DangerBtn {
    background-color: #EF4444;
    color: #FFFFFF;
    border: none;
    font-weight: 600;
}
QPushButton#PillBtn {
    padding: 5px 10px;
    border-radius: 14px;
    font-size: 12px;
}
QPushButton#PillBtn:checked {
    background-color: #EFF6FF;
    color: #1D4ED8;
    border: 1px solid #3B82F6;
    font-weight: 600;
}
QLineEdit, QPlainTextEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    padding: 5px 8px;
    color: #0F172A;
}
QLineEdit:focus, QPlainTextEdit:focus, QComboBox:focus {
    border-color: #3B82F6;
}
QTextBrowser {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
}
QLabel#BadgeInfo {
    background-color: #EFF6FF;
    color: #1D4ED8;
    border: 1px solid #BFDBFE;
    border-radius: 5px;
    padding: 3px 8px;
    font-size: 12px;
}
QLabel#BadgeOk {
    background-color: #ECFDF5;
    color: #047857;
    border: 1px solid #A7F3D0;
    border-radius: 5px;
    padding: 3px 8px;
    font-size: 12px;
}
QLabel#BadgeWarn {
    background-color: #FEF3C7;
    color: #B45309;
    border: 1px solid #FDE68A;
    border-radius: 5px;
    padding: 3px 8px;
    font-size: 12px;
}
QLabel#BadgeErr {
    background-color: #FEF2F2;
    color: #B91C1C;
    border: 1px solid #FECACA;
    border-radius: 5px;
    padding: 3px 8px;
    font-size: 12px;
}
"""


def _create_app_icon() -> QIcon:
    pm = QPixmap(64, 64)
    pm.fill(Qt.transparent)
    painter = QPainter(pm)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setBrush(QColor("#2563EB"))
    painter.setPen(Qt.NoPen)
    painter.drawRoundedRect(4, 4, 56, 56, 12, 12)
    painter.setPen(QColor("#FFFFFF"))
    painter.setFont(QFont("Segoe UI", 19, QFont.Bold))
    painter.drawText(pm.rect(), Qt.AlignCenter, "SCI")
    painter.end()
    return QIcon(pm)


def _check_ribbon_registered() -> bool:
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Office\Word\Addins\WordSciAI.Connect",
        )
        winreg.CloseKey(key)
        return True
    except OSError:
        return False


class StreamLLMWorker(QThread):
    """Background worker for streaming LLM completions without freezing UI."""

    chunk_received = pyqtSignal(str)
    reasoning_started = pyqtSignal()
    finished_ok = pyqtSignal(str)
    failed = pyqtSignal(str)

    def __init__(self, cfg_snapshot: Dict, messages: List[Dict[str, str]]) -> None:
        super().__init__()
        self.cfg_snapshot = cfg_snapshot
        self.messages = messages
        self.cancel_event = threading.Event()

    def cancel(self) -> None:
        self.cancel_event.set()

    def run(self) -> None:
        try:
            full_text = stream_llm(
                self.cfg_snapshot,
                self.messages,
                on_chunk=self.chunk_received.emit,
                cancel_event=self.cancel_event,
                on_reasoning_hint=self.reasoning_started.emit,
            )
            self.finished_ok.emit(full_text)
        except Exception as exc:
            self.failed.emit(str(exc))


class TestConnWorker(QThread):
    done = pyqtSignal(bool, str)

    def __init__(self, cfg_snapshot: Dict) -> None:
        super().__init__()
        self.cfg_snapshot = cfg_snapshot

    def run(self) -> None:
        ok, msg = test_llm_connection(self.cfg_snapshot)
        self.done.emit(ok, msg)


class WordSciAISidebar(QMainWindow):
    command_signal = pyqtSignal(str)

    def __init__(self) -> None:
        super().__init__()
        self.cfg = load_config()
        self.snapshot: Optional[SelectionSnapshot] = None
        self.polish_worker: Optional[StreamLLMWorker] = None
        self.review_worker: Optional[StreamLLMWorker] = None
        self.test_worker: Optional[TestConnWorker] = None
        self.polished_segments: List[str] = []
        self.polished_body: str = ""
        self.polished_notes: str = ""
        self.placeholders_valid: bool = False
        self.review_items: List[Dict[str, str]] = []
        self._last_word_geom = None
        self._last_topmost: Optional[bool] = None
        self.dsh_catalog: Dict = {"detected": {}, "providers": [], "models": [], "free_count": 0}

        self.setWindowTitle("SCI AI 论文写作助手")
        self.setWindowIcon(_create_app_icon())
        self.resize(self.cfg["ui"]["sidebar_width"], 760)
        self.setStyleSheet(STYLESHEET)

        self._build_ui()
        self._build_tray()
        self._refresh_dsh_catalog(auto_select=True)
        self._load_settings_into_ui()

        self.command_signal.connect(self._handle_remote_command)
        self.server = start_command_server(
            self.cfg.get("server_port", 18765),
            lambda action: self.command_signal.emit(action),
        )

        self.dock_timer = QTimer(self)
        self.dock_timer.timeout.connect(self._sync_with_word_window)
        self.dock_timer.start(350)

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("RootWidget")
        self.setCentralWidget(root)
        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(10, 8, 10, 10)
        main_layout.setSpacing(8)

        # Header status bar
        header = QHBoxLayout()
        header.setSpacing(6)
        self.word_status_lbl = QLabel("🔍 正在检测 Word 窗口...")
        self.word_status_lbl.setStyleSheet("color: #475569; font-weight: 600; font-size: 12px;")
        self.word_status_lbl.setWordWrap(False)
        self.word_status_lbl.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        header.addWidget(self.word_status_lbl, 1)

        self.hide_btn = QPushButton("隐藏")
        self.hide_btn.setMinimumWidth(56)
        self.hide_btn.clicked.connect(self.hide)
        header.addWidget(self.hide_btn)
        main_layout.addLayout(header)

        # Quick Model Switcher bar (always accessible)
        model_bar = QHBoxLayout()
        model_bar.setSpacing(6)
        self.quick_backend_lbl = QLabel("⚡ DSH")
        self.quick_backend_lbl.setObjectName("BadgeInfo")
        model_bar.addWidget(self.quick_backend_lbl)

        self.quick_model_combo = QComboBox()
        self.quick_model_combo.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.quick_model_combo.setMinimumContentsLength(14)
        self.quick_model_combo.currentIndexChanged.connect(self._on_quick_model_changed)
        model_bar.addWidget(self.quick_model_combo, 1)

        self.quick_effort_combo = QComboBox()
        self.quick_effort_combo.setToolTip("调整当前模型的推理/思考强度")
        self.quick_effort_combo.setMinimumWidth(98)
        self.quick_effort_combo.setMaximumWidth(122)
        self.quick_effort_combo.currentIndexChanged.connect(lambda: self._on_effort_changed("quick"))
        model_bar.addWidget(self.quick_effort_combo)

        self.quick_refresh_btn = QPushButton("🔄")
        self.quick_refresh_btn.setToolTip("重新扫描 DeepSeek Harness 模型列表")
        self.quick_refresh_btn.setFixedWidth(34)
        self.quick_refresh_btn.clicked.connect(lambda: self._refresh_dsh_catalog(auto_select=False))
        model_bar.addWidget(self.quick_refresh_btn)
        main_layout.addLayout(model_bar)

        self.tabs = QTabWidget()
        main_layout.addWidget(self.tabs, 1)

        self._build_polish_tab()
        self._build_review_tab()
        self._build_settings_tab()

    def _build_polish_tab(self) -> None:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(4, 8, 4, 4)
        lay.setSpacing(8)

        # Selection capture card
        cap_card = QFrame()
        cap_card.setProperty("class", "Card")
        cap_lay = QVBoxLayout(cap_card)
        cap_lay.setContentsMargins(10, 8, 10, 8)
        cap_lay.setSpacing(6)

        top_row = QHBoxLayout()
        self.read_sel_btn = QPushButton("📥 读取 Word 选中内容")
        self.read_sel_btn.clicked.connect(self._on_read_selection_polish)
        top_row.addWidget(self.read_sel_btn)

        self.prot_badge = QLabel("未读取选区")
        self.prot_badge.setObjectName("BadgeInfo")
        self.prot_badge.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        top_row.addWidget(self.prot_badge, 1)
        cap_lay.addLayout(top_row)

        self.rev_warn_lbl = QLabel("")
        self.rev_warn_lbl.setObjectName("BadgeWarn")
        self.rev_warn_lbl.setWordWrap(True)
        self.rev_warn_lbl.hide()
        cap_lay.addWidget(self.rev_warn_lbl)

        self.orig_preview = QPlainTextEdit()
        self.orig_preview.setReadOnly(True)
        self.orig_preview.setMaximumHeight(92)
        self.orig_preview.setPlaceholderText("在 Word 中选中英文段落（或将光标置于段落内），点击上方「读取 Word 选中内容」...")
        cap_lay.addWidget(self.orig_preview)
        lay.addWidget(cap_card)

        # Options card
        opt_card = QFrame()
        opt_card.setProperty("class", "Card")
        opt_lay = QVBoxLayout(opt_card)
        opt_lay.setContentsMargins(10, 8, 10, 8)
        opt_lay.setSpacing(6)

        level_row = QHBoxLayout()
        level_row.addWidget(QLabel("润色强度:"))
        self.level_group = QButtonGroup(self)
        self.level_buttons: Dict[str, QPushButton] = {}
        default_level = self.cfg["ui"].get("default_level", "standard")
        for key, (label, _) in POLISH_LEVELS.items():
            btn = QPushButton(label)
            btn.setObjectName("PillBtn")
            btn.setCheckable(True)
            btn.setChecked(key == default_level)
            self.level_group.addButton(btn)
            self.level_buttons[key] = btn
            level_row.addWidget(btn)
        level_row.addStretch()
        opt_lay.addLayout(level_row)

        sec_row = QHBoxLayout()
        sec_row.addWidget(QLabel("论文章节:"))
        self.section_combo = QComboBox()
        for key, (label, _) in SECTION_CONTEXTS.items():
            self.section_combo.addItem(label, key)
        idx = self.section_combo.findData(self.cfg["ui"].get("default_section", "general"))
        if idx >= 0:
            self.section_combo.setCurrentIndex(idx)
        sec_row.addWidget(self.section_combo, 1)

        self.start_polish_btn = QPushButton("✨ 开始润色")
        self.start_polish_btn.setObjectName("PrimaryBtn")
        self.start_polish_btn.clicked.connect(self._on_start_or_stop_polish)
        sec_row.addWidget(self.start_polish_btn)
        opt_lay.addLayout(sec_row)

        self.extra_inst_edit = QLineEdit()
        self.extra_inst_edit.setPlaceholderText("可选补充要求（如：更偏 IEEE 风格 / 控制在 120 词内 / 使用主动语态）")
        opt_lay.addWidget(self.extra_inst_edit)
        lay.addWidget(opt_card)

        # Result & diff viewer
        res_header = QHBoxLayout()
        self.view_mode_btn = QPushButton("切换: 纯文本")
        self.view_mode_btn.setCheckable(True)
        self.view_mode_btn.clicked.connect(self._refresh_polish_view)
        res_header.addWidget(self.view_mode_btn)

        self.ph_status_lbl = QLabel("等待润色")
        self.ph_status_lbl.setObjectName("BadgeInfo")
        self.ph_status_lbl.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        res_header.addWidget(self.ph_status_lbl, 1)
        lay.addLayout(res_header)

        self.diff_browser = QTextBrowser()
        self.diff_browser.setOpenExternalLinks(False)
        lay.addWidget(self.diff_browser, 2)

        self.plain_result_edit = QPlainTextEdit()
        self.plain_result_edit.setReadOnly(True)
        self.plain_result_edit.hide()
        lay.addWidget(self.plain_result_edit, 2)

        self.notes_box = QPlainTextEdit()
        self.notes_box.setReadOnly(True)
        self.notes_box.setMaximumHeight(84)
        self.notes_box.setPlaceholderText("修改说明将显示在此处...")
        lay.addWidget(self.notes_box)

        # Apply action bar
        act_card = QFrame()
        act_card.setProperty("class", "Card")
        act_lay = QVBoxLayout(act_card)
        act_lay.setContentsMargins(10, 8, 10, 8)
        act_lay.setSpacing(6)

        self.attach_comment_cb = QCheckBox("应用修订时，在段首附带中文修改说明批注")
        self.attach_comment_cb.setChecked(self.cfg["ui"].get("attach_summary_comment", False))
        act_lay.addWidget(self.attach_comment_cb)

        btn_row = QHBoxLayout()
        self.apply_track_btn = QPushButton("📝 以修订模式应用到 Word")
        self.apply_track_btn.setObjectName("PrimaryBtn")
        self.apply_track_btn.setEnabled(False)
        self.apply_track_btn.clicked.connect(self._on_apply_track_changes)
        btn_row.addWidget(self.apply_track_btn, 1)

        self.apply_comment_only_btn = QPushButton("💬 仅插批注")
        self.apply_comment_only_btn.setEnabled(False)
        self.apply_comment_only_btn.clicked.connect(self._on_apply_comment_only)
        btn_row.addWidget(self.apply_comment_only_btn)

        self.copy_result_btn = QPushButton("📋 复制")
        self.copy_result_btn.setEnabled(False)
        self.copy_result_btn.clicked.connect(self._on_copy_polished)
        btn_row.addWidget(self.copy_result_btn)
        act_lay.addLayout(btn_row)
        lay.addWidget(act_card)

        self.tabs.addTab(tab, "✨ 修订润色")

    def _build_review_tab(self) -> None:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(4, 8, 4, 4)
        lay.setSpacing(8)

        ctrl_row = QHBoxLayout()
        self.rev_read_btn = QPushButton("📥 读取选中内容")
        self.rev_read_btn.clicked.connect(self._on_read_selection_review)
        ctrl_row.addWidget(self.rev_read_btn)

        self.rev_focus_combo = QComboBox()
        focus_labels = {
            "comprehensive": "综合审稿意见",
            "logic": "逻辑与 Overclaim",
            "tense": "时态与学术规范",
            "clarity": "可读性与句子结构",
        }
        for key in REVIEW_FOCUSES:
            self.rev_focus_combo.addItem(focus_labels.get(key, key), key)
        ctrl_row.addWidget(self.rev_focus_combo, 1)
        lay.addLayout(ctrl_row)

        self.rev_start_btn = QPushButton("🔍 开始审稿人视角分析")
        self.rev_start_btn.setObjectName("PrimaryBtn")
        self.rev_start_btn.clicked.connect(self._on_start_review)
        lay.addWidget(self.rev_start_btn)

        self.rev_status_lbl = QLabel("提示：审稿批注不会修改原文，仅在对应句子旁添加 Word 批注。")
        self.rev_status_lbl.setStyleSheet("color: #64748B; font-size: 12px;")
        self.rev_status_lbl.setWordWrap(True)
        lay.addWidget(self.rev_status_lbl)

        self.rev_list = QListWidget()
        self.rev_list.setWordWrap(True)
        lay.addWidget(self.rev_list, 1)

        self.apply_comments_btn = QPushButton("💬 将勾选的意见写入 Word 批注")
        self.apply_comments_btn.setObjectName("PrimaryBtn")
        self.apply_comments_btn.setEnabled(False)
        self.apply_comments_btn.clicked.connect(self._on_write_reviewer_comments)
        lay.addWidget(self.apply_comments_btn)

        self.tabs.addTab(tab, "💬 审稿批注")

    def _build_settings_tab(self) -> None:
        tab = QWidget()
        lay = QVBoxLayout(tab)
        lay.setContentsMargins(4, 8, 4, 4)
        lay.setSpacing(8)

        # Backend / Model card
        api_card = QFrame()
        api_card.setProperty("class", "Card")
        api_lay = QVBoxLayout(api_card)
        api_lay.setContentsMargins(10, 10, 10, 10)
        api_lay.setSpacing(6)

        mode_row = QHBoxLayout()
        self.backend_group = QButtonGroup(self)
        self.dsh_mode_btn = QPushButton("⚡ DeepSeek Harness 直连（免填 Key）")
        self.dsh_mode_btn.setObjectName("PillBtn")
        self.dsh_mode_btn.setCheckable(True)
        self.api_mode_btn = QPushButton("🔌 OpenAI 兼容 API（手填 Key）")
        self.api_mode_btn.setObjectName("PillBtn")
        self.api_mode_btn.setCheckable(True)
        self.backend_group.addButton(self.dsh_mode_btn)
        self.backend_group.addButton(self.api_mode_btn)
        self.dsh_mode_btn.clicked.connect(lambda: self._on_backend_mode_switched("deepseek-harness"))
        self.api_mode_btn.clicked.connect(lambda: self._on_backend_mode_switched("openai-api"))
        mode_row.addWidget(self.dsh_mode_btn, 1)
        mode_row.addWidget(self.api_mode_btn, 1)
        api_lay.addLayout(mode_row)

        self.backend_stack = QStackedWidget()

        # Page 0: DeepSeek Harness direct integration
        dsh_page = QWidget()
        dsh_lay = QVBoxLayout(dsh_page)
        dsh_lay.setContentsMargins(0, 4, 0, 0)
        dsh_lay.setSpacing(6)

        self.dsh_detect_lbl = QLabel("🔍 正在扫描本地 DeepSeek Harness...")
        self.dsh_detect_lbl.setObjectName("BadgeInfo")
        self.dsh_detect_lbl.setWordWrap(True)
        dsh_lay.addWidget(self.dsh_detect_lbl)

        filter_row = QHBoxLayout()
        filter_row.addWidget(QLabel("渠道:"))
        self.dsh_provider_combo = QComboBox()
        self.dsh_provider_combo.currentIndexChanged.connect(self._apply_dsh_model_filter)
        filter_row.addWidget(self.dsh_provider_combo, 1)
        dsh_lay.addLayout(filter_row)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("搜索:"))
        self.dsh_search_edit = QLineEdit()
        self.dsh_search_edit.setPlaceholderText("输入关键词筛选模型（如：免费、deepseek、gemini、gpt、claude）")
        self.dsh_search_edit.textChanged.connect(self._apply_dsh_model_filter)
        search_row.addWidget(self.dsh_search_edit, 1)
        dsh_lay.addLayout(search_row)

        dsh_lay.addWidget(QLabel("选择 DeepSeek Harness 模型:"))
        self.dsh_model_combo = QComboBox()
        self.dsh_model_combo.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.dsh_model_combo.setMinimumContentsLength(20)
        self.dsh_model_combo.currentIndexChanged.connect(self._on_dsh_model_selected)
        dsh_lay.addWidget(self.dsh_model_combo)

        dsh_eff_row = QHBoxLayout()
        dsh_eff_row.addWidget(QLabel("推理强度:"))
        self.dsh_effort_combo = QComboBox()
        self.dsh_effort_combo.currentIndexChanged.connect(lambda: self._on_effort_changed("dsh"))
        dsh_eff_row.addWidget(self.dsh_effort_combo, 1)
        dsh_lay.addLayout(dsh_eff_row)

        dsh_btn_row = QHBoxLayout()
        self.dsh_rescan_btn = QPushButton("🔄 重新扫描")
        self.dsh_rescan_btn.clicked.connect(lambda: self._refresh_dsh_catalog(auto_select=False))
        dsh_btn_row.addWidget(self.dsh_rescan_btn)
        self.dsh_test_btn = QPushButton("🔌 测试连接")
        self.dsh_test_btn.clicked.connect(self._on_test_connection)
        dsh_btn_row.addWidget(self.dsh_test_btn)
        self.dsh_save_btn = QPushButton("💾 保存配置")
        self.dsh_save_btn.setObjectName("PrimaryBtn")
        self.dsh_save_btn.clicked.connect(self._on_save_settings)
        dsh_btn_row.addWidget(self.dsh_save_btn, 1)
        dsh_lay.addLayout(dsh_btn_row)
        self.backend_stack.addWidget(dsh_page)

        # Page 1: OpenAI-compatible API
        api_page = QWidget()
        api_page_lay = QVBoxLayout(api_page)
        api_page_lay.setContentsMargins(0, 4, 0, 0)
        api_page_lay.setSpacing(6)

        prof_row = QHBoxLayout()
        prof_row.addWidget(QLabel("当前配置:"))
        self.profile_combo = QComboBox()
        self.profile_combo.currentIndexChanged.connect(self._on_profile_changed)
        prof_row.addWidget(self.profile_combo, 1)
        api_page_lay.addLayout(prof_row)

        api_page_lay.addWidget(QLabel("Base URL (OpenAI 兼容):"))
        self.base_url_edit = QLineEdit()
        api_page_lay.addWidget(self.base_url_edit)

        api_page_lay.addWidget(QLabel("API Key:"))
        key_row = QHBoxLayout()
        self.api_key_edit = QLineEdit()
        self.api_key_edit.setEchoMode(QLineEdit.Password)
        key_row.addWidget(self.api_key_edit, 1)
        self.show_key_btn = QPushButton("显示")
        self.show_key_btn.setCheckable(True)
        self.show_key_btn.toggled.connect(
            lambda checked: self.api_key_edit.setEchoMode(
                QLineEdit.Normal if checked else QLineEdit.Password
            )
        )
        key_row.addWidget(self.show_key_btn)
        api_page_lay.addLayout(key_row)

        model_row = QHBoxLayout()
        model_row.addWidget(QLabel("Model:"))
        self.model_edit = QLineEdit()
        model_row.addWidget(self.model_edit, 1)
        model_row.addWidget(QLabel("Temp:"))
        self.temp_spin = QDoubleSpinBox()
        self.temp_spin.setRange(0.0, 1.5)
        self.temp_spin.setSingleStep(0.1)
        model_row.addWidget(self.temp_spin)
        api_page_lay.addLayout(model_row)

        api_eff_row = QHBoxLayout()
        api_eff_row.addWidget(QLabel("推理强度:"))
        self.api_effort_combo = QComboBox()
        self.api_effort_combo.currentIndexChanged.connect(lambda: self._on_effort_changed("api"))
        api_eff_row.addWidget(self.api_effort_combo, 1)
        api_page_lay.addLayout(api_eff_row)

        test_row = QHBoxLayout()
        self.test_conn_btn = QPushButton("🔌 测试连接")
        self.test_conn_btn.clicked.connect(self._on_test_connection)
        test_row.addWidget(self.test_conn_btn)
        self.save_cfg_btn = QPushButton("💾 保存配置")
        self.save_cfg_btn.setObjectName("PrimaryBtn")
        self.save_cfg_btn.clicked.connect(self._on_save_settings)
        test_row.addWidget(self.save_cfg_btn, 1)
        api_page_lay.addLayout(test_row)
        self.backend_stack.addWidget(api_page)

        api_lay.addWidget(self.backend_stack)

        self.conn_status_lbl = QLabel("")
        self.conn_status_lbl.setWordWrap(True)
        api_lay.addWidget(self.conn_status_lbl)
        lay.addWidget(api_card)

        # Glossary card
        gl_card = QFrame()
        gl_card.setProperty("class", "Card")
        gl_lay = QVBoxLayout(gl_card)
        gl_lay.setContentsMargins(10, 8, 10, 8)
        gl_lay.addWidget(QLabel("领域锁定术语表 Glossary (每行一个术语/缩写，润色时保持原样):"))
        self.glossary_edit = QPlainTextEdit()
        self.glossary_edit.setPlaceholderText("例如：\nPINN\nNavier-Stokes equations\nL-BFGS")
        gl_lay.addWidget(self.glossary_edit)
        lay.addWidget(gl_card, 1)

        # Docking & Ribbon status
        dock_card = QFrame()
        dock_card.setProperty("class", "Card")
        dock_lay = QVBoxLayout(dock_card)
        dock_lay.setContentsMargins(10, 8, 10, 8)
        dock_row = QHBoxLayout()
        self.dock_cb = QCheckBox("自动贴靠 Word 右侧")
        dock_row.addWidget(self.dock_cb, 1)
        dock_row.addWidget(QLabel("宽度:"))
        self.width_spin = QSpinBox()
        self.width_spin.setRange(360, 720)
        self.width_spin.setSingleStep(10)
        dock_row.addWidget(self.width_spin)
        dock_lay.addLayout(dock_row)

        reg_ok = _check_ribbon_registered()
        self.ribbon_lbl = QLabel(
            "✅ Word 顶部「SCI AI」选项卡已注册"
            if reg_ok
            else "⚠️ 尚未注册 Word 顶部选项卡，请运行 install.bat"
        )
        self.ribbon_lbl.setObjectName("BadgeOk" if reg_ok else "BadgeWarn")
        dock_lay.addWidget(self.ribbon_lbl)
        lay.addWidget(dock_card)

        self.tabs.addTab(tab, "⚙ 设置与术语")

    def _build_tray(self) -> None:
        self.tray = QSystemTrayIcon(_create_app_icon(), self)
        menu = QMenu()
        act_toggle = menu.addAction("显示 / 隐藏侧边栏")
        act_toggle.triggered.connect(self._toggle_visibility)
        act_settings = menu.addAction("API 与术语设置")
        act_settings.triggered.connect(lambda: self._handle_remote_command("settings"))
        menu.addSeparator()
        act_quit = menu.addAction("退出 SCI AI")
        act_quit.triggered.connect(QApplication.instance().quit)
        self.tray.setContextMenu(menu)
        self.tray.activated.connect(
            lambda reason: self._toggle_visibility()
            if reason == QSystemTrayIcon.Trigger
            else None
        )
        self.tray.show()

    def closeEvent(self, event) -> None:  # noqa: N802
        event.ignore()
        self.hide()

    def _toggle_visibility(self) -> None:
        if self.isVisible():
            self.hide()
        else:
            self.showNormal()
            self.raise_()
            self.activateWindow()

    def _handle_remote_command(self, action: str) -> None:
        if action == "toggle":
            self._toggle_visibility()
            return

        if not self.isVisible():
            self.showNormal()
        self.raise_()
        self.activateWindow()

        if action == "polish":
            self.tabs.setCurrentIndex(0)
            self._on_read_selection_polish()
        elif action == "comment":
            self.tabs.setCurrentIndex(1)
            self._on_read_selection_review()
        elif action == "settings":
            self.tabs.setCurrentIndex(2)

    def _sync_with_word_window(self) -> None:
        state = find_active_word_window()
        if state is None:
            self.word_status_lbl.setText("⚪ 未检测到 Word 窗口（请打开 .docx 文档）")
            return

        short_title = state.title.replace(" - Word", "")
        if len(short_title) > 28:
            short_title = short_title[:27] + "…"
        self.word_status_lbl.setText(f"🟢 已连接: {short_title}")

        if not self.cfg["ui"].get("dock_to_word", True):
            return
        if not self.isVisible():
            return
        if state.is_minimized:
            return

        dpr = max(1.0, float(self.devicePixelRatioF()))
        phys_x, phys_y, phys_w, phys_h = compute_dock_geometry(
            state, int(self.cfg["ui"].get("sidebar_width", 450) * dpr)
        )
        geom = (int(phys_x / dpr), int(phys_y / dpr), int(phys_w / dpr), int(phys_h / dpr))
        if geom != self._last_word_geom:
            self._last_word_geom = geom
            self.setGeometry(*geom)

        fg_hwnd = win32gui.GetForegroundWindow()
        my_hwnd = int(self.winId())
        should_topmost = fg_hwnd in (state.hwnd, my_hwnd)
        if should_topmost != self._last_topmost:
            self._last_topmost = should_topmost
            set_window_topmost(my_hwnd, should_topmost)

    # --- Settings & DeepSeek Harness helpers ---
    def _refresh_dsh_catalog(self, auto_select: bool = False) -> None:
        custom_path = str((self.cfg.get("dsh") or {}).get("cli_path") or "")
        self.dsh_catalog = load_dsh_model_catalog(custom_path=custom_path)
        det = self.dsh_catalog.get("detected") or {}
        models = self.dsh_catalog.get("models") or []
        providers = self.dsh_catalog.get("providers") or []
        free_cnt = int(self.dsh_catalog.get("free_count") or 0)

        if det.get("installed"):
            inst_dir = det.get("install_dir") or "已检测到"
            self.dsh_detect_lbl.setText(
                f"✅ 已直连 DeepSeek Harness ({inst_dir}) · 共 {len(models)} 个模型（{free_cnt} 个免费 0x）"
            )
            self.dsh_detect_lbl.setObjectName("BadgeOk")
        else:
            self.dsh_detect_lbl.setText(
                "⚠️ 未检测到本地 DeepSeek Harness，请安装客户端或切换右侧「OpenAI 兼容 API」"
            )
            self.dsh_detect_lbl.setObjectName("BadgeWarn")
        self.dsh_detect_lbl.style().polish(self.dsh_detect_lbl)

        # Populate provider filter
        prev_prov = self.dsh_provider_combo.currentData()
        self.dsh_provider_combo.blockSignals(True)
        self.dsh_provider_combo.clear()
        self.dsh_provider_combo.addItem(f"全部渠道 ({len(models)})", "")
        for p in providers:
            free_tag = f" · {p['free_count']} 免费" if p.get("free_count") else ""
            self.dsh_provider_combo.addItem(
                f"{p['label']} ({p['total_count']}{free_tag})", p["id"]
            )
        if prev_prov:
            idx = self.dsh_provider_combo.findData(prev_prov)
            if idx >= 0:
                self.dsh_provider_combo.setCurrentIndex(idx)
        self.dsh_provider_combo.blockSignals(False)

        if auto_select and det.get("installed") and models:
            cur_prov = (self.cfg.get("dsh") or {}).get("provider", "")
            cur_mod = (self.cfg.get("dsh") or {}).get("model", "")
            cur_key = f"{cur_prov}::{cur_mod}"
            if not any(m["key"] == cur_key for m in models):
                first_free = next((m for m in models if m["free"] and not m["is_official"]), models[0])
                self.cfg.setdefault("dsh", {})["provider"] = first_free["provider"]
                self.cfg["dsh"]["model"] = first_free["id"]

        self._apply_dsh_model_filter()
        self._sync_quick_model_bar()

    def _apply_dsh_model_filter(self) -> None:
        prov_filter = self.dsh_provider_combo.currentData() or ""
        kw = self.dsh_search_edit.text().strip().lower()
        models = self.dsh_catalog.get("models") or []

        filtered = []
        for m in models:
            if prov_filter and m["provider"] != prov_filter:
                continue
            if kw:
                hay = f"{m['display_label']} {m['id']} {m['provider']}".lower()
                if kw not in hay:
                    continue
            filtered.append(m)

        dsh_cfg = self.cfg.get("dsh") or {}
        target_key = f"{dsh_cfg.get('provider', '')}::{dsh_cfg.get('model', '')}"

        self.dsh_model_combo.blockSignals(True)
        self.dsh_model_combo.clear()
        for m in filtered:
            self.dsh_model_combo.addItem(m["display_label"], m["key"])
        idx = self.dsh_model_combo.findData(target_key)
        if idx >= 0:
            self.dsh_model_combo.setCurrentIndex(idx)
        self.dsh_model_combo.blockSignals(False)

    def _on_dsh_model_selected(self) -> None:
        key = self.dsh_model_combo.currentData()
        if not key or "::" not in key:
            return
        prov, mid = key.split("::", 1)
        self.cfg.setdefault("dsh", {})["provider"] = prov
        self.cfg["dsh"]["model"] = mid
        self._sync_quick_model_bar()
        save_config(self.cfg)

    def _get_active_effort_options(self) -> tuple[list[str], str, str]:
        """Return (supported_efforts, default_effort, current_effort) for active backend/model."""
        backend = self.cfg.get("backend", "deepseek-harness")
        if backend == "deepseek-harness":
            dsh_cfg = self.cfg.get("dsh") or {}
            key = f"{dsh_cfg.get('provider', '')}::{dsh_cfg.get('model', '')}"
            meta = next((m for m in (self.dsh_catalog.get("models") or []) if m["key"] == key), None)
            supported = list((meta or {}).get("supported_efforts") or [])
            if not supported:
                supported = list(EFFORT_ORDER)
            default_eff = str((meta or {}).get("default_effort") or "")
            current_eff = str(dsh_cfg.get("reasoning_effort") or "default").strip().lower() or "default"
            return supported, default_eff, current_eff

        profile = get_active_profile(self.cfg)
        current_eff = str(profile.get("reasoning_effort") or "default").strip().lower() or "default"
        return list(EFFORT_ORDER), "", current_eff

    def _populate_effort_combos(self) -> None:
        supported, default_eff, current_eff = self._get_active_effort_options()
        if current_eff != "default" and current_eff not in supported:
            current_eff = "default"
            if self.cfg.get("backend") == "deepseek-harness":
                self.cfg.setdefault("dsh", {})["reasoning_effort"] = "default"
            else:
                get_active_profile(self.cfg)["reasoning_effort"] = "default"

        default_label = f"默认 ({default_eff})" if default_eff else "默认"
        items = [("default", default_label)] + [
            (e, EFFORT_LABELS.get(e, e.upper())) for e in supported
        ]

        for combo, prefix in (
            (self.quick_effort_combo, "推理: "),
            (self.dsh_effort_combo, ""),
            (self.api_effort_combo, ""),
        ):
            combo.blockSignals(True)
            combo.clear()
            for val, lbl in items:
                combo.addItem(f"{prefix}{lbl}", val)
            idx = combo.findData(current_eff)
            combo.setCurrentIndex(idx if idx >= 0 else 0)
            combo.blockSignals(False)

    def _on_effort_changed(self, source: str) -> None:
        if source == "quick":
            val = self.quick_effort_combo.currentData()
        elif source == "dsh":
            val = self.dsh_effort_combo.currentData()
        else:
            val = self.api_effort_combo.currentData()
        effort = str(val or "default").strip().lower() or "default"

        if self.cfg.get("backend") == "deepseek-harness":
            self.cfg.setdefault("dsh", {})["reasoning_effort"] = effort
        else:
            get_active_profile(self.cfg)["reasoning_effort"] = effort

        self._populate_effort_combos()
        save_config(self.cfg)

    def _sync_quick_model_bar(self) -> None:
        backend = self.cfg.get("backend", "deepseek-harness")
        self.quick_model_combo.blockSignals(True)
        self.quick_model_combo.clear()
        if backend == "deepseek-harness":
            self.quick_backend_lbl.setText("⚡ DSH")
            self.quick_refresh_btn.setVisible(True)
            models = self.dsh_catalog.get("models") or []
            for m in models:
                self.quick_model_combo.addItem(m["display_label"], m["key"])
            dsh_cfg = self.cfg.get("dsh") or {}
            target_key = f"{dsh_cfg.get('provider', '')}::{dsh_cfg.get('model', '')}"
            idx = self.quick_model_combo.findData(target_key)
            if idx >= 0:
                self.quick_model_combo.setCurrentIndex(idx)
        else:
            self.quick_backend_lbl.setText("🔌 API")
            self.quick_refresh_btn.setVisible(False)
            for p in self.cfg.get("profiles") or []:
                self.quick_model_combo.addItem(f"{p['name']} ({p.get('model', '')})", p["id"])
            idx = self.quick_model_combo.findData(self.cfg.get("active_profile_id"))
            if idx >= 0:
                self.quick_model_combo.setCurrentIndex(idx)
        self.quick_model_combo.blockSignals(False)
        self._populate_effort_combos()

    def _on_quick_model_changed(self) -> None:
        val = self.quick_model_combo.currentData()
        if not val:
            return
        if self.cfg.get("backend") == "deepseek-harness":
            if "::" in val:
                prov, mid = val.split("::", 1)
                self.cfg.setdefault("dsh", {})["provider"] = prov
                self.cfg["dsh"]["model"] = mid
                self.dsh_model_combo.blockSignals(True)
                idx = self.dsh_model_combo.findData(val)
                if idx >= 0:
                    self.dsh_model_combo.setCurrentIndex(idx)
                self.dsh_model_combo.blockSignals(False)
        else:
            self.cfg["active_profile_id"] = val
            self.profile_combo.blockSignals(True)
            idx = self.profile_combo.findData(val)
            if idx >= 0:
                self.profile_combo.setCurrentIndex(idx)
            self.profile_combo.blockSignals(False)
            self._populate_profile_fields()
        self._populate_effort_combos()
        save_config(self.cfg)

    def _on_backend_mode_switched(self, backend: str) -> None:
        self.cfg["backend"] = backend
        is_dsh = backend == "deepseek-harness"
        self.dsh_mode_btn.setChecked(is_dsh)
        self.api_mode_btn.setChecked(not is_dsh)
        self.backend_stack.setCurrentIndex(0 if is_dsh else 1)
        self._sync_quick_model_bar()
        save_config(self.cfg)

    def _load_settings_into_ui(self) -> None:
        backend = self.cfg.get("backend", "deepseek-harness")
        is_dsh = backend == "deepseek-harness"
        self.dsh_mode_btn.setChecked(is_dsh)
        self.api_mode_btn.setChecked(not is_dsh)
        self.backend_stack.setCurrentIndex(0 if is_dsh else 1)

        self.profile_combo.blockSignals(True)
        self.profile_combo.clear()
        for p in self.cfg["profiles"]:
            self.profile_combo.addItem(p["name"], p["id"])
        active_id = self.cfg.get("active_profile_id")
        idx = self.profile_combo.findData(active_id)
        if idx >= 0:
            self.profile_combo.setCurrentIndex(idx)
        self.profile_combo.blockSignals(False)
        self._populate_profile_fields()

        self.glossary_edit.setPlainText("\n".join(self.cfg.get("glossary", [])))
        self.dock_cb.setChecked(self.cfg["ui"].get("dock_to_word", True))
        self.width_spin.setValue(int(self.cfg["ui"].get("sidebar_width", 450)))
        self._sync_quick_model_bar()

    def _populate_profile_fields(self) -> None:
        pid = self.profile_combo.currentData()
        profile = next((p for p in self.cfg["profiles"] if p["id"] == pid), self.cfg["profiles"][0])
        self.base_url_edit.setText(profile.get("base_url", ""))
        self.api_key_edit.setText(profile.get("api_key", ""))
        self.model_edit.setText(profile.get("model", ""))
        self.temp_spin.setValue(float(profile.get("temperature", 0.3)))

    def _on_profile_changed(self) -> None:
        self.cfg["active_profile_id"] = self.profile_combo.currentData()
        self._populate_profile_fields()
        self._sync_quick_model_bar()

    def _collect_current_profile_into_cfg(self) -> Dict:
        if self.cfg.get("backend") == "deepseek-harness":
            key = self.dsh_model_combo.currentData()
            if key and "::" in key:
                prov, mid = key.split("::", 1)
                self.cfg.setdefault("dsh", {})["provider"] = prov
                self.cfg["dsh"]["model"] = mid
            eff = self.dsh_effort_combo.currentData()
            if eff:
                self.cfg.setdefault("dsh", {})["reasoning_effort"] = str(eff)
            return get_active_profile(self.cfg)

        pid = self.profile_combo.currentData()
        self.cfg["active_profile_id"] = pid
        for p in self.cfg["profiles"]:
            if p["id"] == pid:
                p["base_url"] = self.base_url_edit.text().strip()
                p["api_key"] = self.api_key_edit.text().strip()
                p["model"] = self.model_edit.text().strip()
                p["temperature"] = float(self.temp_spin.value())
                eff = self.api_effort_combo.currentData()
                if eff:
                    p["reasoning_effort"] = str(eff)
                return p
        return get_active_profile(self.cfg)

    def _on_save_settings(self) -> None:
        self._collect_current_profile_into_cfg()
        terms = [
            line.strip()
            for line in self.glossary_edit.toPlainText().splitlines()
            if line.strip()
        ]
        self.cfg["glossary"] = terms
        self.cfg["ui"]["dock_to_word"] = self.dock_cb.isChecked()
        self.cfg["ui"]["sidebar_width"] = int(self.width_spin.value())
        self.cfg["ui"]["attach_summary_comment"] = self.attach_comment_cb.isChecked()
        save_config(self.cfg)
        self._sync_quick_model_bar()
        self._last_word_geom = None
        self.conn_status_lbl.setText("✅ 配置已保存至 config.json")
        self.conn_status_lbl.setStyleSheet("color: #047857; font-size: 12px;")

    def _on_test_connection(self) -> None:
        self._collect_current_profile_into_cfg()
        self.test_conn_btn.setEnabled(False)
        self.dsh_test_btn.setEnabled(False)
        self.conn_status_lbl.setText("⏳ 正在测试模型连接...")
        self.conn_status_lbl.setStyleSheet("color: #475569; font-size: 12px;")
        self.test_worker = TestConnWorker(copy.deepcopy(self.cfg))
        self.test_worker.done.connect(self._on_test_done)
        self.test_worker.start()

    def _on_test_done(self, ok: bool, msg: str) -> None:
        self.test_conn_btn.setEnabled(True)
        self.dsh_test_btn.setEnabled(True)
        self.conn_status_lbl.setText(("✅ " if ok else "❌ ") + msg)
        self.conn_status_lbl.setStyleSheet(
            f"color: {'#047857' if ok else '#B91C1C'}; font-size: 12px;"
        )

    # --- Polish workflow ---
    def _read_word_selection(self) -> Optional[SelectionSnapshot]:
        try:
            snap = extract_selection()
            self.snapshot = snap
            return snap
        except WordBridgeError as exc:
            QMessageBox.warning(self, "读取 Word 选区失败", str(exc))
            return None

    def _on_read_selection_polish(self) -> None:
        snap = self._read_word_selection()
        if not snap:
            return
        self.orig_preview.setPlainText(snap.display_text)
        c_cite = snap.counts.get("cite", 0)
        c_eq = snap.counts.get("eq", 0)
        c_obj = snap.counts.get("obj", 0)
        mode_tag = "自动识别当前段" if snap.auto_expanded_paragraph else "已选中区域"
        badge_txt = f"🔒 {mode_tag} · {c_cite} 引文 · {c_eq} 公式 · {c_obj} 对象"
        self.prot_badge.setText(badge_txt)
        self.prot_badge.setToolTip(badge_txt)

        if snap.has_existing_revisions:
            self.rev_warn_lbl.setText(
                "⚠️ 所选段落包含未接受的修订标记或隐藏文本，应用时仅支持「仅插批注」（请先接受/拒绝原修订后再使用修订模式润色）。"
            )
            self.rev_warn_lbl.show()
        else:
            self.rev_warn_lbl.hide()

        self.apply_track_btn.setEnabled(False)
        self.apply_comment_only_btn.setEnabled(False)
        self.copy_result_btn.setEnabled(False)
        self.diff_browser.clear()
        self.plain_result_edit.clear()
        self.notes_box.clear()
        self.ph_status_lbl.setText("已就绪，点击「开始润色」")
        self.ph_status_lbl.setObjectName("BadgeInfo")
        self.ph_status_lbl.style().polish(self.ph_status_lbl)

    def _selected_polish_level(self) -> str:
        for key, btn in self.level_buttons.items():
            if btn.isChecked():
                return key
        return "standard"

    def _on_start_or_stop_polish(self) -> None:
        if self.polish_worker is not None and self.polish_worker.isRunning():
            self.polish_worker.cancel()
            self.start_polish_btn.setText("✨ 开始润色")
            self.start_polish_btn.setObjectName("PrimaryBtn")
            self.start_polish_btn.style().polish(self.start_polish_btn)
            self.ph_status_lbl.setText("已停止生成")
            return

        if self.snapshot is None:
            if not self._on_read_selection_polish() and self.snapshot is None:
                return

        profile = self._collect_current_profile_into_cfg()
        if self.cfg.get("backend") == "openai-api":
            if not profile.get("api_key") and "127.0.0.1" not in profile.get("base_url", ""):
                QMessageBox.information(self, "需要配置 API", "请先在「设置与术语」选项卡中填写 API Key 并保存。")
                self.tabs.setCurrentIndex(2)
                return

        level = self._selected_polish_level()
        section = self.section_combo.currentData() or "general"
        self.cfg["ui"]["default_level"] = level
        self.cfg["ui"]["default_section"] = section

        messages = build_polish_messages(
            self.snapshot.tokenized_text,
            level=level,
            section=section,
            glossary=self.cfg.get("glossary", []),
            extra_instruction=self.extra_inst_edit.text(),
        )

        self.polished_segments = []
        self.placeholders_valid = False
        self.apply_track_btn.setEnabled(False)
        self.apply_comment_only_btn.setEnabled(False)
        self.copy_result_btn.setEnabled(False)
        self.diff_browser.clear()
        self.plain_result_edit.clear()
        self.notes_box.clear()

        self.start_polish_btn.setText("⏹ 停止")
        self.start_polish_btn.setObjectName("DangerBtn")
        self.start_polish_btn.style().polish(self.start_polish_btn)
        self.ph_status_lbl.setText("⏳ 正在连接模型润色...")

        self.polish_worker = StreamLLMWorker(copy.deepcopy(self.cfg), messages)
        self.polish_worker.reasoning_started.connect(
            lambda: self.ph_status_lbl.setText("🧠 模型深度思考中...")
        )
        self.polish_worker.chunk_received.connect(self._on_polish_chunk)
        self.polish_worker.finished_ok.connect(self._on_polish_finished)
        self.polish_worker.failed.connect(self._on_polish_failed)
        self.polish_worker.start()

    def _on_polish_chunk(self, accumulated: str) -> None:
        body, notes = parse_polish_response(accumulated)
        self.polished_body = body
        self.polished_notes = notes
        self.ph_status_lbl.setText("✍️ 正在流式生成...")
        self.plain_result_edit.setPlainText(format_text_for_display(body))
        if self.snapshot:
            self.diff_browser.setHtml(render_html_diff(self.snapshot.tokenized_text, body))
        if notes:
            self.notes_box.setPlainText(notes)

    def _on_polish_finished(self, full_text: str) -> None:
        self.start_polish_btn.setText("✨ 开始润色")
        self.start_polish_btn.setObjectName("PrimaryBtn")
        self.start_polish_btn.style().polish(self.start_polish_btn)

        if not self.snapshot or not full_text.strip():
            self.ph_status_lbl.setText("未收到有效输出")
            return

        body, notes = parse_polish_response(full_text)
        self.polished_body = body
        self.polished_notes = notes
        self._refresh_polish_view()
        self.notes_box.setPlainText(notes or "（模型未额外输出修改说明）")

        ok, err_msg, segs = validate_placeholders(
            self.snapshot.tokenized_text, body, self.snapshot.expected_tokens
        )
        self.placeholders_valid = ok
        self.polished_segments = segs

        if ok:
            self.ph_status_lbl.setText("✅ 引文/公式占位符 100% 完整")
            self.ph_status_lbl.setToolTip("所有引文、公式与对象占位符均完整保留")
            self.ph_status_lbl.setObjectName("BadgeOk")
            self.apply_track_btn.setEnabled(not self.snapshot.has_existing_revisions)
        else:
            self.ph_status_lbl.setText(f"⚠️ {err_msg}")
            self.ph_status_lbl.setToolTip(err_msg)
            self.ph_status_lbl.setObjectName("BadgeErr")
            self.apply_track_btn.setEnabled(False)
        self.ph_status_lbl.style().polish(self.ph_status_lbl)

        self.apply_comment_only_btn.setEnabled(True)
        self.copy_result_btn.setEnabled(True)

    def _on_polish_failed(self, err: str) -> None:
        self.start_polish_btn.setText("✨ 开始润色")
        self.start_polish_btn.setObjectName("PrimaryBtn")
        self.start_polish_btn.style().polish(self.start_polish_btn)
        self.ph_status_lbl.setText("❌ 润色失败")
        self.ph_status_lbl.setObjectName("BadgeErr")
        self.ph_status_lbl.style().polish(self.ph_status_lbl)
        QMessageBox.warning(self, "润色失败", err)

    def _refresh_polish_view(self) -> None:
        show_plain = self.view_mode_btn.isChecked()
        self.view_mode_btn.setText("切换: 红线对比" if show_plain else "切换: 纯文本")
        if show_plain:
            self.diff_browser.hide()
            self.plain_result_edit.setPlainText(format_text_for_display(self.polished_body))
            self.plain_result_edit.show()
        else:
            self.plain_result_edit.hide()
            if self.snapshot:
                self.diff_browser.setHtml(
                    render_html_diff(self.snapshot.tokenized_text, self.polished_body)
                )
            self.diff_browser.show()

    def _on_apply_track_changes(self) -> None:
        if not self.snapshot or not self.placeholders_valid:
            return
        try:
            summary = self.polished_notes if self.attach_comment_cb.isChecked() else ""
            res = apply_polished_with_track_changes(
                self.snapshot,
                self.polished_segments,
                attach_summary_comment=summary,
            )
            self.ph_status_lbl.setText(
                f"✅ 已写入 Word 修订模式（共 {res['edits_applied']} 处修订，可 Ctrl+Z 一键撤销）"
            )
            self.apply_track_btn.setEnabled(False)
        except WordBridgeError as exc:
            QMessageBox.warning(self, "应用到 Word 失败", str(exc))

    def _on_apply_comment_only(self) -> None:
        if not self.snapshot or not self.polished_body:
            return
        comment_text = f"[SCI AI 润色建议]\n{self.polished_body}"
        if self.polished_notes:
            comment_text += f"\n\n修改说明:\n{self.polished_notes}"
        try:
            apply_single_comment_on_selection(self.snapshot, comment_text)
            self.ph_status_lbl.setText("✅ 已作为批注插入 Word")
        except WordBridgeError as exc:
            QMessageBox.warning(self, "插入批注失败", str(exc))

    def _on_copy_polished(self) -> None:
        if self.polished_body:
            QApplication.clipboard().setText(self.polished_body)
            self.ph_status_lbl.setText("📋 已复制润色结果到剪贴板")

    # --- Reviewer comment workflow ---
    def _on_read_selection_review(self) -> None:
        snap = self._read_word_selection()
        if not snap:
            return
        self.rev_status_lbl.setText(
            f"已读取 {len(snap.plain_text)} 字符（{snap.doc_name}），点击下方按钮开始审稿分析。"
        )

    def _on_start_review(self) -> None:
        if self.snapshot is None:
            self._on_read_selection_review()
            if self.snapshot is None:
                return

        profile = self._collect_current_profile_into_cfg()
        if self.cfg.get("backend") == "openai-api":
            if not profile.get("api_key") and "127.0.0.1" not in profile.get("base_url", ""):
                QMessageBox.information(self, "需要配置 API", "请先在「设置与术语」中填写 API Key。")
                self.tabs.setCurrentIndex(2)
                return

        focus = self.rev_focus_combo.currentData() or "comprehensive"
        messages = build_review_messages(
            self.snapshot.plain_text, focus=focus, glossary=self.cfg.get("glossary", [])
        )
        self.rev_start_btn.setEnabled(False)
        self.apply_comments_btn.setEnabled(False)
        self.rev_list.clear()
        self.rev_status_lbl.setText("⏳ 正在进行审稿人视角分析...")

        self.review_worker = StreamLLMWorker(copy.deepcopy(self.cfg), messages)
        self.review_worker.finished_ok.connect(self._on_review_finished)
        self.review_worker.failed.connect(self._on_review_failed)
        self.review_worker.start()

    def _on_review_finished(self, full_text: str) -> None:
        self.rev_start_btn.setEnabled(True)
        try:
            items = parse_review_response(full_text)
        except Exception as exc:
            self.rev_status_lbl.setText(f"❌ 解析审稿意见失败: {exc}")
            return

        self.review_items = items
        self.rev_list.clear()
        for idx, item in enumerate(items):
            display = f"[{item['category']}] 「{item['quote']}」\n{item['comment']}"
            lw_item = QListWidgetItem(display)
            lw_item.setFlags(lw_item.flags() | Qt.ItemIsUserCheckable)
            lw_item.setCheckState(Qt.Checked)
            lw_item.setData(Qt.UserRole, idx)
            self.rev_list.addItem(lw_item)

        self.rev_status_lbl.setText(f"✅ 共生成 {len(items)} 条审稿批注，勾选后点击下方按钮写入 Word。")
        self.apply_comments_btn.setEnabled(len(items) > 0)

    def _on_review_failed(self, err: str) -> None:
        self.rev_start_btn.setEnabled(True)
        self.rev_status_lbl.setText("❌ 审稿分析失败")
        QMessageBox.warning(self, "审稿分析失败", err)

    def _on_write_reviewer_comments(self) -> None:
        if not self.snapshot or not self.review_items:
            return
        selected: List[Dict[str, str]] = []
        for i in range(self.rev_list.count()):
            lw_item = self.rev_list.item(i)
            if lw_item.checkState() == Qt.Checked:
                idx = lw_item.data(Qt.UserRole)
                selected.append(self.review_items[idx])

        if not selected:
            QMessageBox.information(self, "提示", "请至少勾选一条审稿意见。")
            return

        try:
            count = apply_reviewer_comments(self.snapshot, selected)
            self.rev_status_lbl.setText(f"✅ 已成功向 Word 写入 {count} 条审稿批注！")
        except WordBridgeError as exc:
            QMessageBox.warning(self, "写入批注失败", str(exc))


def main() -> None:
    cfg = load_config()
    port = int(cfg.get("server_port", 18765))

    # Single-instance check: if already running, ask it to show/toggle and exit
    if send_local_command(port, "toggle", timeout=0.4):
        return

    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)

    win = WordSciAISidebar()
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
