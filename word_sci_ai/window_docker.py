# -*- coding: utf-8 -*-
"""Win32 window tracker to dock the PyQt5 sidebar cleanly beside Microsoft Word."""

from __future__ import annotations

import ctypes
from ctypes import wintypes
from dataclasses import dataclass
from typing import Optional, Tuple

import win32con
import win32gui

HWND_TOPMOST = -1
HWND_NOTOPMOST = -2
SWP_NOACTIVATE = 0x0010
SWP_NOMOVE = 0x0002
SWP_NOSIZE = 0x0001

MONITOR_DEFAULTTONEAREST = 2


class RECT(ctypes.Structure):
    _fields_ = [
        ("left", wintypes.LONG),
        ("top", wintypes.LONG),
        ("right", wintypes.LONG),
        ("bottom", wintypes.LONG),
    ]


class MONITORINFO(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("rcMonitor", RECT),
        ("rcWork", RECT),
        ("dwFlags", wintypes.DWORD),
    ]


_user32 = ctypes.windll.user32


@dataclass
class WordWindowState:
    hwnd: int
    title: str
    rect: Tuple[int, int, int, int]
    work_rect: Tuple[int, int, int, int]
    is_maximized: bool
    is_minimized: bool
    is_foreground: bool


def find_active_word_window() -> Optional[WordWindowState]:
    """Find the most recently active visible Microsoft Word window (`OpusApp`) via Win32 only."""
    matches: list[int] = []

    def _enum_cb(hwnd: int, _: int) -> bool:
        if not win32gui.IsWindowVisible(hwnd):
            return True
        if win32gui.GetClassName(hwnd) == "OpusApp":
            matches.append(hwnd)
        return True

    win32gui.EnumWindows(_enum_cb, 0)
    if not matches:
        return None

    fg = win32gui.GetForegroundWindow()
    target_hwnd = fg if fg in matches else matches[0]
    title = win32gui.GetWindowText(target_hwnd) or "Microsoft Word"

    placement = win32gui.GetWindowPlacement(target_hwnd)
    show_cmd = placement[1]
    is_minimized = show_cmd == win32con.SW_SHOWMINIMIZED
    is_maximized = show_cmd == win32con.SW_SHOWMAXIMIZED

    rect = win32gui.GetWindowRect(target_hwnd)
    hmon = _user32.MonitorFromWindow(target_hwnd, MONITOR_DEFAULTTONEAREST)
    mi = MONITORINFO()
    mi.cbSize = ctypes.sizeof(MONITORINFO)
    if _user32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
        wr = mi.rcWork
        work_rect = (int(wr.left), int(wr.top), int(wr.right), int(wr.bottom))
    else:
        work_rect = (0, 0, 1920, 1040)

    return WordWindowState(
        hwnd=target_hwnd,
        title=title,
        rect=rect,
        work_rect=work_rect,
        is_maximized=is_maximized,
        is_minimized=is_minimized,
        is_foreground=(fg == target_hwnd),
    )


def compute_dock_geometry(
    word_state: WordWindowState, sidebar_width: int
) -> Tuple[int, int, int, int]:
    """Calculate (x, y, width, height) in physical pixels to dock flush against Word's right edge."""
    w_left, w_top, w_right, w_bottom = word_state.rect
    m_left, m_top, m_right, m_bottom = word_state.work_rect

    if word_state.is_maximized:
        ribbon_offset = 148
        top = m_top + ribbon_offset
        height = max(360, m_bottom - top - 8)
        left = m_right - sidebar_width - 8
        return (left, top, sidebar_width, height)

    # Normal window: try placing flush outside Word's right edge if it fits on the monitor
    if w_right + sidebar_width <= m_right + 8:
        left = w_right - 6
    else:
        left = max(m_left, w_right - sidebar_width - 8)

    top = max(m_top, w_top + 32)
    height = max(360, min(w_bottom - top - 8, m_bottom - top))
    return (left, top, sidebar_width, height)


def set_window_topmost(hwnd: int, topmost: bool) -> None:
    """Toggle HWND_TOPMOST / HWND_NOTOPMOST without stealing focus."""
    flag = HWND_TOPMOST if topmost else HWND_NOTOPMOST
    _user32.SetWindowPos(hwnd, flag, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE)
