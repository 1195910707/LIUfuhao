"""Windows clipboard (CF_HTML + marker) and SendInput Ctrl+V helpers."""

from __future__ import annotations

import contextlib
import ctypes
import time
from dataclasses import dataclass
from typing import Iterator, Optional

import win32clipboard
import win32con

CF_HTML = win32clipboard.RegisterClipboardFormat("HTML Format")
CF_MARKER = win32clipboard.RegisterClipboardFormat("WebMath2Word_Converted_v1")
CF_MATHML = win32clipboard.RegisterClipboardFormat("MathML")
CF_MATHML_PRES = win32clipboard.RegisterClipboardFormat("MathML Presentation")


@dataclass
class ClipboardSnapshot:
    text: Optional[str]
    cf_html: Optional[str]
    has_our_marker: bool
    is_from_word: bool


@contextlib.contextmanager
def open_clipboard_with_retry(retries: int = 12, delay: float = 0.04) -> Iterator[None]:
    """Open Windows clipboard with retry to avoid transient lock errors right after Ctrl+C."""
    last_err: Optional[Exception] = None
    for _ in range(retries):
        try:
            win32clipboard.OpenClipboard()
            try:
                yield
            finally:
                win32clipboard.CloseClipboard()
            return
        except Exception as exc:
            last_err = exc
            time.sleep(delay)
    if last_err is not None:
        raise last_err


def _decode_cf_html(raw: bytes) -> str:
    """Decode CF_HTML bytes and return the HTML content."""
    text = raw.decode("utf-8", errors="replace").rstrip("\x00")
    # If StartFragment / EndFragment markers exist, return full HTML starting at <html or StartHTML
    idx_html = text.lower().find("<html")
    if idx_html != -1:
        return text[idx_html:]
    idx_frag = text.find("<!--StartFragment-->")
    if idx_frag != -1:
        end_frag = text.find("<!--EndFragment-->")
        if end_frag != -1:
            return text[idx_frag + len("<!--StartFragment-->"):end_frag]
    return text


def read_clipboard(
    skip_if_marked: bool = False,
    max_text_chars: int = 0,
    max_html_bytes: int = 0,
) -> ClipboardSnapshot:
    """Read text, HTML, and origin flags from the Windows clipboard."""
    text: Optional[str] = None
    cf_html: Optional[str] = None
    has_marker = False
    is_from_word = False

    with open_clipboard_with_retry():
        has_marker = bool(win32clipboard.IsClipboardFormatAvailable(CF_MARKER))
        if skip_if_marked and has_marker:
            return ClipboardSnapshot(
                text=None,
                cf_html=None,
                has_our_marker=True,
                is_from_word=False,
            )
        if win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
            val = win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT)
            if isinstance(val, str):
                if max_text_chars <= 0 or len(val) <= max_text_chars:
                    text = val
        if win32clipboard.IsClipboardFormatAvailable(CF_HTML):
            raw_html = win32clipboard.GetClipboardData(CF_HTML)
            if isinstance(raw_html, bytes):
                if max_html_bytes <= 0 or len(raw_html) <= max_html_bytes:
                    cf_html = _decode_cf_html(raw_html)
            elif isinstance(raw_html, str):
                if max_html_bytes <= 0 or len(raw_html) <= max_html_bytes:
                    cf_html = raw_html
            if cf_html:
                low = cf_html.lower()
                is_from_word = (
                    'content="word.document"' in low
                    or "urn:schemas-microsoft-com:office:word" in low
                )

    return ClipboardSnapshot(
        text=text,
        cf_html=cf_html,
        has_our_marker=has_marker,
        is_from_word=is_from_word,
    )


def build_cf_html_bytes(html_document: str) -> bytes:
    """Build a valid Windows CF_HTML payload with exact 10-digit UTF-8 byte offsets."""
    header_tmpl = (
        "Version:0.9\r\n"
        "StartHTML:{start_html:010d}\r\n"
        "EndHTML:{end_html:010d}\r\n"
        "StartFragment:{start_frag:010d}\r\n"
        "EndFragment:{end_frag:010d}\r\n"
    )
    dummy_header = header_tmpl.format(
        start_html=0, end_html=0, start_frag=0, end_frag=0
    ).encode("utf-8")
    body_bytes = html_document.encode("utf-8")

    start_marker = b"<!--StartFragment-->"
    end_marker = b"<!--EndFragment-->"
    start_html = len(dummy_header)
    end_html = start_html + len(body_bytes)

    if start_marker in body_bytes and end_marker in body_bytes:
        start_frag = start_html + body_bytes.index(start_marker) + len(start_marker)
        end_frag = start_html + body_bytes.index(end_marker)
    else:
        start_frag = start_html
        end_frag = end_html

    header = header_tmpl.format(
        start_html=start_html,
        end_html=end_html,
        start_frag=start_frag,
        end_frag=end_frag,
    ).encode("utf-8")
    return header + body_bytes


def write_word_clipboard(word_html_doc: str, plain_text: str) -> None:
    """Atomically write CF_HTML, CF_UNICODETEXT, and our marker to the Windows clipboard."""
    cf_html_bytes = build_cf_html_bytes(word_html_doc)
    with open_clipboard_with_retry():
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(CF_HTML, cf_html_bytes)
        win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, plain_text)
        win32clipboard.SetClipboardData(CF_MARKER, b"WebMath2Word_v1\x00")


def write_mathtype_clipboard(text: str, mathml_str: Optional[str] = None) -> None:
    """Silently write MathType source (text + optional MathML formats) with loop-prevention marker."""
    with open_clipboard_with_retry():
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
        if mathml_str:
            mml_bytes = mathml_str.encode("utf-8")
            win32clipboard.SetClipboardData(CF_MATHML, mml_bytes)
            win32clipboard.SetClipboardData(CF_MATHML_PRES, mml_bytes)
        win32clipboard.SetClipboardData(CF_MARKER, b"WebMath2Word_v1\x00")


# ------------------------------------------------------------------
# Win32 SendInput Ctrl+V helper (for Ctrl+Alt+V global hotkey)
# ------------------------------------------------------------------

_INPUT_KEYBOARD = 1
_KEYEVENTF_KEYUP = 0x0002
_VK_SHIFT = 0x10
_VK_CONTROL = 0x11
_VK_MENU = 0x12  # Alt
_VK_LCONTROL = 0xA2
_VK_RCONTROL = 0xA3
_VK_LMENU = 0xA4
_VK_RMENU = 0xA5
_VK_LSHIFT = 0xA0
_VK_RSHIFT = 0xA1
_VK_V = 0x56


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [
        ("wVk", ctypes.c_ushort),
        ("wScan", ctypes.c_ushort),
        ("dwFlags", ctypes.c_ulong),
        ("time", ctypes.c_ulong),
        ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong)),
    ]


class _INPUT_UNION(ctypes.Union):
    _fields_ = [("ki", _KEYBDINPUT)]


class _INPUT(ctypes.Structure):
    _fields_ = [("type", ctypes.c_ulong), ("union", _INPUT_UNION)]


def _key_event(vk: int, key_up: bool = False) -> _INPUT:
    flags = _KEYEVENTF_KEYUP if key_up else 0
    return _INPUT(
        type=_INPUT_KEYBOARD,
        union=_INPUT_UNION(ki=_KEYBDINPUT(wVk=vk, wScan=0, dwFlags=flags, time=0, dwExtraInfo=None)),
    )


def send_ctrl_v() -> None:
    """Release modifier keys if held and send a clean Ctrl+V keystroke."""
    user32 = ctypes.windll.user32

    # Wait briefly for user to release Alt/Shift from Ctrl+Alt+V
    deadline = time.monotonic() + 0.40
    while time.monotonic() < deadline:
        alt_down = (user32.GetAsyncKeyState(_VK_MENU) & 0x8000) != 0
        shift_down = (user32.GetAsyncKeyState(_VK_SHIFT) & 0x8000) != 0
        if not alt_down and not shift_down:
            break
        time.sleep(0.02)

    events = [
        _key_event(_VK_MENU, key_up=True),
        _key_event(_VK_LMENU, key_up=True),
        _key_event(_VK_RMENU, key_up=True),
        _key_event(_VK_SHIFT, key_up=True),
        _key_event(_VK_LSHIFT, key_up=True),
        _key_event(_VK_RSHIFT, key_up=True),
        _key_event(_VK_LCONTROL, key_up=True),
        _key_event(_VK_RCONTROL, key_up=True),
        _key_event(_VK_CONTROL, key_up=False),
        _key_event(_VK_V, key_up=False),
        _key_event(_VK_V, key_up=True),
        _key_event(_VK_CONTROL, key_up=True),
    ]
    arr = (_INPUT * len(events))(*events)
    user32.SendInput(len(events), ctypes.byref(arr), ctypes.sizeof(_INPUT))
