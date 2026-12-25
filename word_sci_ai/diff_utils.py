# -*- coding: utf-8 -*-
"""Word-level diff computation, placeholder integrity validation, and HTML diff rendering."""

from __future__ import annotations

import difflib
import html
import re
from dataclasses import dataclass
from typing import List, Tuple

TOKEN_RE = re.compile(r"[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*|\s+|[^\w\s]")
PLACEHOLDER_RE = re.compile(r"\[\[(?:CITE|FIELD|EQ|OBJ|PARA)_\d+(?::[^\]]*)?\]\]")


@dataclass
class CharEdit:
    """Single character-offset edit against the original segment string."""

    orig_start: int
    orig_end: int
    replacement: str


def tokenize_words(text: str) -> List[Tuple[str, int, int]]:
    """Split text into (token, start_char_idx, end_char_idx) preserving whitespace and hyphenated terms."""
    return [(m.group(0), m.start(), m.end()) for m in TOKEN_RE.finditer(text)]


def compute_char_edits(orig: str, new: str) -> List[CharEdit]:
    """Map word-level difflib opcodes to exact character-offset edits on `orig`."""
    if orig == new:
        return []

    orig_tokens = tokenize_words(orig)
    new_tokens = tokenize_words(new)

    orig_strs = [t[0] for t in orig_tokens]
    new_strs = [t[0] for t in new_tokens]

    matcher = difflib.SequenceMatcher(a=orig_strs, b=new_strs, autojunk=False)
    edits: List[CharEdit] = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue

        if i1 < i2:
            c_start = orig_tokens[i1][1]
            c_end = orig_tokens[i2 - 1][2]
        else:
            c_start = orig_tokens[i1][1] if i1 < len(orig_tokens) else len(orig)
            c_end = c_start

        replacement = "".join(new_strs[j1:j2]) if j1 < j2 else ""
        edits.append(CharEdit(orig_start=c_start, orig_end=c_end, replacement=replacement))

    return edits


def validate_placeholders(
    orig_tokenized: str,
    polished_tokenized: str,
    expected_tokens: List[str],
) -> Tuple[bool, str, List[str]]:
    """
    Verify that every expected placeholder token appears in `polished_tokenized`
    with exact string match, exact count (1 each), and exact order, and split
    `polished_tokenized` into `len(expected_tokens) + 1` editable prose segments.
    """
    if not expected_tokens:
        found = PLACEHOLDER_RE.findall(polished_tokenized)
        if found:
            return False, f"模型意外生成了占位符: {found[0]}", []
        return True, "", [polished_tokenized]

    found_tokens = PLACEHOLDER_RE.findall(polished_tokenized)
    if found_tokens != expected_tokens:
        missing = [t for t in expected_tokens if t not in found_tokens]
        extra = [t for t in found_tokens if t not in expected_tokens]
        if missing:
            return False, f"模型丢失了受保护占位符: {missing[0]}", []
        if extra:
            return False, f"模型篡改或新增了占位符: {extra[0]}", []
        if len(found_tokens) != len(expected_tokens):
            return (
                False,
                f"占位符数量不匹配（预期 {len(expected_tokens)} 个，实际 {len(found_tokens)} 个）",
                [],
            )
        return False, "占位符顺序被打乱，已阻止写入以保护引文/公式", []

    segments: List[str] = []
    cursor = 0
    for token in expected_tokens:
        idx = polished_tokenized.find(token, cursor)
        if idx == -1:
            return False, f"未能定位占位符: {token}", []
        segments.append(polished_tokenized[cursor:idx])
        cursor = idx + len(token)
    segments.append(polished_tokenized[cursor:])

    if len(segments) != len(expected_tokens) + 1:
        return False, "分段数量与预期不符", []

    return True, "", segments


def _format_display_segment(text: str, css_class: str = "") -> str:
    """Escape text for HTML and style protected placeholder badges nicely."""
    parts: List[str] = []
    last = 0
    for m in PLACEHOLDER_RE.finditer(text):
        plain = text[last : m.start()]
        if plain:
            escaped = html.escape(plain).replace("\n", "<br/>")
            parts.append(f'<span class="{css_class}">{escaped}</span>' if css_class else escaped)
        tok = m.group(0)
        if tok.startswith("[[PARA_"):
            parts.append("<br/>")
        else:
            parts.append(f'<span class="ph-badge">{html.escape(tok)}</span>')
        last = m.end()
    tail = text[last:]
    if tail:
        escaped = html.escape(tail).replace("\n", "<br/>")
        parts.append(f'<span class="{css_class}">{escaped}</span>' if css_class else escaped)
    return "".join(parts)


def render_html_diff(orig_text: str, polished_text: str) -> str:
    """Render word-level redline diff as clean HTML for PyQt5 QTextBrowser."""
    orig_tokens = tokenize_words(orig_text)
    new_tokens = tokenize_words(polished_text)
    orig_strs = [t[0] for t in orig_tokens]
    new_strs = [t[0] for t in new_tokens]

    matcher = difflib.SequenceMatcher(a=orig_strs, b=new_strs, autojunk=False)
    chunks: List[str] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        a_seg = "".join(orig_strs[i1:i2])
        b_seg = "".join(new_strs[j1:j2])
        if tag == "equal":
            chunks.append(_format_display_segment(a_seg))
        elif tag == "delete":
            chunks.append(_format_display_segment(a_seg, "diff-del"))
        elif tag == "insert":
            chunks.append(_format_display_segment(b_seg, "diff-ins"))
        elif tag == "replace":
            chunks.append(_format_display_segment(a_seg, "diff-del"))
            chunks.append(_format_display_segment(b_seg, "diff-ins"))

    body = "".join(chunks)
    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<style>
body {{
  font-family: "Segoe UI", "Times New Roman", "Microsoft YaHei UI", sans-serif;
  font-size: 13.5px;
  line-height: 1.65;
  color: #1E293B;
  margin: 4px 6px;
  word-wrap: break-word;
}}
.diff-del {{
  background-color: #FEE2E2;
  color: #B91C1C;
  text-decoration: line-through;
  padding: 1px 2px;
  border-radius: 3px;
}}
.diff-ins {{
  background-color: #DCFCE7;
  color: #15803D;
  font-weight: 500;
  padding: 1px 2px;
  border-radius: 3px;
}}
.ph-badge {{
  background-color: #EFF6FF;
  color: #1D4ED8;
  border: 1px solid #BFDBFE;
  border-radius: 4px;
  padding: 0px 4px;
  font-size: 11.5px;
  font-family: Consolas, monospace;
}}
</style>
</head>
<body>{body}</body>
</html>"""
