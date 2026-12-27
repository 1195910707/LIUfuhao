# -*- coding: utf-8 -*-
"""Word-level diff computation, placeholder integrity validation, and HTML diff rendering."""

from __future__ import annotations

import difflib
import html
import re
from dataclasses import dataclass
from typing import List, Tuple

TOKEN_RE = re.compile(r"[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*|\s+|[^\w\s]")
PLACEHOLDER_RE = re.compile(r"\[\[((?:CITE|FIELD|EQ|OBJ|PARA)_\d+)(?::[^\]]*)?\]\]")
PARA_TOKEN_RE = re.compile(r"\[\[PARA_\d+(?::[^\]]*)?\]\]")
DIFF_TOKEN_RE = re.compile(
    r"\[\[(?:CITE|FIELD|EQ|OBJ|PARA)_\d+(?::[^\]]*)?\]\]|[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*|\s+|[^\w\s]"
)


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


def _extract_token_id(token: str) -> str:
    m = PLACEHOLDER_RE.fullmatch(token.strip())
    return m.group(1) if m else token.strip()


def format_text_for_display(text: str) -> str:
    """Normalize [[PARA_N]] tokens to newlines for clean preview and diffing."""
    return PARA_TOKEN_RE.sub("\n", text or "")


def validate_placeholders(
    orig_tokenized: str,
    polished_tokenized: str,
    expected_tokens: List[str],
) -> Tuple[bool, str, List[str]]:
    """
    Verify that every expected placeholder ID appears in `polished_tokenized`
    with exact count (1 each) and exact order, and split `polished_tokenized`
    into `len(expected_tokens) + 1` editable prose segments.
    """
    matches = list(PLACEHOLDER_RE.finditer(polished_tokenized))
    if not expected_tokens:
        if matches:
            return False, f"模型意外生成了占位符: {matches[0].group(0)}", []
        return True, "", [polished_tokenized]

    expected_ids = [_extract_token_id(t) for t in expected_tokens]
    found_ids = [m.group(1) for m in matches]

    if found_ids != expected_ids:
        missing = [tok for tok, tid in zip(expected_tokens, expected_ids) if tid not in found_ids]
        extra = [m.group(0) for m in matches if m.group(1) not in expected_ids]
        if missing:
            return False, f"模型丢失了受保护占位符: {missing[0]}", []
        if extra:
            return False, f"模型篡改或新增了占位符: {extra[0]}", []
        if len(found_ids) != len(expected_ids):
            return (
                False,
                f"占位符数量不匹配（预期 {len(expected_ids)} 个，实际 {len(found_ids)} 个）",
                [],
            )
        return False, "占位符顺序被打乱，已阻止写入以保护引文/公式", []

    segments: List[str] = []
    cursor = 0
    for m in matches:
        segments.append(polished_tokenized[cursor : m.start()])
        cursor = m.end()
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
    orig_norm = format_text_for_display(orig_text)
    new_norm = format_text_for_display(polished_text)
    orig_strs = [m.group(0) for m in DIFF_TOKEN_RE.finditer(orig_norm)]
    new_strs = [m.group(0) for m in DIFF_TOKEN_RE.finditer(new_norm)]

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
  font-size: 13px;
  line-height: 160%;
  color: #1E293B;
  margin: 6px 8px;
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
