"""Core LaTeX/KaTeX/MathJax to Microsoft Word (inline rich-text & OMML) conversion engine."""

from __future__ import annotations

import copy
import html
import json
import os
import re
import subprocess
import threading
import time
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union

from bs4 import BeautifulSoup, NavigableString, Tag
from lxml import etree

OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MML_NS = "http://www.w3.org/1998/Math/MathML"
CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0

RENDER_MODES = ("hybrid_text", "all_text", "omml")
DEFAULT_RENDER_MODE = "hybrid_text"
MATHTYPE_FORMATS = ("mathml", "latex_raw", "latex_inline", "latex_display")
DEFAULT_MATHTYPE_FORMAT = "mathml"

_INVISIBLE_MATH_CHARS = {"\u2061", "\u2062", "\u2063", "\u2064"}
_LOWER_GREEK_EXT = set("\u03f5\u03d1\u03f0\u03d5\u03f1\u03d6")
_REL_OPS = set("=<>≤≥≠≈≡∼≃≅∝∈∉⊂⊆⊃⊇→←↔↦⇒⇐⇔")
_BIN_OPS = set("+−-±∓×·∪∩⊕⊗∧∨")
_OPEN_DELIMS = set("([{⟨⟪⌈⌊")
_CLOSE_DELIMS = set(")]}⟩⟫⌉⌋")
_PUNCT_CHARS = set(",;:")
_PRIME_CHARS = set("′″‴'")
_ACCENT_MAP = {
    "^": "\u0302",
    "ˆ": "\u0302",
    "\u02c6": "\u0302",
    "\u0302": "\u0302",
    "¯": "\u0304",
    "‾": "\u0304",
    "−": "\u0304",
    "-": "\u0304",
    "\u00af": "\u0304",
    "\u203e": "\u0304",
    "\u0304": "\u0304",
    "~": "\u0303",
    "˜": "\u0303",
    "\u02dc": "\u0303",
    "\u0303": "\u0303",
    "˙": "\u0307",
    ".": "\u0307",
    "\u02d9": "\u0307",
    "\u0307": "\u0307",
    "¨": "\u0308",
    "\u00a8": "\u0308",
    "\u0308": "\u0308",
    "→": "\u20d7",
    "\u20d7": "\u20d7",
}
_INLINE_LIMIT_OPS = {"∑", "∏", "∫", "lim", "min", "max", "inf", "sup", "arg", "det", "limsup", "liminf"}


_EQ_NUM_RE = re.compile(
    r"^(?:\(\s*(?:\d+(?:\.\d+)*[a-zA-Z]?|[A-Z]\.\d+[a-zA-Z]?)\s*\)"
    r"|（\s*(?:\d+(?:\.\d+)*[a-zA-Z]?|[A-Z]\.\d+[a-zA-Z]?)\s*）"
    r"|\[\s*(?:\d+(?:\.\d+)*[a-zA-Z]?|[A-Z]\.\d+[a-zA-Z]?)\s*\])$"
)

_SPACING_CMD_LIST = (
    r"\\qquad|\\quad|\\enspace|\\thinspace|\\medspace|\\thickspace|\\hfill"
    r"|\\hspace\*?\{[^{}]*\}"
    r"|\\kern\s*[+-]?[0-9.]+[a-zA-Z]+"
    r"|\\mkern\s*[+-]?[0-9.]+[a-zA-Z]+"
    r"|\\[,;:! ]"
    r"|~"
)
_LEADING_SPACE_RE = re.compile(rf"^(?:[\s\u00a0\u200b\ufeff]+|{_SPACING_CMD_LIST})+")
_TRAILING_SPACE_RE = re.compile(rf"(?:[\s\u00a0\u200b\ufeff]+|{_SPACING_CMD_LIST})+$")

_EQ_NUM_CORE = r"(?:\d+(?:\.\d+)*[a-zA-Z]?|[A-Z]\.\d+[a-zA-Z]?)"
_EQ_NUM_END = (
    rf"(?:\\(?:text|mathrm|mbox)\s*\{{[^{{}}]*{_EQ_NUM_CORE}[^{{}}]*\}}"
    rf"|\(\s*{_EQ_NUM_CORE}\s*\)|（\s*{_EQ_NUM_CORE}\s*）|\[\s*{_EQ_NUM_CORE}\s*\])"
)
_TRAILING_EXPLICIT_EQNUM_RE = re.compile(
    rf"(?:\\qquad|\\quad|\\hfill|\\hspace\*?\{{[^{{}}]*\}}|\\[,;: ]|~|&)\s*{_EQ_NUM_END}\s*$"
)
_TRAILING_PUNCT_EQNUM_RE = re.compile(rf"([.,;])\s*{_EQ_NUM_END}\s*$")
_TRAILING_BARE_EQNUM_RE = re.compile(rf"\s+{_EQ_NUM_END}\s*$")
_LEADING_EQNUM_RE = re.compile(
    rf"^(?:\(\s*{_EQ_NUM_CORE}\s*\)|（\s*{_EQ_NUM_CORE}\s*）)\s*(?:\\qquad|\\quad|\\hspace\*?\{{[^{{}}]*\}}|\\[,;: ]|~|\s)+\s*"
)
_HAS_REL_RE = re.compile(r"(=|\\leq|\\geq|\\le\b|\\ge\b|<|>|\\approx|\\equiv|\\propto|\\to\b|\\in\b)")
_FUNC_OR_OP_BEFORE_RE = re.compile(
    r"(?:[+\-*/=<>]|\\(?:times|cdot|pm|mp|sin|cos|tan|cot|sec|csc|log|ln|exp|det|dim|min|max|sup|inf|arg|lim)|(?<![A-Za-z\\])[fghpqFGHPQ])\s*$"
)


def _strip_cmd_with_braces(text: str, cmd: str) -> str:
    """Remove all occurrences of \\cmd{...} or \\cmd*{...} supporting nested braces."""
    pat = re.compile(re.escape(cmd) + r"\*?\s*\{")
    while True:
        m = pat.search(text)
        if not m:
            break
        start = m.start()
        idx = m.end()
        depth = 1
        while idx < len(text) and depth > 0:
            if text[idx] == "{":
                depth += 1
            elif text[idx] == "}":
                depth -= 1
            idx += 1
        text = text[:start] + text[idx:]
    return text


def clean_latex_formula(tex: str, strip_eq_number: bool = True) -> str:
    """Clean outer delimiters, spacing commands, and equation numbers from LaTeX."""
    s = (tex or "").replace("\u00a0", " ").replace("\u200b", "").replace("\ufeff", "").strip()
    if not s:
        return ""

    # Unwrap outer math delimiters if present
    for open_d, close_d in (("$$", "$$"), (r"\[", r"\]"), (r"\(", r"\)"), ("$", "$")):
        if len(s) > len(open_d) + len(close_d) and s.startswith(open_d) and s.endswith(close_d):
            s = s[len(open_d):-len(close_d)].strip()
            break

    # Unwrap \begin{equation} / \begin{equation*}
    eq_m = re.match(r"^\\begin\{equation\*?\}([\s\S]*?)\\end\{equation\*?\}$", s)
    if eq_m:
        s = eq_m.group(1).strip()

    # Unwrap degenerate single-row \begin{aligned} / \begin{align*} from OCR
    al_m = re.match(r"^\\begin\{(aligned|align\*?)\}([\s\S]*?)\\end\{\1\}$", s)
    if al_m:
        inner = re.sub(r"\\\\\s*$", "", al_m.group(2).strip()).strip()
        if r"\\" not in inner:
            inner = re.sub(r"^(?:\{\s*\}\s*)?&\s*", "", inner).strip()
            if inner.startswith("{") and inner.endswith("}"):
                inner = inner[1:-1].strip()
            s = inner

    # Always remove labels/tags that don't render in MathType
    s = _strip_cmd_with_braces(s, r"\label")
    s = re.sub(r"\\(?:nonumber|notag)\b", "", s)

    if strip_eq_number:
        s = _strip_cmd_with_braces(s, r"\tag")
        s = re.sub(r"\\(?:l?eqno)\s+.*$", "", s)
        s = _TRAILING_EXPLICIT_EQNUM_RE.sub("", s)
        s = _TRAILING_PUNCT_EQNUM_RE.sub(r"\1", s)
        if _HAS_REL_RE.search(s):
            bm = _TRAILING_BARE_EQNUM_RE.search(s)
            if bm and not _FUNC_OR_OP_BEFORE_RE.search(s[:bm.start()]):
                s = s[:bm.start()]
        s = _LEADING_EQNUM_RE.sub("", s)

    # Iteratively strip leading and trailing spacing commands and whitespace
    prev = None
    while prev != s:
        prev = s
        s = _LEADING_SPACE_RE.sub("", s)
        s = _TRAILING_SPACE_RE.sub("", s)
        s = s.strip()

    return s


def _is_empty_or_space_mml(el: etree._Element) -> bool:
    tag = _localname(el)
    if tag in ("mspace", "mphantom"):
        return True
    if tag == "mtext":
        return not (el.text or "").replace("\u00a0", " ").strip() and len(el) == 0
    if tag == "mrow":
        return all(_is_empty_or_space_mml(c) for c in el if isinstance(c.tag, str)) and not (el.text or "").strip()
    return False


def _trim_outer_mathml_spaces(container: etree._Element) -> None:
    """Recursively remove leading/trailing <mspace> and boundary whitespace in MathML."""
    children = [c for c in container if isinstance(c.tag, str)]
    while children and _is_empty_or_space_mml(children[0]):
        container.remove(children[0])
        children = [c for c in container if isinstance(c.tag, str)]
    while children and _is_empty_or_space_mml(children[-1]):
        container.remove(children[-1])
        children = [c for c in container if isinstance(c.tag, str)]

    if len(children) == 1 and _localname(children[0]) == "mrow":
        _trim_outer_mathml_spaces(children[0])


def _trim_boundary_text_leaves(root: etree._Element) -> None:
    """Trim leading whitespace on first text leaf and trailing whitespace on last text leaf."""
    leaves = [
        el for el in root.iter()
        if isinstance(el.tag, str) and _localname(el) in ("mi", "mn", "mo", "mtext") and el.text
    ]
    if leaves:
        leaves[0].text = leaves[0].text.lstrip(" \t\r\n\u00a0")
        leaves[-1].text = leaves[-1].text.rstrip(" \t\r\n\u00a0")


def _strip_tagged_eq_tables(root: etree._Element, strip_eq_number: bool = True) -> None:
    """Unwrap Temml/MathJax equation-number tables (<mtable>) so MathType has no empty slots."""
    for mtable in list(root.iter(f"{{{MML_NS}}}mtable")):
        rows = [c for c in mtable if isinstance(c.tag, str) and _localname(c) in ("mtr", "mlabeledtr")]
        if len(rows) != 1:
            continue
        row = rows[0]
        row_tag = _localname(row)
        row_cls = (row.get("class") or "").lower()
        cells = [c for c in row if isinstance(c.tag, str) and _localname(c) == "mtd"]
        if not cells:
            continue

        is_tag_row = ("tml-tageqn" in row_cls) or (row_tag == "mlabeledtr")
        if row_tag == "mlabeledtr" and strip_eq_number:
            cells = cells[1:]
        elif strip_eq_number:
            filtered = []
            for idx, cell in enumerate(cells):
                # Drop empty padding cells
                cell_txt = "".join(cell.itertext()).replace("\u00a0", " ").strip()
                if not cell_txt and len(cell) == 0:
                    continue
                if all(_is_empty_or_space_mml(c) for c in cell if isinstance(c.tag, str)) and not cell_txt:
                    continue
                # Drop tml-tag cells or outer equation-number-only cells
                has_tml_tag = any(
                    isinstance(el.tag, str) and "tml-tag" in (el.get("class") or "").lower()
                    for el in cell.iter()
                )
                is_outer_cell = (idx == 0 or idx == len(cells) - 1)
                if has_tml_tag or (is_tag_row and _EQ_NUM_RE.match(cell_txt)) or (is_outer_cell and _EQ_NUM_RE.match(cell_txt)):
                    continue
                filtered.append(cell)
            cells = filtered

        if len(cells) == 1 and (is_tag_row or len(row) > 1):
            parent = mtable.getparent()
            if parent is None:
                continue
            pos = list(parent).index(mtable)
            parent.remove(mtable)
            for offset, child in enumerate(list(cells[0])):
                parent.insert(pos + offset, child)


_PLANE1_VARIANT_RULES = (
    ("SANS-SERIF BOLD ITALIC", "sans-serif-bold-italic"),
    ("SANS-SERIF BOLD", "bold-sans-serif"),
    ("SANS-SERIF ITALIC", "sans-serif-italic"),
    ("SANS-SERIF", "sans-serif"),
    ("BOLD SCRIPT", "bold-script"),
    ("SCRIPT", "script"),
    ("BOLD FRAKTUR", "bold-fraktur"),
    ("FRAKTUR", "fraktur"),
    ("DOUBLE-STRUCK", "double-struck"),
    ("MONOSPACE", "monospace"),
    ("BOLD ITALIC", "bold-italic"),
    ("BOLD", "bold"),
    ("ITALIC", "italic"),
)
_FIXED_ARITY_MML_PARENTS = frozenset(
    {"msub", "msup", "msubsup", "mfrac", "mroot", "mover", "munder", "munderover"}
)


def _decompose_plane1_for_mathtype(ch: str) -> Optional[Tuple[str, str]]:
    """Map Plane-1 Mathematical Alphanumeric Symbols (0x1D400-0x1D7FF) to BMP char + MathML 2.0 mathvariant."""
    cp = ord(ch)
    if not (0x1D400 <= cp <= 0x1D7FF):
        return None
    if cp == 0x1D6A4:
        return ("\u0131", "italic")
    if cp == 0x1D6A5:
        return ("\u0237", "italic")
    base = unicodedata.normalize("NFKC", ch)
    uname = unicodedata.name(ch, "")
    for pat, variant in _PLANE1_VARIANT_RULES:
        if pat in uname:
            return (base, variant)
    return (base, "normal")


def _sanitize_unsupported_mathtype_tags(root: etree._Element) -> None:
    """Unwrap or remove MathML tags (<mpadded>, <mphantom>, <menclose>) that MathType 6.9 rejects."""
    for el in reversed(list(root.iter())):
        if not isinstance(el.tag, str):
            continue
        tag = _localname(el)
        parent = el.getparent()
        if parent is None:
            continue

        if tag in ("malignmark", "maligngroup"):
            parent.remove(el)
            continue

        if tag == "mphantom":
            pos = list(parent).index(el)
            parent.remove(el)
            if _localname(parent) in _FIXED_ARITY_MML_PARENTS:
                parent.insert(pos, etree.Element(f"{{{MML_NS}}}mrow"))
            continue

        if tag in ("mpadded", "menclose"):
            pos = list(parent).index(el)
            children = [c for c in el if isinstance(c.tag, str)]
            if not children and (el.text or "").strip():
                mtext = etree.Element(f"{{{MML_NS}}}mtext")
                mtext.text = el.text
                children = [mtext]
            parent.remove(el)
            if _localname(parent) in _FIXED_ARITY_MML_PARENTS and len(children) != 1:
                mrow = etree.Element(f"{{{MML_NS}}}mrow")
                for c in children:
                    mrow.append(c)
                parent.insert(pos, mrow)
            else:
                for offset, c in enumerate(children):
                    parent.insert(pos + offset, c)


def normalize_mathml_for_mathtype(mathml_str: str, strip_eq_number: bool = True) -> str:
    """Normalize Presentation MathML into MathType 6.9-safe ASCII-entity MathML."""
    root = etree.fromstring(mathml_str.encode("utf-8"))

    # Unwrap Temml/MathJax equation-number tables and unsupported tags BEFORE stripping class attributes
    _strip_tagged_eq_tables(root, strip_eq_number=strip_eq_number)
    _sanitize_unsupported_mathtype_tags(root)
    _trim_outer_mathml_spaces(root)

    root.attrib.pop("display", None)
    for el in list(root.iter()):
        if not isinstance(el.tag, str):
            continue
        tag = _localname(el)

        # Preserve Temml aligned column alignment for MathType 6.9
        cls_tokens = (el.get("class") or "").split()
        if tag == "mtd" and "columnalign" not in el.attrib:
            if "tml-right" in cls_tokens:
                el.set("columnalign", "right")
            elif "tml-left" in cls_tokens:
                el.set("columnalign", "left")
            elif "tml-center" in cls_tokens:
                el.set("columnalign", "center")

        el.attrib.pop("class", None)
        el.attrib.pop("style", None)

        if tag in ("mi", "mn", "mtext", "mo") and el.text:
            if any(0x1D400 <= ord(ch) <= 0x1D7FF for ch in el.text):
                runs: List[Tuple[str, Optional[str]]] = []
                for ch in el.text:
                    dec = _decompose_plane1_for_mathtype(ch)
                    if dec is not None:
                        base_ch, var = dec
                        if runs and runs[-1][1] == var:
                            runs[-1] = (runs[-1][0] + base_ch, var)
                        else:
                            runs.append((base_ch, var))
                    else:
                        if runs and runs[-1][1] is None:
                            runs[-1] = (runs[-1][0] + ch, None)
                        else:
                            runs.append((ch, None))

                if len(runs) == 1:
                    el.text = runs[0][0]
                    if runs[0][1] and "mathvariant" not in el.attrib:
                        el.set("mathvariant", runs[0][1])
                else:
                    parent = el.getparent()
                    if parent is not None:
                        pos = list(parent).index(el)
                        mrow = etree.Element(f"{{{MML_NS}}}mrow")
                        base_attrib = dict(el.attrib)
                        for txt_part, var in runs:
                            sub = etree.SubElement(mrow, el.tag, attrib=base_attrib)
                            sub.text = txt_part
                            if var and "mathvariant" not in sub.attrib:
                                sub.set("mathvariant", var)
                        parent.remove(el)
                        parent.insert(pos, mrow)
                        continue

            if tag == "mi" and "mathvariant" not in el.attrib:
                stripped_mi = el.text.strip()
                if len(stripped_mi) > 1:
                    el.set("mathvariant", "normal")

    _trim_boundary_text_leaves(root)

    # Ensure clean MathML namespace on root
    if not root.nsmap.get(None):
        root.set("xmlns", MML_NS)

    return etree.tostring(root, encoding="ascii").decode("ascii")


def find_mml2omml_xsl() -> str:
    """Locate Microsoft Office's MML2OMML.XSL stylesheet across standard paths and Registry."""
    env_path = os.environ.get("MML2OMML_XSL")
    if env_path and os.path.isfile(env_path):
        return env_path

    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\Office16\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\root\Office15\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\Office15\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\Office14\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\Office14\MML2OMML.XSL",
    ]

    if os.name == "nt":
        try:
            import winreg

            for root_hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                for subkey in (
                    r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
                    r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE",
                ):
                    try:
                        with winreg.OpenKey(root_hive, subkey) as key:
                            val, _ = winreg.QueryValueEx(key, "Path")
                            if val:
                                candidates.insert(0, os.path.join(val, "MML2OMML.XSL"))
                    except OSError:
                        pass
        except Exception:
            pass

    for path in candidates:
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(
        "未找到 Microsoft Office 的 MML2OMML.XSL 文件。请确认已安装 Microsoft Word，"
        "或设置环境变量 MML2OMML_XSL 指向该文件。"
    )


@dataclass
class FormulaItem:
    tex: str
    display: bool
    ok: bool
    render_kind: str = "纯文字"  # "纯文字" | "Word公式" | "失败"
    error: Optional[str] = None


@dataclass
class InlineSegment:
    kind: str  # "text" | "math"
    text: str = ""
    display: bool = False
    bold: bool = False
    italic: bool = False
    code: bool = False
    subscript: bool = False
    superscript: bool = False
    omml_el: Optional[etree._Element] = None
    error: Optional[str] = None


@dataclass
class Block:
    kind: str  # "paragraph" | "heading" | "list_item" | "code_block" | "display_math"
    level: int = 0
    ordered: bool = False
    centered: bool = False
    segments: List[InlineSegment] = field(default_factory=list)


@dataclass
class ConversionResult:
    has_math: bool
    formula_count: int
    success_count: int
    error_count: int
    text_math_count: int
    omml_math_count: int
    formulas: List[FormulaItem]
    word_html: str
    plain_text: str
    blocks: List[Block]


class Tex2MmlWorker:
    """Persistent Node.js worker running Temml for fast LaTeX -> MathML conversion."""

    def __init__(self, worker_path: Optional[str] = None) -> None:
        base_dir = Path(__file__).resolve().parent
        self.worker_path = str(worker_path or (base_dir / "tex2mml_worker.js"))
        if not os.path.isfile(self.worker_path):
            raise FileNotFoundError(f"未找到公式转换脚本: {self.worker_path}")
        self._lock = threading.Lock()
        self._proc: Optional[subprocess.Popen] = None
        self._next_id = 1
        self._last_used: float = 0.0

    def _ensure_started(self) -> subprocess.Popen:
        if self._proc is not None and self._proc.poll() is None:
            return self._proc
        temml_dir = Path(self.worker_path).resolve().parent / "node_modules" / "temml"
        if not temml_dir.is_dir():
            raise RuntimeError(
                "未找到 node_modules/temml 依赖。请先双击 install.bat 或在项目目录运行 npm install。"
            )
        try:
            self._proc = subprocess.Popen(
                ["node", self.worker_path],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                bufsize=1,
                creationflags=CREATE_NO_WINDOW,
            )
        except FileNotFoundError as exc:
            raise RuntimeError(
                "未检测到 Node.js（node 命令不可用）。请先安装 Node.js (https://nodejs.org/) 并重启工具。"
            ) from exc
        return self._proc

    def convert(self, tex: str, display: bool = False) -> str:
        """Convert LaTeX string to Presentation MathML XML string."""
        with self._lock:
            for attempt in range(2):
                proc = self._ensure_started()
                req_id = self._next_id
                self._next_id += 1
                payload = json.dumps(
                    {"id": req_id, "tex": tex, "display": bool(display)},
                    ensure_ascii=False,
                )
                try:
                    assert proc.stdin is not None and proc.stdout is not None
                    proc.stdin.write(payload + "\n")
                    proc.stdin.flush()
                    line = proc.stdout.readline()
                    if not line:
                        raise RuntimeError("Node worker returned EOF")
                except Exception:
                    self._terminate_proc()
                    if attempt == 0:
                        continue
                    raise

                resp = json.loads(line)
                self._last_used = time.monotonic()
                if not resp.get("ok"):
                    raise ValueError(resp.get("error") or "Temml 转换失败")
                return resp["mathml"]
        raise RuntimeError("Tex2MmlWorker failed unexpectedly")

    def _terminate_proc(self) -> None:
        if self._proc is not None:
            for stream in (self._proc.stdin, self._proc.stdout, self._proc.stderr):
                if stream is not None:
                    try:
                        stream.close()
                    except Exception:
                        pass
            try:
                self._proc.terminate()
                self._proc.wait(timeout=1.5)
            except Exception:
                try:
                    self._proc.kill()
                except Exception:
                    pass
            self._proc = None

    def close_if_idle(self, idle_seconds: float = 300.0) -> bool:
        """Terminate child node.exe if idle beyond threshold to reclaim ~74 MB RAM."""
        with self._lock:
            if self._proc is None or self._proc.poll() is not None:
                return False
            if self._last_used > 0.0 and (time.monotonic() - self._last_used) >= idle_seconds:
                self._terminate_proc()
                return True
            return False

    def close(self) -> None:
        with self._lock:
            self._terminate_proc()


# ----------------------------------------------------------------------
# MathML AST -> Pure Word Inline Rich-Text Runs
# ----------------------------------------------------------------------


def _localname(el: etree._Element) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _is_lower_greek(ch: str) -> bool:
    return ("\u03b1" <= ch <= "\u03c9") or (ch in _LOWER_GREEK_EXT)


def _normalize_symbol_char(ch: str) -> str:
    if ch == "\u2217":
        return "*"
    if ch == "\u22c5":
        return "\u00b7"
    return ch


def _decompose_math_text(text: str) -> List[Tuple[str, Optional[bool], Optional[bool]]]:
    """Decompose Plane-1 math alphanumerics into Times New Roman-native chars + bold/italic flags."""
    out: List[Tuple[str, Optional[bool], Optional[bool]]] = []
    for ch in text:
        if ch in _INVISIBLE_MATH_CHARS:
            continue
        ch = _normalize_symbol_char(ch)
        if ch == "\u210e":  # PLANCK CONSTANT -> italic 'h'
            out.append(("h", False, True))
            continue
        cp = ord(ch)
        if 0x1D400 <= cp <= 0x1D7FF:
            uname = unicodedata.name(ch, "")
            if "MATHEMATICAL" in uname and not any(
                k in uname for k in ("DOUBLE-STRUCK", "SCRIPT", "FRAKTUR")
            ):
                base = unicodedata.normalize("NFKC", ch)
                is_bold = "BOLD" in uname
                is_italic = "ITALIC" in uname
                out.append((base, is_bold, is_italic))
                continue
        out.append((ch, None, None))
    return out


def _has_tag_in_subtree(el: etree._Element, tags: set) -> bool:
    if _localname(el) in tags:
        return True
    return any(_has_tag_in_subtree(c, tags) for c in el)


def _plain_text_of_el(el: etree._Element) -> str:
    parts = []
    for txt in el.itertext():
        for ch in txt:
            if ch not in _INVISIBLE_MATH_CHARS:
                parts.append(_normalize_symbol_char(ch))
    return "".join(parts).strip()


def _can_flatten_mathml(mml_el: etree._Element, allow_complex: bool = False) -> bool:
    """Decide whether a MathML tree can be cleanly flattened into inline text runs."""
    if allow_complex:
        return True

    tag = _localname(mml_el)
    if tag in ("mtable", "mroot", "menclose"):
        return False
    if tag == "mfrac":
        children = [c for c in mml_el if isinstance(c.tag, str)]
        if len(children) != 2:
            return False
        complex_inner = {"mfrac", "msqrt", "mroot", "mtable", "mover", "munder", "munderover"}
        if any(_has_tag_in_subtree(c, complex_inner) for c in children):
            return False
        return True
    if tag == "msqrt":
        if any(_has_tag_in_subtree(c, {"mfrac", "msqrt", "mroot", "mtable"}) for c in mml_el):
            return False
        return True
    if tag == "mover":
        children = [c for c in mml_el if isinstance(c.tag, str)]
        if len(children) != 2:
            return False
        base_txt = _plain_text_of_el(children[0])
        acc_txt = _plain_text_of_el(children[1])
        return len(base_txt) == 1 and acc_txt in _ACCENT_MAP
    if tag in ("munder", "munderover"):
        children = [c for c in mml_el if isinstance(c.tag, str)]
        if not children:
            return False
        op_txt = _plain_text_of_el(children[0])
        return op_txt in _INLINE_LIMIT_OPS and all(_can_flatten_mathml(c, False) for c in children[1:])

    return all(_can_flatten_mathml(c, False) for c in mml_el if isinstance(c.tag, str))


def _merge_segments(segs: List[InlineSegment]) -> List[InlineSegment]:
    """Clean boundary whitespace and merge adjacent text segments with identical styling."""
    if not segs:
        return []

    # Trim leading/trailing spaces on outer boundaries of a formula
    cleaned: List[InlineSegment] = [copy.copy(s) for s in segs if s.text or s.kind == "math"]
    while cleaned and cleaned[0].kind == "text":
        cleaned[0].text = cleaned[0].text.lstrip(" ")
        if cleaned[0].text:
            break
        cleaned.pop(0)
    while cleaned and cleaned[-1].kind == "text":
        cleaned[-1].text = cleaned[-1].text.rstrip(" ")
        if cleaned[-1].text:
            break
        cleaned.pop()

    # Merge identical consecutive runs
    merged: List[InlineSegment] = []
    for seg in cleaned:
        if not seg.text and seg.kind == "text":
            continue
        if (
            merged
            and merged[-1].kind == "text"
            and seg.kind == "text"
            and merged[-1].bold == seg.bold
            and merged[-1].italic == seg.italic
            and merged[-1].code == seg.code
            and merged[-1].subscript == seg.subscript
            and merged[-1].superscript == seg.superscript
        ):
            merged[-1].text += seg.text
        else:
            merged.append(seg)

    # Collapse accidental double spaces across run boundaries
    for i in range(len(merged) - 1):
        a, b = merged[i], merged[i + 1]
        if a.kind == "text" and b.kind == "text":
            if a.text.endswith(" ") and b.text.startswith(" "):
                b.text = b.text.lstrip(" ")
            if a.text.endswith(" ") and b.text and b.text[0] in (",", ".", ")", "]", "}", "‖"):
                a.text = a.text[:-1]
            if a.text and a.text[-1] in ("(", "[", "{") and b.text.startswith(" "):
                b.text = b.text.lstrip(" ")

    return [s for s in merged if s.kind == "math" or s.text]


def _needs_parens(segs: List[InlineSegment], is_den: bool = False) -> bool:
    """Check whether numerator or denominator needs parentheses when flattened with '/'."""
    flat = "".join(s.text for s in segs)
    if not flat:
        return False
    # Check top-level operators (not inside sub/sup)
    for s in segs:
        if s.subscript or s.superscript:
            continue
        for ch in s.text:
            if ch in "+−-" or ch in _REL_OPS:
                return True
            if is_den and ch == " ":
                return True
    return False


def mathml_to_inline_segments(mml_el: etree._Element) -> List[InlineSegment]:
    """Convert a Presentation MathML tree into pure Word-native InlineSegments."""
    out: List[InlineSegment] = []

    def emit(
        text: str,
        bold: bool = False,
        italic: bool = False,
        subscript: bool = False,
        superscript: bool = False,
    ) -> None:
        if not text:
            return
        out.append(
            InlineSegment(
                kind="text",
                text=text,
                bold=bold,
                italic=italic,
                subscript=subscript,
                superscript=superscript,
            )
        )

    def last_char() -> str:
        for seg in reversed(out):
            if seg.text:
                return seg.text[-1]
        return ""

    def emit_space_if_needed() -> None:
        lc = last_char()
        if lc and lc != " " and lc not in _OPEN_DELIMS:
            emit(" ")

    def walk(
        el: etree._Element,
        bold: bool = False,
        italic: bool = False,
        subscript: bool = False,
        superscript: bool = False,
        in_script: bool = False,
        prev_kind: str = "start",
        is_last_in_row: bool = True,
    ) -> str:
        tag = _localname(el)
        children = [c for c in el if isinstance(c.tag, str)]

        if tag in ("math", "mrow", "mstyle", "mpadded"):
            if tag == "mstyle" and el.get("mathvariant"):
                mv = el.get("mathvariant", "")
                if "bold" in mv:
                    bold = True
                if "italic" in mv:
                    italic = True
            cur_prev = prev_kind
            for idx, child in enumerate(children):
                cur_prev = walk(
                    child,
                    bold=bold,
                    italic=italic,
                    subscript=subscript,
                    superscript=superscript,
                    in_script=in_script,
                    prev_kind=cur_prev,
                    is_last_in_row=(idx == len(children) - 1) and is_last_in_row,
                )
            return cur_prev

        if tag == "semantics":
            if children:
                return walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, is_last_in_row)
            return prev_kind

        if tag == "mspace":
            if not in_script:
                emit_space_if_needed()
            return "op"

        if tag == "mi":
            raw = "".join(el.itertext()).strip()
            mv = (el.get("mathvariant") or "").lower()
            decomposed = _decompose_math_text(raw)
            if not decomposed:
                return prev_kind

            # Determine default italic/bold for non-decomposed chars
            def_bold = bold
            def_italic = italic
            if mv:
                def_bold = "bold" in mv or bold
                if mv == "normal" or mv in ("sans-serif", "monospace", "bold", "bold-sans-serif"):
                    def_italic = False
                elif "italic" in mv:
                    def_italic = True
            else:
                if len(raw) == 1 and (raw.isascii() and raw.isalpha() or _is_lower_greek(raw)):
                    def_italic = True
                else:
                    def_italic = False

            for ch, d_bold, d_italic in decomposed:
                use_bold = def_bold if d_bold is None else (d_bold or bold)
                use_italic = def_italic if d_italic is None else d_italic
                emit(ch, bold=use_bold, italic=use_italic, subscript=subscript, superscript=superscript)
            return "atom"

        if tag == "mn":
            raw = "".join(el.itertext()).strip()
            for ch, d_bold, d_italic in _decompose_math_text(raw):
                emit(
                    ch,
                    bold=(bold if d_bold is None else (d_bold or bold)),
                    italic=(False if d_italic is None else d_italic),
                    subscript=subscript,
                    superscript=superscript,
                )
            return "atom"

        if tag == "mtext":
            raw = "".join(el.itertext())
            for ch, d_bold, d_italic in _decompose_math_text(raw):
                emit(
                    ch,
                    bold=(bold if d_bold is None else (d_bold or bold)),
                    italic=(italic if d_italic is None else d_italic),
                    subscript=subscript,
                    superscript=superscript,
                )
            return "atom"

        if tag == "mo":
            raw = "".join(el.itertext()).strip()
            norm = "".join(_normalize_symbol_char(c) for c in raw if c not in _INVISIBLE_MATH_CHARS)
            if not norm:
                return prev_kind

            if in_script:
                emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                return "op"

            if norm in _OPEN_DELIMS:
                emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                return "open"
            if norm in _CLOSE_DELIMS:
                emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                return "close"
            if norm in _PUNCT_CHARS:
                emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                if not is_last_in_row:
                    emit(" ")
                return "punct"
            if norm in _REL_OPS:
                emit_space_if_needed()
                emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                if not is_last_in_row:
                    emit(" ")
                return "op"
            if norm in _BIN_OPS:
                is_unary = el.get("form") == "prefix" or prev_kind in ("start", "open", "op", "punct")
                if is_unary:
                    emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                else:
                    emit_space_if_needed()
                    emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
                    if not is_last_in_row:
                        emit(" ")
                return "op"

            # Default operators (|, ‖, /, *, !, ′, etc.)
            emit(norm, bold=bold, italic=False, subscript=subscript, superscript=superscript)
            return "op" if norm in ("/", "‖", "|") else "atom"

        if tag == "msub" and len(children) >= 2:
            walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, False)
            walk(children[1], bold, italic, True, False, True, "start", is_last_in_row)
            return "atom"

        if tag == "msup" and len(children) >= 2:
            walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, False)
            sup_txt = _plain_text_of_el(children[1])
            if sup_txt and all(c in _PRIME_CHARS for c in sup_txt):
                emit(sup_txt, bold=bold, italic=False, subscript=subscript, superscript=superscript)
            else:
                walk(children[1], bold, italic, False, True, True, "start", is_last_in_row)
            return "atom"

        if tag == "msubsup" and len(children) >= 3:
            walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, False)
            walk(children[1], bold, italic, True, False, True, "start", False)
            sup_txt = _plain_text_of_el(children[2])
            if sup_txt and all(c in _PRIME_CHARS for c in sup_txt):
                emit(sup_txt, bold=bold, italic=False, subscript=subscript, superscript=superscript)
            else:
                walk(children[2], bold, italic, False, True, True, "start", is_last_in_row)
            return "atom"

        if tag == "mover" and len(children) >= 2:
            acc_txt = _plain_text_of_el(children[1])
            comb = _ACCENT_MAP.get(acc_txt)
            start_idx = len(out)
            walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, False)
            if comb and len(out) > start_idx:
                out[-1].text += comb
            return "atom"

        if tag == "munder" and len(children) >= 2:
            walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, False)
            walk(children[1], bold, italic, True, False, True, "start", is_last_in_row)
            return "atom"

        if tag == "munderover" and len(children) >= 3:
            walk(children[0], bold, italic, subscript, superscript, in_script, prev_kind, False)
            walk(children[1], bold, italic, True, False, True, "start", False)
            walk(children[2], bold, italic, False, True, True, "start", is_last_in_row)
            return "atom"

        if tag == "mfrac" and len(children) >= 2:
            num_segs = mathml_to_inline_segments(children[0])
            den_segs = mathml_to_inline_segments(children[1])
            wrap_num = _needs_parens(num_segs, is_den=False)
            wrap_den = _needs_parens(den_segs, is_den=True)

            if wrap_num:
                emit("(", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            for s in num_segs:
                out.append(
                    InlineSegment(
                        kind="text",
                        text=s.text,
                        bold=s.bold or bold,
                        italic=s.italic,
                        subscript=subscript or s.subscript,
                        superscript=superscript or s.superscript,
                    )
                )
            if wrap_num:
                emit(")", bold=bold, italic=False, subscript=subscript, superscript=superscript)

            emit("/", bold=bold, italic=False, subscript=subscript, superscript=superscript)

            if wrap_den:
                emit("(", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            for s in den_segs:
                out.append(
                    InlineSegment(
                        kind="text",
                        text=s.text,
                        bold=s.bold or bold,
                        italic=s.italic,
                        subscript=subscript or s.subscript,
                        superscript=superscript or s.superscript,
                    )
                )
            if wrap_den:
                emit(")", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            return "atom"

        if tag == "msqrt":
            inner_segs = []
            for c in children:
                inner_segs.extend(mathml_to_inline_segments(c))
            flat = "".join(s.text for s in inner_segs)
            emit("√", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            needs_p = len(flat) > 1
            if needs_p:
                emit("(", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            for s in inner_segs:
                out.append(s)
            if needs_p:
                emit(")", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            return "atom"

        if tag == "mroot" and len(children) >= 2:
            walk(children[1], bold, italic, False, True, True, "start", False)
            inner_segs = mathml_to_inline_segments(children[0])
            emit("√(", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            out.extend(inner_segs)
            emit(")", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            return "atom"

        if tag == "mtable":
            rows = [c for c in children if _localname(c) == "mtr"]
            for r_idx, row in enumerate(rows):
                cells = [c for c in row if _localname(c) == "mtd"]
                for c_idx, cell in enumerate(cells):
                    walk(cell, bold, italic, subscript, superscript, in_script, "start", True)
                    if c_idx < len(cells) - 1:
                        emit(", ", bold=bold, italic=False, subscript=subscript, superscript=superscript)
                if r_idx < len(rows) - 1:
                    emit("; ", bold=bold, italic=False, subscript=subscript, superscript=superscript)
            return "atom"

        # Fallback for any other container element
        cur_prev = prev_kind
        for idx, child in enumerate(children):
            cur_prev = walk(
                child, bold, italic, subscript, superscript, in_script, cur_prev, (idx == len(children) - 1) and is_last_in_row
            )
        return cur_prev

    walk(mml_el)
    return _merge_segments(out)


# Regex patterns for plain-text / Markdown math extraction
_CODE_FENCE_RE = re.compile(r"```[\s\S]*?```", re.MULTILINE)
_INLINE_CODE_RE = re.compile(r"`[^`\n]+`")

_DISPLAY_ENV_NAMES = (
    "equation",
    "equation*",
    "align",
    "align*",
    "gather",
    "gather*",
    "multline",
    "multline*",
)
_DISPLAY_ENV_PATTERN = "|".join(re.escape(name) for name in _DISPLAY_ENV_NAMES)

_MATH_TOKEN_RE = re.compile(
    r"(?P<display_dollar>\$\$(?P<dd_body>[\s\S]+?)\$\$)"
    r"|(?P<display_bracket>\\\[(?P<db_body>[\s\S]+?)\\\])"
    r"|(?P<display_env>\\begin\{(?P<env_name>" + _DISPLAY_ENV_PATTERN + r")\}(?P<env_body>[\s\S]+?)\\end\{(?P=env_name)\})"
    r"|(?P<inline_paren>\\\((?P<ip_body>[\s\S]+?)\\\))"
    r"|(?P<inline_dollar>(?<!\\)\$(?!\s)(?P<id_body>[^\n$]+?)(?<!\\)(?<!\s)\$(?!\d))"
)


class MathConverter:
    """Converts webpage LaTeX/KaTeX/MathJax text or HTML into Word inline rich-text or OMML."""

    def __init__(self, xsl_path: Optional[str] = None, worker_path: Optional[str] = None) -> None:
        self.xsl_path = xsl_path
        self._xslt: Optional[etree.XSLT] = None
        self.worker = Tex2MmlWorker(worker_path=worker_path)

    def _get_xslt(self) -> etree.XSLT:
        if self._xslt is None:
            if not self.xsl_path:
                self.xsl_path = find_mml2omml_xsl()
            self._xslt = etree.XSLT(etree.parse(self.xsl_path))
        return self._xslt

    def close(self) -> None:
        self.worker.close()

    def mathml_to_omml_element(self, mathml_str: str) -> etree._Element:
        """Transform a MathML XML string into an <m:oMath> lxml Element."""
        mml_el = etree.fromstring(mathml_str.encode("utf-8"))
        omml_doc = self._get_xslt()(mml_el)
        omml_root = omml_doc.getroot()
        if omml_root is None:
            raise ValueError("MML2OMML.XSL 未返回有效的 OMML 节点")
        return omml_root

    def tex_to_omml_element(self, tex: str, display: bool = False) -> etree._Element:
        """Convert LaTeX formula to an <m:oMath> lxml Element."""
        mathml_str = self.worker.convert(tex, display=display)
        return self.mathml_to_omml_element(mathml_str)

    def format_for_mathtype(
        self,
        tex: str,
        fmt: str = DEFAULT_MATHTYPE_FORMAT,
        display: bool = False,
        raw_mathml: Optional[str] = None,
    ) -> Tuple[str, Optional[str]]:
        """Format a formula for pasting into MathType 6.9.

        Returns (clipboard_text, mathml_payload_or_none).
        """
        clean_tex = clean_latex_formula(tex or "", strip_eq_number=True)
        if fmt not in MATHTYPE_FORMATS:
            fmt = DEFAULT_MATHTYPE_FORMAT

        if fmt == "mathml":
            if clean_tex:
                mml_str = self.worker.convert(clean_tex, display=display)
            elif raw_mathml:
                mml_str = raw_mathml
            else:
                raise ValueError("公式内容为空，无法生成 MathML")
            norm_mml = normalize_mathml_for_mathtype(mml_str, strip_eq_number=True)
            return norm_mml, norm_mml

        if fmt == "latex_raw":
            return clean_tex, None
        if fmt == "latex_inline":
            return f"${clean_tex}$", None
        return f"\\[{clean_tex}\\]", None

    @staticmethod
    def omml_to_word_html_fragment(omml_el: etree._Element, display: bool = False) -> str:
        """Serialize <m:oMath> into Word's CF_HTML conditional-comment snippet."""
        omml_xml = etree.tostring(omml_el, encoding="unicode")
        omml_xml = omml_xml.replace(f' xmlns:m="{OMML_NS}"', "")
        omml_xml = omml_xml.replace(f' xmlns:mml="{MML_NS}"', "")
        if display:
            return f"<!--[if gte msEquation 12]><m:oMathPara>{omml_xml}</m:oMathPara><![endif]-->"
        return f"<!--[if gte msEquation 12]>{omml_xml}<![endif]-->"

    @staticmethod
    def is_html_with_web_math(cf_html: Optional[str]) -> bool:
        """Detect whether CF_HTML comes from a webpage containing KaTeX or MathJax."""
        if not cf_html:
            return False
        low = cf_html.lower()
        if 'content="word.document"' in low or "urn:schemas-microsoft-com:office:word" in low:
            return False
        markers = (
            "katex",
            "application/x-tex",
            "mjx-container",
            "mathjax",
            'type="math/tex',
            "type='math/tex",
            "<math ",
            "<math>",
        )
        return any(m in low for m in markers)

    def extract_from_clipboard_data(
        self,
        text: Optional[str],
        cf_html: Optional[str] = None,
        parse_markdown: bool = True,
        render_mode: str = DEFAULT_RENDER_MODE,
        require_math: bool = False,
    ) -> ConversionResult:
        """Convert clipboard text or webpage HTML into Word-ready HTML + structured blocks."""
        if render_mode not in RENDER_MODES:
            render_mode = DEFAULT_RENDER_MODE

        is_web_math = bool(cf_html and self.is_html_with_web_math(cf_html))

        # O(1) short-circuit for auto-watcher on non-math plain clipboard copies
        if require_math and not is_web_math:
            raw_txt = text or ""
            if "$" not in raw_txt and "\\" not in raw_txt:
                return ConversionResult(
                    has_math=False,
                    formula_count=0,
                    success_count=0,
                    error_count=0,
                    text_math_count=0,
                    omml_math_count=0,
                    formulas=[],
                    word_html="",
                    plain_text=raw_txt,
                    blocks=[],
                )

        formulas: List[FormulaItem] = []

        if is_web_math:
            blocks = self._parse_web_html(cf_html, formulas, render_mode=render_mode)
        else:
            blocks = self._parse_plain_text(
                text or "", parse_markdown=parse_markdown, formulas=formulas, render_mode=render_mode
            )

        formula_count = len(formulas)
        success_count = sum(1 for f in formulas if f.ok)
        error_count = formula_count - success_count
        text_math_count = sum(1 for f in formulas if f.ok and f.render_kind == "纯文字")
        omml_math_count = sum(1 for f in formulas if f.ok and f.render_kind == "Word公式")
        word_html = self._blocks_to_word_html(blocks)
        plain_out = text if text is not None else self._blocks_to_plain_text(blocks)

        return ConversionResult(
            has_math=formula_count > 0,
            formula_count=formula_count,
            success_count=success_count,
            error_count=error_count,
            text_math_count=text_math_count,
            omml_math_count=omml_math_count,
            formulas=formulas,
            word_html=word_html,
            plain_text=plain_out,
            blocks=blocks,
        )

    def _convert_math_segments(
        self,
        tex: str,
        display: bool,
        formulas: List[FormulaItem],
        raw_fallback: str,
        render_mode: str = DEFAULT_RENDER_MODE,
        mathml_override: Optional[str] = None,
    ) -> List[InlineSegment]:
        try:
            mathml_str = mathml_override or self.worker.convert(tex, display=display)
            mml_el = etree.fromstring(mathml_str.encode("utf-8"))

            use_text_mode = False
            if render_mode == "all_text":
                use_text_mode = True
            elif render_mode == "hybrid_text" and not display:
                use_text_mode = _can_flatten_mathml(mml_el, allow_complex=False)

            if use_text_mode:
                segs = mathml_to_inline_segments(mml_el)
                if segs:
                    formulas.append(FormulaItem(tex=tex, display=display, ok=True, render_kind="纯文字"))
                    return segs

            omml_el = self.mathml_to_omml_element(mathml_str)
            formulas.append(FormulaItem(tex=tex, display=display, ok=True, render_kind="Word公式"))
            return [InlineSegment(kind="math", text=tex, display=display, omml_el=omml_el)]
        except Exception as exc:
            err_msg = str(exc)
            formulas.append(FormulaItem(tex=tex, display=display, ok=False, render_kind="失败", error=err_msg))
            return [InlineSegment(kind="text", text=raw_fallback, error=err_msg)]

    # ------------------------------------------------------------------
    # Path A: Webpage HTML (KaTeX / MathJax / literal delimiters)
    # ------------------------------------------------------------------

    def _parse_web_html(
        self,
        cf_html: str,
        formulas: List[FormulaItem],
        render_mode: str = DEFAULT_RENDER_MODE,
    ) -> List[Block]:
        soup = BeautifulSoup(cf_html, "lxml")
        for tag in list(soup.find_all(["style", "noscript"])):
            tag.decompose()
        for scr in list(soup.find_all("script")):
            stype = (scr.get("type") or "").lower()
            if not stype.startswith("math/tex"):
                scr.decompose()

        math_tokens: Dict[str, Tuple[str, bool, Optional[str], str]] = {}
        token_idx = 0

        def make_token(tex: str, display: bool, mml_override: Optional[str], fallback: str) -> NavigableString:
            nonlocal token_idx
            token_idx += 1
            tok = f"@@WEBMATH_TOK_{token_idx}@@"
            math_tokens[tok] = (tex, display, mml_override, fallback)
            return NavigableString(tok)

        for el in list(soup.select(".katex-display")):
            tex = self._extract_katex_tex(el)
            mml = self._extract_inner_mathml(el) if not tex else None
            if tex or mml:
                el.replace_with(make_token(tex or "[MathML]", True, mml, el.get_text()))

        for el in list(soup.select(".katex")):
            tex = self._extract_katex_tex(el)
            mml = self._extract_inner_mathml(el) if not tex else None
            if tex or mml:
                el.replace_with(make_token(tex or "[MathML]", False, mml, el.get_text()))

        for el in list(soup.find_all("mjx-container")):
            display = str(el.get("display", "")).lower() == "true" or "display" in " ".join(el.get("class") or []).lower()
            tex = self._extract_mathjax_tex(el)
            mml = self._extract_inner_mathml(el) if not tex else None
            if tex or mml:
                el.replace_with(make_token(tex or "[MathML]", display, mml, el.get_text()))

        for scr in list(soup.find_all("script")):
            stype = (scr.get("type") or "").lower()
            if stype.startswith("math/tex"):
                display = "mode=display" in stype
                tex = scr.get_text() or ""
                if tex.strip():
                    scr.replace_with(make_token(tex.strip(), display, None, tex))

        for el in list(soup.select(".MathJax_Display, .MathJax")):
            tex = self._extract_mathjax_tex(el)
            mml = self._extract_inner_mathml(el) if not tex else None
            if tex or mml:
                display = "mathjax_display" in " ".join(el.get("class") or []).lower()
                el.replace_with(make_token(tex or "[MathML]", display, mml, el.get_text()))

        for el in list(soup.find_all("math")):
            display = str(el.get("display", "")).lower() == "block"
            tex = el.get("alttext") or self._extract_katex_tex(el)
            if tex:
                el.replace_with(make_token(tex, display, None, tex))
            else:
                el.replace_with(make_token("[MathML]", display, str(el), el.get_text()))

        body = soup.body or soup
        blocks: List[Block] = []
        current_para: List[InlineSegment] = []

        def flush_para() -> None:
            nonlocal current_para
            if current_para:
                if any(seg.kind == "math" or seg.text.strip() for seg in current_para):
                    blocks.append(Block(kind="paragraph", segments=current_para))
                current_para = []

        token_split_re = re.compile(r"(@@WEBMATH_TOK_\d+@@)")

        def append_text_with_math(
            raw_text: str, target_segments: List[InlineSegment], bold: bool, italic: bool, code: bool
        ) -> None:
            parts = token_split_re.split(raw_text)
            for part in parts:
                if not part:
                    continue
                if part in math_tokens:
                    tex, disp, mml_ov, fb = math_tokens[part]
                    segs = self._convert_math_segments(
                        tex, disp, formulas, fb, render_mode=render_mode, mathml_override=mml_ov
                    )
                    if disp:
                        flush_para()
                        is_omml_disp = len(segs) == 1 and segs[0].kind == "math"
                        blocks.append(
                            Block(
                                kind="display_math" if is_omml_disp else "paragraph",
                                centered=True,
                                segments=segs,
                            )
                        )
                    else:
                        target_segments.extend(segs)
                else:
                    if not code:
                        items = self._split_inline_and_display_text(
                            part, formulas, bold=bold, italic=italic, code=False, render_mode=render_mode
                        )
                        for s_kind, s_segs in items:
                            if s_kind == "display":
                                flush_para()
                                is_omml_disp = len(s_segs) == 1 and s_segs[0].kind == "math"
                                blocks.append(
                                    Block(
                                        kind="display_math" if is_omml_disp else "paragraph",
                                        centered=True,
                                        segments=s_segs,
                                    )
                                )
                            else:
                                target_segments.extend(s_segs)
                    else:
                        target_segments.append(InlineSegment(kind="text", text=part, bold=bold, italic=italic, code=True))

        def walk_inline(
            node, target_segments: List[InlineSegment], bold: bool = False, italic: bool = False, code: bool = False
        ) -> None:
            if isinstance(node, NavigableString):
                text_val = str(node)
                if not code:
                    text_val = re.sub(r"[ \t\r\n]+", " ", text_val)
                if text_val:
                    append_text_with_math(text_val, target_segments, bold, italic, code)
                return
            if not isinstance(node, Tag):
                return
            name = node.name.lower()
            if name == "br":
                target_segments.append(InlineSegment(kind="text", text="\n"))
                return
            new_bold = bold or name in ("strong", "b")
            new_italic = italic or name in ("em", "i")
            new_code = code or name == "code"
            for child in node.children:
                walk_inline(child, target_segments, new_bold, new_italic, new_code)

        block_tags = {"p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "pre", "blockquote", "div", "section", "article"}

        def walk_node(node) -> None:
            if isinstance(node, NavigableString):
                walk_inline(node, current_para)
                return
            if not isinstance(node, Tag):
                return
            name = node.name.lower()
            if name in ("h1", "h2", "h3", "h4", "h5", "h6"):
                flush_para()
                segs: List[InlineSegment] = []
                walk_inline(node, segs)
                if segs:
                    blocks.append(Block(kind="heading", level=int(name[1]), segments=segs))
            elif name == "li":
                flush_para()
                parent_name = node.parent.name.lower() if node.parent else ""
                segs = []
                walk_inline(node, segs)
                if segs:
                    blocks.append(Block(kind="list_item", ordered=(parent_name == "ol"), segments=segs))
            elif name == "pre":
                flush_para()
                code_text = node.get_text()
                blocks.append(Block(kind="code_block", segments=[InlineSegment(kind="text", text=code_text, code=True)]))
            elif name in ("p", "blockquote"):
                flush_para()
                segs = []
                walk_inline(node, segs)
                if segs and any(s.kind == "math" or s.text.strip() for s in segs):
                    blocks.append(Block(kind="paragraph", segments=segs))
            elif name in ("ul", "ol", "div", "section", "article", "main", "body", "table", "tbody", "tr", "td", "th"):
                has_block_child = any(isinstance(c, Tag) and c.name.lower() in block_tags | {"ul", "ol"} for c in node.children)
                if has_block_child:
                    flush_para()
                    for child in node.children:
                        walk_node(child)
                    flush_para()
                else:
                    flush_para()
                    segs = []
                    walk_inline(node, segs)
                    if segs and any(s.kind == "math" or s.text.strip() for s in segs):
                        blocks.append(Block(kind="paragraph", segments=segs))
            else:
                walk_inline(node, current_para)

        for child in body.children:
            walk_node(child)
        flush_para()
        return blocks

    @staticmethod
    def _extract_katex_tex(el: Tag) -> Optional[str]:
        ann = el.find("annotation", attrs={"encoding": "application/x-tex"})
        if ann and ann.get_text():
            return ann.get_text().strip()
        if el.get("data-tex"):
            return str(el.get("data-tex")).strip()
        return None

    @staticmethod
    def _extract_mathjax_tex(el: Tag) -> Optional[str]:
        if el.get("data-tex"):
            return str(el.get("data-tex")).strip()
        ann = el.find("annotation", attrs={"encoding": "application/x-tex"})
        if ann and ann.get_text():
            return ann.get_text().strip()
        scr = el.find("script", attrs={"type": re.compile(r"^math/tex", re.I)})
        if scr and scr.get_text():
            return scr.get_text().strip()
        math_el = el.find("math")
        if math_el and math_el.get("alttext"):
            return str(math_el.get("alttext")).strip()
        return None

    @staticmethod
    def _extract_inner_mathml(el: Tag) -> Optional[str]:
        math_el = el if el.name == "math" else el.find("math")
        if not math_el:
            return None
        mml_str = str(math_el)
        if "xmlns=" not in mml_str[:120]:
            mml_str = mml_str.replace("<math", f'<math xmlns="{MML_NS}"', 1)
        return mml_str

    # ------------------------------------------------------------------
    # Path B: Plain Text / Markdown with LaTeX delimiters
    # ------------------------------------------------------------------

    def _split_inline_and_display_text(
        self,
        text: str,
        formulas: List[FormulaItem],
        bold: bool = False,
        italic: bool = False,
        code: bool = False,
        render_mode: str = DEFAULT_RENDER_MODE,
    ) -> List[Tuple[str, List[InlineSegment]]]:
        """Split a plain text chunk into ('inline', segs) and ('display', segs)."""
        out: List[Tuple[str, List[InlineSegment]]] = []
        pos = 0
        for m in _MATH_TOKEN_RE.finditer(text):
            if m.start() > pos:
                out.append(
                    ("inline", [InlineSegment(kind="text", text=text[pos:m.start()], bold=bold, italic=italic, code=code)])
                )
            if m.group("display_dollar") is not None:
                segs = self._convert_math_segments(
                    m.group("dd_body").strip(), True, formulas, m.group(0), render_mode=render_mode
                )
                out.append(("display", segs))
            elif m.group("display_bracket") is not None:
                segs = self._convert_math_segments(
                    m.group("db_body").strip(), True, formulas, m.group(0), render_mode=render_mode
                )
                out.append(("display", segs))
            elif m.group("display_env") is not None:
                segs = self._convert_math_segments(
                    m.group("display_env").strip(), True, formulas, m.group(0), render_mode=render_mode
                )
                out.append(("display", segs))
            elif m.group("inline_paren") is not None:
                segs = self._convert_math_segments(
                    m.group("ip_body").strip(), False, formulas, m.group(0), render_mode=render_mode
                )
                out.append(("inline", segs))
            elif m.group("inline_dollar") is not None:
                segs = self._convert_math_segments(
                    m.group("id_body").strip(), False, formulas, m.group(0), render_mode=render_mode
                )
                out.append(("inline", segs))
            pos = m.end()

        if pos < len(text):
            out.append(("inline", [InlineSegment(kind="text", text=text[pos:], bold=bold, italic=italic, code=code)]))
        return out

    def _parse_plain_text(
        self,
        text: str,
        parse_markdown: bool,
        formulas: List[FormulaItem],
        render_mode: str = DEFAULT_RENDER_MODE,
    ) -> List[Block]:
        normalized = text.replace("\r\n", "\n").replace("\r", "\n")

        code_placeholders: Dict[str, Tuple[str, str]] = {}
        cp_idx = 0

        def _stash_code(kind: str, content: str) -> str:
            nonlocal cp_idx
            cp_idx += 1
            tok = f"@@CODE_TOK_{cp_idx}@@"
            code_placeholders[tok] = (kind, content)
            return tok

        if parse_markdown:
            normalized = _CODE_FENCE_RE.sub(lambda m: _stash_code("fence", m.group(0)), normalized)
            normalized = _INLINE_CODE_RE.sub(lambda m: _stash_code("inline", m.group(0)), normalized)

        math_placeholders: Dict[str, Tuple[bool, List[InlineSegment]]] = {}
        mp_idx = 0

        def _stash_math(m: re.Match) -> str:
            nonlocal mp_idx
            mp_idx += 1
            tok = f"@@MATH_TOK_{mp_idx}@@"
            if m.group("display_dollar") is not None:
                is_disp = True
                segs = self._convert_math_segments(
                    m.group("dd_body").strip(), True, formulas, m.group(0), render_mode=render_mode
                )
            elif m.group("display_bracket") is not None:
                is_disp = True
                segs = self._convert_math_segments(
                    m.group("db_body").strip(), True, formulas, m.group(0), render_mode=render_mode
                )
            elif m.group("display_env") is not None:
                is_disp = True
                segs = self._convert_math_segments(
                    m.group("display_env").strip(), True, formulas, m.group(0), render_mode=render_mode
                )
            elif m.group("inline_paren") is not None:
                is_disp = False
                segs = self._convert_math_segments(
                    m.group("ip_body").strip(), False, formulas, m.group(0), render_mode=render_mode
                )
            else:
                is_disp = False
                segs = self._convert_math_segments(
                    m.group("id_body").strip(), False, formulas, m.group(0), render_mode=render_mode
                )
            math_placeholders[tok] = (is_disp, segs)
            if is_disp:
                return f"\n{tok}\n"
            return tok

        tokenized = _MATH_TOKEN_RE.sub(_stash_math, normalized)
        tok_re = re.compile(r"(@@(?:MATH|CODE)_TOK_\d+@@)")

        def resolve_inline_tokens(line_str: str, bold: bool = False, italic: bool = False) -> List[InlineSegment]:
            segs: List[InlineSegment] = []
            for part in tok_re.split(line_str):
                if not part:
                    continue
                if part in math_placeholders:
                    segs.extend(math_placeholders[part][1])
                elif part in code_placeholders:
                    ckind, cval = code_placeholders[part]
                    inner = cval[1:-1] if ckind == "inline" and len(cval) >= 2 else cval
                    segs.append(InlineSegment(kind="text", text=inner, code=True))
                else:
                    if parse_markdown:
                        segs.extend(self._parse_markdown_inline(part, bold=bold, italic=italic))
                    else:
                        segs.append(InlineSegment(kind="text", text=part, bold=bold, italic=italic))
            return segs

        blocks: List[Block] = []
        lines = tokenized.split("\n")
        para_buf: List[str] = []

        def flush_para_buf() -> None:
            nonlocal para_buf
            if not para_buf:
                return
            joined = "\n".join(para_buf)
            para_buf = []
            if not joined.strip():
                return
            segs = resolve_inline_tokens(joined)
            blocks.append(Block(kind="paragraph", segments=segs))

        for line in lines:
            stripped = line.strip()

            if stripped in math_placeholders and math_placeholders[stripped][0]:
                flush_para_buf()
                disp_segs = math_placeholders[stripped][1]
                is_omml_disp = len(disp_segs) == 1 and disp_segs[0].kind == "math"
                blocks.append(
                    Block(
                        kind="display_math" if is_omml_disp else "paragraph",
                        centered=True,
                        segments=disp_segs,
                    )
                )
                continue

            if stripped in code_placeholders and code_placeholders[stripped][0] == "fence":
                flush_para_buf()
                raw_fence = code_placeholders[stripped][1]
                fence_lines = raw_fence.split("\n")
                inner_code = "\n".join(fence_lines[1:-1]) if len(fence_lines) >= 2 else raw_fence
                blocks.append(Block(kind="code_block", segments=[InlineSegment(kind="text", text=inner_code, code=True)]))
                continue

            if not stripped:
                flush_para_buf()
                continue

            if parse_markdown:
                hm = re.match(r"^(#{1,6})\s+(.*)$", line)
                if hm:
                    flush_para_buf()
                    blocks.append(Block(kind="heading", level=len(hm.group(1)), segments=resolve_inline_tokens(hm.group(2))))
                    continue

                ulm = re.match(r"^\s*[-*+]\s+(.*)$", line)
                if ulm:
                    flush_para_buf()
                    blocks.append(Block(kind="list_item", ordered=False, segments=resolve_inline_tokens(ulm.group(1))))
                    continue

                olm = re.match(r"^\s*\d+\.\s+(.*)$", line)
                if olm:
                    flush_para_buf()
                    blocks.append(Block(kind="list_item", ordered=True, segments=resolve_inline_tokens(olm.group(1))))
                    continue

            para_buf.append(line)

        flush_para_buf()
        return blocks

    @staticmethod
    def _parse_markdown_inline(text: str, bold: bool = False, italic: bool = False) -> List[InlineSegment]:
        """Parse basic **bold** and *italic* in a non-math, non-code text fragment."""
        pattern = re.compile(r"(\*\*(.+?)\*\*|__(.+?)__|\*([^\*\n]+?)\*)")
        segs: List[InlineSegment] = []
        pos = 0
        for m in pattern.finditer(text):
            if m.start() > pos:
                segs.append(InlineSegment(kind="text", text=text[pos:m.start()], bold=bold, italic=italic))
            if m.group(2) is not None:
                segs.append(InlineSegment(kind="text", text=m.group(2), bold=True, italic=italic))
            elif m.group(3) is not None:
                segs.append(InlineSegment(kind="text", text=m.group(3), bold=True, italic=italic))
            elif m.group(4) is not None:
                segs.append(InlineSegment(kind="text", text=m.group(4), bold=bold, italic=True))
            pos = m.end()
        if pos < len(text):
            segs.append(InlineSegment(kind="text", text=text[pos:], bold=bold, italic=italic))
        return segs

    # ------------------------------------------------------------------
    # Output Generators: Word CF_HTML & .docx
    # ------------------------------------------------------------------

    def _blocks_to_word_html(self, blocks: List[Block]) -> str:
        """Render structured blocks into Word-compatible HTML (rich-text runs + optional OMML)."""
        parts: List[str] = []

        def render_segments(segs: List[InlineSegment]) -> str:
            buf: List[str] = []
            for seg in segs:
                if seg.kind == "math" and seg.omml_el is not None:
                    buf.append(self.omml_to_word_html_fragment(seg.omml_el, display=seg.display))
                else:
                    esc = html.escape(seg.text).replace("\n", "<br>")
                    if seg.code:
                        esc = f"<code>{esc}</code>"
                    if seg.italic:
                        esc = f"<i>{esc}</i>"
                    if seg.bold:
                        esc = f"<b>{esc}</b>"
                    if seg.subscript:
                        esc = f"<sub>{esc}</sub>"
                    elif seg.superscript:
                        esc = f"<sup>{esc}</sup>"
                    buf.append(esc)
            return "".join(buf)

        i = 0
        while i < len(blocks):
            blk = blocks[i]
            if blk.kind == "heading":
                lvl = max(1, min(6, blk.level))
                parts.append(f"<h{lvl}>{render_segments(blk.segments)}</h{lvl}>")
                i += 1
            elif blk.kind == "display_math" or (blk.kind == "paragraph" and blk.centered):
                parts.append(f'<p class="MsoNormal" style="text-align:center;">{render_segments(blk.segments)}</p>')
                i += 1
            elif blk.kind == "code_block":
                parts.append(f"<pre><code>{render_segments(blk.segments)}</code></pre>")
                i += 1
            elif blk.kind == "list_item":
                tag = "ol" if blk.ordered else "ul"
                items_html = []
                while i < len(blocks) and blocks[i].kind == "list_item" and blocks[i].ordered == blk.ordered:
                    items_html.append(f"<li>{render_segments(blocks[i].segments)}</li>")
                    i += 1
                parts.append(f"<{tag}>{''.join(items_html)}</{tag}>")
            else:
                parts.append(f'<p class="MsoNormal">{render_segments(blk.segments)}</p>')
                i += 1

        fragment = "".join(parts) if parts else '<p class="MsoNormal"></p>'
        return (
            '<html xmlns:v="urn:schemas-microsoft-com:vml"\n'
            'xmlns:o="urn:schemas-microsoft-com:office:office"\n'
            'xmlns:w="urn:schemas-microsoft-com:office:word"\n'
            'xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"\n'
            'xmlns="http://www.w3.org/TR/REC-html40">\n'
            '<head><meta http-equiv="Content-Type" content="text/html; charset=utf-8">'
            '<meta name="ProgId" content="Word.Document"></head>\n'
            f"<body><!--StartFragment-->{fragment}<!--EndFragment--></body>\n"
            "</html>"
        )

    @staticmethod
    def _blocks_to_plain_text(blocks: List[Block]) -> str:
        lines = []
        for blk in blocks:
            lines.append("".join(seg.text for seg in blk.segments))
        return "\n\n".join(lines)

    def export_to_docx(
        self,
        source: Union[str, ConversionResult],
        output_path: str,
        parse_markdown: bool = True,
        render_mode: str = DEFAULT_RENDER_MODE,
    ) -> ConversionResult:
        """Create a .docx file with inline rich-text math runs and/or native OOXML equations."""
        if isinstance(source, ConversionResult):
            result = source
        else:
            result = self.extract_from_clipboard_data(
                source, None, parse_markdown=parse_markdown, render_mode=render_mode
            )

        from docx import Document
        from docx.shared import Pt

        doc = Document()
        normal_style = doc.styles["Normal"]
        normal_style.font.name = "Times New Roman"
        normal_style.font.size = Pt(11)

        for blk in result.blocks:
            if blk.kind == "heading":
                p = doc.add_heading(level=max(1, min(6, blk.level)))
            elif blk.kind == "list_item":
                style_name = "List Number" if blk.ordered else "List Bullet"
                p = doc.add_paragraph(style=style_name)
            else:
                p = doc.add_paragraph()

            for seg in blk.segments:
                if seg.kind == "math" and seg.omml_el is not None:
                    omml_copy = copy.deepcopy(seg.omml_el)
                    if seg.display:
                        omml_para = etree.Element(f"{{{OMML_NS}}}oMathPara")
                        omml_para.append(omml_copy)
                        p._p.append(omml_para)
                    else:
                        p._p.append(omml_copy)
                else:
                    run = p.add_run(seg.text)
                    if seg.bold:
                        run.bold = True
                    if seg.italic:
                        run.italic = True
                    if seg.subscript:
                        run.font.subscript = True
                    elif seg.superscript:
                        run.font.superscript = True
                    if seg.code:
                        run.font.name = "Consolas"

        doc.save(output_path)
        return result
