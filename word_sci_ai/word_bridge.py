# -*- coding: utf-8 -*-
"""Surgical Microsoft Word COM bridge with Zotero/EndNote/MathType/OMath protection and Track Changes."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import pythoncom
import win32com.client

from diff_utils import compute_char_edits

SPECIAL_CHARS = {"\r", "\x0b", "\x07", "\x0c", "\x01", "\x02", "\x13", "\x14", "\x15", "\t"}


class WordBridgeError(Exception):
    """User-friendly error raised when interacting with Microsoft Word."""


@dataclass
class ProtectedSpan:
    start: int
    end: int
    kind: str  # cite | field | mathtype | omath | image | footnote | para | special
    display: str
    token: str


@dataclass
class EditableSegment:
    start: int
    end: int
    text: str


@dataclass
class SelectionSnapshot:
    doc_name: str
    doc_full_name: str
    sel_start: int
    sel_end: int
    auto_expanded_paragraph: bool
    editable_segments: List[EditableSegment]
    protected_spans: List[ProtectedSpan]
    tokenized_text: str
    display_text: str
    plain_text: str
    expected_tokens: List[str]
    counts: Dict[str, int] = field(default_factory=dict)
    has_existing_revisions: bool = False


def get_word_app(app_override: Any = None) -> Any:
    """Return the active Word.Application COM object (or `app_override` for isolated tests)."""
    if app_override is not None:
        return app_override
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        return win32com.client.GetActiveObject("Word.Application")
    except Exception as exc:
        raise WordBridgeError(
            "未检测到正在运行的 Microsoft Word。请先打开需要写作的 Word 文档。"
        ) from exc


def _sanitize_label(text: str, max_len: int = 32) -> str:
    cleaned = re.sub(r"[\r\n\t\x01-\x1f]+", " ", text or "").strip()
    cleaned = cleaned.replace("[", "(").replace("]", ")")
    if len(cleaned) > max_len:
        cleaned = cleaned[: max_len - 1].rstrip() + "…"
    return cleaned


def _classify_field(code_text: str) -> str:
    upper = (code_text or "").upper()
    if any(k in upper for k in ("ZOTERO", "EN.CITE", "REF ", "SEQ ", "CITATION", "ADDIN")):
        return "cite"
    return "field"


def _merge_protected_spans(spans: List[ProtectedSpan]) -> List[ProtectedSpan]:
    """Sort and merge overlapping/nested protected spans, keeping the outer span."""
    if not spans:
        return []
    ordered = sorted(spans, key=lambda s: (s.start, -s.end))
    merged: List[ProtectedSpan] = []
    for sp in ordered:
        if sp.end <= sp.start:
            continue
        if not merged or sp.start >= merged[-1].end:
            merged.append(sp)
        else:
            # Extend if partially overlapping; nested inner spans are absorbed
            if sp.end > merged[-1].end:
                merged[-1].end = sp.end
    return merged


def _assign_tokens(spans: List[ProtectedSpan]) -> None:
    counters = {"cite": 0, "field": 0, "eq": 0, "obj": 0, "para": 0}
    for sp in spans:
        if sp.kind == "cite":
            idx = counters["cite"]
            counters["cite"] += 1
            label = _sanitize_label(sp.display)
            sp.token = f"[[CITE_{idx}: {label}]]" if label else f"[[CITE_{idx}]]"
        elif sp.kind == "field":
            idx = counters["field"]
            counters["field"] += 1
            label = _sanitize_label(sp.display)
            sp.token = f"[[FIELD_{idx}: {label}]]" if label else f"[[FIELD_{idx}]]"
        elif sp.kind in ("omath", "mathtype"):
            idx = counters["eq"]
            counters["eq"] += 1
            sp.token = f"[[EQ_{idx}]]"
        elif sp.kind == "para":
            idx = counters["para"]
            counters["para"] += 1
            sp.token = f"[[PARA_{idx}]]"
        else:
            idx = counters["obj"]
            counters["obj"] += 1
            sp.token = f"[[OBJ_{idx}]]"


def extract_selection(app_override: Any = None) -> SelectionSnapshot:
    """Extract Word selection (or current paragraph if cursor only) while locking protected objects."""
    word = get_word_app(app_override)
    try:
        if word.Documents.Count == 0:
            raise WordBridgeError("Word 中没有打开的文档。")
        doc = word.ActiveDocument
        sel = word.Selection
    except WordBridgeError:
        raise
    except Exception as exc:
        raise WordBridgeError(f"无法读取 Word 当前文档（请确认 Word 未处于弹窗阻塞状态）: {exc}") from exc

    auto_expanded = False
    r_start = int(sel.Start)
    r_end = int(sel.End)

    if r_start == r_end:
        para_range = sel.Paragraphs(1).Range
        r_start = int(para_range.Start)
        r_end = int(para_range.End)
        # Trim trailing paragraph mark if paragraph is non-empty
        if r_end > r_start:
            tail = doc.Range(r_end - 1, r_end).Text
            if tail == "\r":
                r_end -= 1
        auto_expanded = True

    if r_end <= r_start:
        raise WordBridgeError("当前选区或光标所在段落为空，请先选中要处理的英文段落。")

    sel_range = doc.Range(r_start, r_end)
    has_existing_revisions = False
    try:
        if sel_range.Revisions.Count > 0:
            has_existing_revisions = True
    except Exception:
        pass

    raw_spans: List[ProtectedSpan] = []

    # 1. Fields (Zotero, EndNote, Cross-refs, SEQ, etc.)
    try:
        for f in sel_range.Fields:
            f_start = int(f.Code.Start) - 1
            f_end = int(f.Code.End) + 1
            vis_text = ""
            try:
                res = f.Result
                if res is not None:
                    f_end = max(f_end, int(res.End) + 1)
                    vis_text = res.Text or ""
            except Exception:
                pass
            f_start = max(r_start, f_start)
            f_end = min(r_end, f_end)
            if f_end > f_start:
                kind = _classify_field(getattr(f.Code, "Text", ""))
                raw_spans.append(
                    ProtectedSpan(
                        start=f_start,
                        end=f_end,
                        kind=kind,
                        display=_sanitize_label(vis_text),
                        token="",
                    )
                )
    except Exception:
        pass

    # 2. Native Word OMaths
    try:
        for om in sel_range.OMaths:
            om_r = om.Range
            s, e = max(r_start, int(om_r.Start)), min(r_end, int(om_r.End))
            if e > s:
                raw_spans.append(ProtectedSpan(start=s, end=e, kind="omath", display="[公式]", token=""))
    except Exception:
        pass

    # 3. InlineShapes (MathType 6 OLE equations, images, charts)
    try:
        for sh in sel_range.InlineShapes:
            sh_r = sh.Range
            s, e = max(r_start, int(sh_r.Start)), min(r_end, int(sh_r.End))
            if e > s:
                kind = "image"
                disp = "[图片]"
                try:
                    if int(sh.Type) == 1:  # wdInlineShapeEmbeddedOLEObject
                        cls_type = str(sh.OLEFormat.ClassType or "")
                        if "Equation" in cls_type or "DSMT" in cls_type:
                            kind = "mathtype"
                            disp = "[MathType公式]"
                except Exception:
                    pass
                raw_spans.append(ProtectedSpan(start=s, end=e, kind=kind, display=disp, token=""))
    except Exception:
        pass

    # 4. Footnotes & Endnotes
    for coll_name in ("Footnotes", "Endnotes"):
        try:
            coll = getattr(sel_range, coll_name)
            for note in coll:
                ref = note.Reference
                s, e = max(r_start, int(ref.Start)), min(r_end, int(ref.End))
                if e > s:
                    raw_spans.append(
                        ProtectedSpan(start=s, end=e, kind="footnote", display="[注脚]", token="")
                    )
        except Exception:
            pass

    merged_objs = _merge_protected_spans(raw_spans)

    # Compute complement gaps and split on structural/control characters
    gaps: List[Tuple[int, int]] = []
    cur = r_start
    for sp in merged_objs:
        if sp.start > cur:
            gaps.append((cur, sp.start))
        cur = max(cur, sp.end)
    if cur < r_end:
        gaps.append((cur, r_end))

    all_protected: List[ProtectedSpan] = list(merged_objs)
    editable_segments: List[EditableSegment] = []

    for g_start, g_end in gaps:
        gap_text = doc.Range(g_start, g_end).Text or ""
        if len(gap_text) != (g_end - g_start):
            # Hidden text or existing deleted revisions shift character offsets
            has_existing_revisions = True
            editable_segments.append(EditableSegment(start=g_start, end=g_end, text=gap_text))
            continue

        seg_buf: List[str] = []
        seg_start = g_start
        for idx, ch in enumerate(gap_text):
            abs_pos = g_start + idx
            if ch in SPECIAL_CHARS:
                if seg_buf:
                    editable_segments.append(
                        EditableSegment(start=seg_start, end=abs_pos, text="".join(seg_buf))
                    )
                    seg_buf.clear()
                if ch == "\r":
                    all_protected.append(
                        ProtectedSpan(start=abs_pos, end=abs_pos + 1, kind="para", display="\n", token="")
                    )
                else:
                    all_protected.append(
                        ProtectedSpan(start=abs_pos, end=abs_pos + 1, kind="special", display=ch, token="")
                    )
                seg_start = abs_pos + 1
            else:
                seg_buf.append(ch)
        if seg_buf:
            editable_segments.append(
                EditableSegment(start=seg_start, end=g_end, text="".join(seg_buf))
            )

    all_protected.sort(key=lambda s: s.start)
    _assign_tokens(all_protected)

    # Interleave segments and protected spans in exact document order
    # Guarantees len(editable_segments) == len(all_protected) + 1 when we insert empty boundary segments if needed
    aligned_segments: List[EditableSegment] = []
    seg_by_pos = sorted(editable_segments, key=lambda s: s.start)
    seg_idx = 0

    cursor = r_start
    for sp in all_protected:
        matched_text = ""
        matched_start = cursor
        matched_end = sp.start
        parts: List[str] = []
        while seg_idx < len(seg_by_pos) and seg_by_pos[seg_idx].end <= sp.start:
            parts.append(seg_by_pos[seg_idx].text)
            seg_idx += 1
        matched_text = "".join(parts)
        aligned_segments.append(
            EditableSegment(start=matched_start, end=matched_end, text=matched_text)
        )
        cursor = sp.end

    tail_parts: List[str] = []
    while seg_idx < len(seg_by_pos):
        tail_parts.append(seg_by_pos[seg_idx].text)
        seg_idx += 1
    aligned_segments.append(EditableSegment(start=cursor, end=r_end, text="".join(tail_parts)))

    tok_parts: List[str] = []
    disp_parts: List[str] = []
    plain_parts: List[str] = []
    for i, sp in enumerate(all_protected):
        seg_txt = aligned_segments[i].text
        tok_parts.append(seg_txt)
        disp_parts.append(seg_txt)
        plain_parts.append(seg_txt)

        tok_parts.append(sp.token)
        if sp.kind == "para":
            disp_parts.append("\n")
            plain_parts.append("\n")
        else:
            disp_parts.append(sp.token)
            plain_parts.append((sp.display or " ") if sp.kind in ("cite", "field") else " ")

    tail_txt = aligned_segments[-1].text
    tok_parts.append(tail_txt)
    disp_parts.append(tail_txt)
    plain_parts.append(tail_txt)

    counts = {
        "cite": sum(1 for s in all_protected if s.kind in ("cite", "field")),
        "eq": sum(1 for s in all_protected if s.kind in ("omath", "mathtype")),
        "obj": sum(1 for s in all_protected if s.kind in ("image", "footnote", "special")),
    }

    return SelectionSnapshot(
        doc_name=str(doc.Name),
        doc_full_name=str(doc.FullName),
        sel_start=r_start,
        sel_end=r_end,
        auto_expanded_paragraph=auto_expanded,
        editable_segments=aligned_segments,
        protected_spans=all_protected,
        tokenized_text="".join(tok_parts),
        display_text="".join(disp_parts),
        plain_text="".join(plain_parts),
        expected_tokens=[s.token for s in all_protected],
        counts=counts,
        has_existing_revisions=has_existing_revisions,
    )


def apply_polished_with_track_changes(
    snapshot: SelectionSnapshot,
    polished_segments: List[str],
    attach_summary_comment: str = "",
    app_override: Any = None,
) -> Dict[str, int]:
    """Apply word-level diffs in reverse order under native Word Track Changes inside one UndoRecord."""
    if snapshot.has_existing_revisions:
        raise WordBridgeError(
            "所选段落中已包含未接受的修订标记或隐藏文本。为避免偏移错位，请先在 Word 中「接受/拒绝」该段现有修订，或改用「仅插批注」。"
        )

    if len(polished_segments) != len(snapshot.editable_segments):
        raise WordBridgeError(
            f"分段数量不匹配（预期 {len(snapshot.editable_segments)}，实际 {len(polished_segments)}）。"
        )

    word = get_word_app(app_override)
    doc = word.ActiveDocument
    if str(doc.Name) != snapshot.doc_name:
        raise WordBridgeError(
            f"当前活动文档已切换为「{doc.Name}」，与读取时的「{snapshot.doc_name}」不一致，请重新读取选区。"
        )

    # Pre-flight verification: ensure user has not edited the paragraph since extraction
    for seg in snapshot.editable_segments:
        if seg.end > seg.start:
            current_txt = doc.Range(seg.start, seg.end).Text or ""
            if current_txt != seg.text:
                raise WordBridgeError(
                    "检测到你在等待润色期间修改了原段落内容，请点击「读取 Word 选中内容」重新获取最新文本后再应用。"
                )

    undo_record = None
    try:
        undo_record = word.UndoRecord
        undo_record.StartCustomRecord("SCI AI 修订润色")
    except Exception:
        undo_record = None

    prev_track = bool(doc.TrackRevisions)
    prev_updating = bool(word.ScreenUpdating)
    edits_applied = 0
    segments_modified = 0
    first_edit_pos: Optional[int] = None

    try:
        word.ScreenUpdating = False
        doc.TrackRevisions = True
        try:
            doc.ShowRevisions = True
        except Exception:
            pass

        # Iterate segments from back to front so earlier document offsets stay valid
        for seg, new_text in reversed(list(zip(snapshot.editable_segments, polished_segments))):
            if seg.text == new_text:
                continue
            if seg.end == seg.start and not new_text:
                continue

            char_edits = compute_char_edits(seg.text, new_text)
            if not char_edits:
                continue
            segments_modified += 1

            for edit in reversed(char_edits):
                abs_s = seg.start + edit.orig_start
                abs_e = seg.start + edit.orig_end
                if first_edit_pos is None or abs_s < first_edit_pos:
                    first_edit_pos = abs_s

                if edit.replacement == "":
                    if abs_e > abs_s:
                        doc.Range(abs_s, abs_e).Delete()
                        edits_applied += 1
                elif abs_s == abs_e:
                    r = doc.Range(abs_s, abs_s)
                    r.Text = edit.replacement
                    edits_applied += 1
                else:
                    doc.Range(abs_s, abs_e).Text = edit.replacement
                    edits_applied += 1

        if attach_summary_comment and attach_summary_comment.strip():
            anchor = first_edit_pos if first_edit_pos is not None else snapshot.sel_start
            anchor_end = min(snapshot.sel_end, anchor + 20)
            doc.Comments.Add(
                Range=doc.Range(anchor, anchor_end),
                Text=f"[SCI AI 润色说明]\n{attach_summary_comment.strip()}",
            )
    finally:
        try:
            doc.TrackRevisions = prev_track
        except Exception:
            pass
        try:
            word.ScreenUpdating = prev_updating
        except Exception:
            pass
        if undo_record is not None:
            try:
                undo_record.EndCustomRecord()
            except Exception:
                pass

    return {"edits_applied": edits_applied, "segments_modified": segments_modified}


def apply_single_comment_on_selection(
    snapshot: SelectionSnapshot,
    comment_text: str,
    app_override: Any = None,
) -> None:
    """Attach a single Word Comment on the extracted selection without modifying any text."""
    word = get_word_app(app_override)
    doc = word.ActiveDocument
    if str(doc.Name) != snapshot.doc_name:
        raise WordBridgeError("当前活动文档已切换，请重新读取选区。")

    anchor_end = min(snapshot.sel_end, snapshot.sel_start + 50)
    doc.Comments.Add(Range=doc.Range(snapshot.sel_start, anchor_end), Text=comment_text)


def _find_quote_range(snapshot: SelectionSnapshot, quote: str) -> Tuple[int, int]:
    """Locate `quote` inside `snapshot.editable_segments`, returning (doc_start, doc_end)."""
    if quote:
        for seg in snapshot.editable_segments:
            idx = seg.text.find(quote)
            if idx != -1:
                return seg.start + idx, seg.start + idx + len(quote)

        q_lower = quote.lower()
        for seg in snapshot.editable_segments:
            idx = seg.text.lower().find(q_lower)
            if idx != -1:
                return seg.start + idx, seg.start + idx + len(quote)

    fallback_end = min(snapshot.sel_end, snapshot.sel_start + 40)
    return snapshot.sel_start, fallback_end


def apply_reviewer_comments(
    snapshot: SelectionSnapshot,
    comments: List[Dict[str, str]],
    app_override: Any = None,
) -> int:
    """Insert multiple Reviewer Comments anchored to their quoted phrases inside one UndoRecord."""
    if not comments:
        return 0

    word = get_word_app(app_override)
    doc = word.ActiveDocument
    if str(doc.Name) != snapshot.doc_name:
        raise WordBridgeError("当前活动文档已切换，请重新读取选区。")

    undo_record = None
    try:
        undo_record = word.UndoRecord
        undo_record.StartCustomRecord("SCI AI 审稿批注")
    except Exception:
        undo_record = None

    added = 0
    try:
        for item in comments:
            quote = item.get("quote", "")
            category = item.get("category", "建议")
            text = item.get("comment", "").strip()
            if not text:
                continue
            r_s, r_e = _find_quote_range(snapshot, quote)
            doc.Comments.Add(
                Range=doc.Range(r_s, r_e),
                Text=f"[SCI AI · {category}] {text}",
            )
            added += 1
    finally:
        if undo_record is not None:
            try:
                undo_record.EndCustomRecord()
            except Exception:
                pass

    return added
