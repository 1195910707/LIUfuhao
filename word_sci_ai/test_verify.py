# -*- coding: utf-8 -*-
"""Automated unit + isolated Word COM + local server verification suite for WordSciAI."""

from __future__ import annotations

import os
import sys
import tempfile
import threading
import time

from PIL import Image
import requests
import win32com.client

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config_store import load_config, normalize_chat_completions_url, save_config
from diff_utils import compute_char_edits, render_html_diff, validate_placeholders
from local_server import send_local_command, start_command_server
from prompts import (
    build_polish_messages,
    build_review_messages,
    parse_polish_response,
    parse_review_response,
)
from word_bridge import (
    apply_polished_with_track_changes,
    apply_reviewer_comments,
    extract_selection,
)


def test_config_store() -> None:
    print("[1/5] Testing config_store...")
    assert (
        normalize_chat_completions_url("https://api.deepseek.com")
        == "https://api.deepseek.com/v1/chat/completions"
    )
    assert (
        normalize_chat_completions_url("https://api.openai.com/v1/")
        == "https://api.openai.com/v1/chat/completions"
    )
    assert (
        normalize_chat_completions_url("https://example.com/v1/chat/completions")
        == "https://example.com/v1/chat/completions"
    )

    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "cfg.json")
        cfg = load_config(p)
        cfg["glossary"] = ["PINN", "L-BFGS"]
        save_config(cfg, p)
        loaded = load_config(p)
        assert loaded["glossary"] == ["PINN", "L-BFGS"]
    print("  -> OK")


def test_diff_and_placeholders() -> None:
    print("[2/5] Testing diff_utils & placeholder validation...")
    orig = "The non-convex method is very good."
    new = "The non-convex approach demonstrates superior performance."
    edits = compute_char_edits(orig, new)
    assert len(edits) >= 1
    # Reconstruct `new` by applying edits in reverse order on `orig`
    buf = orig
    for e in reversed(edits):
        buf = buf[: e.orig_start] + e.replacement + buf[e.orig_end :]
    assert buf == new, f"Reconstruction mismatch: {buf!r} != {new!r}"

    tokens = ["[[CITE_0: (Smith, 2024)]]", "[[EQ_0]]"]
    orig_tok = f"We propose {tokens[0]} using {tokens[1]}."
    good_tok = f"We introduce {tokens[0]} based on {tokens[1]}."
    ok, err, segs = validate_placeholders(orig_tok, good_tok, tokens)
    assert ok and not err and segs == ["We introduce ", " based on ", "."]

    bad_missing = f"We introduce {tokens[0]}."
    ok2, _, _ = validate_placeholders(orig_tok, bad_missing, tokens)
    assert not ok2

    bad_order = f"We introduce {tokens[1]} using {tokens[0]}."
    ok3, _, _ = validate_placeholders(orig_tok, bad_order, tokens)
    assert not ok3

    html_out = render_html_diff(orig_tok, good_tok)
    assert "diff-del" in html_out and "diff-ins" in html_out and "ph-badge" in html_out
    print("  -> OK")


def test_prompts() -> None:
    print("[3/5] Testing prompts...")
    msgs = build_polish_messages(
        "This is test [[CITE_0: (A, 2024)]].",
        level="standard",
        section="methods",
        glossary=["Navier-Stokes"],
    )
    assert len(msgs) == 2 and "Navier-Stokes" in msgs[0]["content"]

    raw = "```text\nThis was tested [[CITE_0: (A, 2024)]].\n---CHANGES---\n- 改为过去时\n```"
    body, notes = parse_polish_response(raw)
    assert body == "This was tested [[CITE_0: (A, 2024)]]."
    assert "过去时" in notes

    rev_msgs = build_review_messages("Our method always works perfectly.")
    assert len(rev_msgs) == 2
    parsed = parse_review_response(
        '```json\n[{"quote":"always works perfectly","category":"Overclaim","comment":"表述过于绝对"}]\n```'
    )
    assert len(parsed) == 1 and parsed[0]["category"] == "Overclaim"
    print("  -> OK")


def test_local_server() -> None:
    print("[4/5] Testing local_server...")
    received = []
    ev = threading.Event()
    srv = start_command_server(18769, lambda a: (received.append(a), ev.set()))
    try:
        r = requests.get("http://127.0.0.1:18769/health", timeout=2)
        assert r.status_code == 200 and r.json()["status"] == "ok"
        assert send_local_command(18769, "polish", timeout=1.0)
        assert ev.wait(2.0) and received == ["polish"]
    finally:
        srv.shutdown()
        srv.server_close()
    print("  -> OK")


def test_isolated_word_com() -> None:
    print("[5/5] Testing isolated Word COM (Fields + OMath + InlineShape + TrackChanges + Comments + Undo)...")
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    tmp_png = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
            tmp_png = tf.name
        Image.new("RGB", (8, 8), (37, 99, 235)).save(tmp_png)

        doc = word.Documents.Add()
        sel = word.Selection
        sel.TypeText("In this study, we propose a novel method ")
        # Insert a real Word Field simulating citation text
        doc.Fields.Add(Range=sel.Range, Type=35, Text='" (Smith et al., 2024)"', PreserveFormatting=False)
        sel.MoveRight(Unit=1, Count=1)
        sel.TypeText(" for solving ")
        # Insert a real Word OMath equation
        eq_range = sel.Range
        eq_range.Text = "x^2+y^2=z^2"
        om_range = doc.OMaths.Add(eq_range)
        om_range.OMaths(1).BuildUp()
        sel.SetRange(om_range.End, om_range.End)
        sel.TypeText(" with high accuracy ")
        # Insert a real InlineShape
        doc.InlineShapes.AddPicture(FileName=tmp_png, LinkToFile=False, SaveWithDocument=True, Range=sel.Range)
        sel.EndKey(Unit=6)  # wdStory
        sel.TypeParagraph()
        sel.TypeText("The experiment results is very good.")

        # Select entire document content (excluding final trailing paragraph mark)
        end_pos = max(0, doc.Content.End - 1)
        doc.Range(0, end_pos).Select()

        snap = extract_selection(app_override=word)
        assert not snap.has_existing_revisions, "Fresh doc should have no revisions"
        assert snap.counts["cite"] >= 1, f"Expected >=1 protected field/cite, got {snap.counts}"
        assert snap.counts["eq"] >= 1, f"Expected >=1 protected OMath, got {snap.counts}"
        assert snap.counts["obj"] >= 1, f"Expected >=1 protected InlineShape, got {snap.counts}"
        assert any(t.startswith("[[PARA_") for t in snap.expected_tokens), "Expected paragraph token"

        # Simulate LLM polishing prose around protected tokens without touching tokens
        polished_tok = snap.tokenized_text.replace(
            "we propose a novel method", "we introduce an effective framework"
        ).replace(
            "The experiment results is very good.",
            "The experimental results demonstrate strong performance.",
        )
        ok, err, segs = validate_placeholders(snap.tokenized_text, polished_tok, snap.expected_tokens)
        assert ok, f"Placeholder validation failed: {err}"

        res = apply_polished_with_track_changes(
            snap, segs, attach_summary_comment="优化了动词搭配与主谓一致", app_override=word
        )
        assert res["edits_applied"] >= 2
        assert doc.Fields.Count == 1, f"Field lost! Count={doc.Fields.Count}"
        assert doc.OMaths.Count == 1, f"OMath lost! Count={doc.OMaths.Count}"
        assert doc.InlineShapes.Count == 1, f"InlineShape lost! Count={doc.InlineShapes.Count}"
        assert doc.Revisions.Count > 0, "Expected Track Changes revisions to be recorded"
        assert doc.Comments.Count == 1, "Expected 1 summary comment"
        assert not doc.TrackRevisions, "doc.TrackRevisions should be restored to False"

        # Test Undo atomicity
        doc.Undo()
        assert doc.Comments.Count == 0, "Single Undo should revert summary comment too"

        # Test Reviewer Comments
        added = apply_reviewer_comments(
            snap,
            [{"quote": "novel method", "category": "表达", "comment": "建议替换为 framework"}],
            app_override=word,
        )
        assert added == 1 and doc.Comments.Count == 1
        print("  -> OK (Fields=1, OMaths=1, InlineShapes=1, Revisions>0, Undo atomic)")
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass
        if tmp_png and os.path.exists(tmp_png):
            try:
                os.remove(tmp_png)
            except Exception:
                pass


if __name__ == "__main__":
    test_config_store()
    test_diff_and_placeholders()
    test_prompts()
    test_local_server()
    test_isolated_word_com()
    print("\nALL WORD_SCI_AI VERIFICATION TESTS PASSED!")
