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
from dsh_backend import (
    build_dsh_overlay_yaml,
    detect_dsh,
    load_dsh_model_catalog,
    test_dsh_connection,
)
from local_server import send_local_command, start_command_server
from prompts import (
    build_polish_messages,
    build_review_messages,
    parse_polish_response,
    parse_review_response,
)
from word_bridge import (
    _sanitize_label,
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
        cfg["dsh"]["reasoning_effort"] = "high"
        save_config(cfg, p)
        loaded = load_config(p)
        assert loaded["glossary"] == ["PINN", "L-BFGS"]
        assert loaded["dsh"]["reasoning_effort"] == "high"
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
    assert "line-height: 160%" in html_out and "line-height: 1." not in html_out

    # Regression: IEEE brackets sanitized + tolerant label omission + [[PARA_N]] normalization in diff
    assert _sanitize_label("[1-3]") == "(1-3)"
    assert _sanitize_label("") == ""
    ieee_tokens = ["[[CITE_0: (1)]]", "[[FIELD_0]]", "[[PARA_0]]"]
    ieee_orig = f"We show {ieee_tokens[0]} and {ieee_tokens[1]}.{ieee_tokens[2]}Next line."
    ieee_pol_omitted = "We demonstrate [[CITE_0]] and [[FIELD_0]].[[PARA_0]]Next sentence."
    ok4, err4, segs4 = validate_placeholders(ieee_orig, ieee_pol_omitted, ieee_tokens)
    assert ok4 and not err4 and segs4 == ["We demonstrate ", " and ", ".", "Next sentence."]
    html_para = render_html_diff(ieee_orig, ieee_pol_omitted)
    assert "[[PARA_" not in html_para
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


def test_dsh_backend_detection_and_catalog() -> None:
    print("[6/7] Testing dsh_backend detection, catalog & overlay YAML...")
    det = detect_dsh()
    assert det["installed"], f"Expected DeepSeek Harness to be detected, got {det}"
    assert det["mode"] == "electron-direct", f"Unexpected mode: {det['mode']}"

    cat = load_dsh_model_catalog(det)
    models = cat["models"]
    providers = {p["id"] for p in cat["providers"]}
    assert len(models) >= 50, f"Expected >=50 DSH models, got {len(models)}"
    assert {"workbuddy-global", "workbuddy", "magpie", "deepseek-account"}.issubset(providers)
    assert cat["free_count"] >= 4

    for prov, mod in (
        ("workbuddy-global", "deepseek-v4.1-flash"),
        ("workbuddy", "hy4free"),
        ("magpie", "gemini-web/gemini-4-neon"),
        ("deepseek-account", "deepseek-flash"),
    ):
        yml = build_dsh_overlay_yaml(prov, mod, det["dsh_home"])
        assert "\r\n" not in yml, "Overlay YAML must be LF-only"
        assert "agent-default-model" in yml
        assert f"provider: {prov}" in yml
        assert f"model: {mod}" in yml
        if prov in ("workbuddy", "workbuddy-global"):
            assert "file:///" in yml and "- insert:" in yml

    # Verify per-model supported_efforts parsing and reasoningEffort overlay injection
    astra = next((m for m in models if m["key"] == "magpie-responses::codex/gpt-6.3-astra"), None)
    if astra is not None:
        assert {"low", "medium", "high", "xhigh", "max"}.issubset(set(astra["supported_efforts"])), (
            f"Unexpected astra efforts: {astra['supported_efforts']}"
        )
    wb_with_eff = [m for m in models if m["provider"] == "workbuddy-global" and m.get("supported_efforts")]
    assert len(wb_with_eff) >= 1, "Expected WorkBuddy models with parsed supported_efforts"

    yml_high = build_dsh_overlay_yaml(
        "magpie-responses", "codex/gpt-6.3-astra", det["dsh_home"], reasoning_effort="high"
    )
    assert "reasoningEffort: high" in yml_high
    yml_def = build_dsh_overlay_yaml(
        "magpie-responses", "codex/gpt-6.3-astra", det["dsh_home"], reasoning_effort="default"
    )
    assert "reasoningEffort:" not in yml_def
    print(f"  -> OK ({len(models)} models, {cat['free_count']} free 0x)")


def test_dsh_live_ping() -> None:
    print("[7/7] Testing live DeepSeek Harness 0x free model ping (reasoning_effort=low)...")
    ok, msg = test_dsh_connection("workbuddy-global", "deepseek-v4.1-flash", reasoning_effort="low")
    assert ok, f"DSH live ping failed: {msg}"
    print(f"  -> OK ({msg})")


if __name__ == "__main__":
    test_config_store()
    test_diff_and_placeholders()
    test_prompts()
    test_local_server()
    test_isolated_word_com()
    test_dsh_backend_detection_and_catalog()
    test_dsh_live_ping()
    print("\nALL WORD_SCI_AI VERIFICATION TESTS PASSED!")
