"""End-to-end verification suite for WebMath2Word (inline text + OMML + MathType + OCR + Bridge)."""

from __future__ import annotations

import json
import os
import subprocess
import tempfile
import unittest
import urllib.request
from pathlib import Path

import win32clipboard
import win32com.client
from docx import Document
from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from PyQt5.QtCore import QPoint, QTimer, Qt
from PyQt5.QtGui import QMouseEvent
from PyQt5.QtWidgets import QApplication

from clipboard_win import (
    CF_MATHML,
    build_cf_html_bytes,
    read_clipboard,
    write_mathtype_clipboard,
    write_word_clipboard,
)
from local_bridge import LocalBridgeServer
from math_converter import MathConverter
from ocr_engine import FormulaOCREngine

USER_SAMPLE = (
    r"If \(\mu=b_--\|\mathbf H\|_2\rho>0\), the disturbance-free projected updates with "
    r"\(0<a\leq1/b_+\) share a unique fixed point \(\boldsymbol\theta^*\). "
    r"For \(0\leq a_k\leq1/b_+\), the error \(E_k=\|\boldsymbol\theta_k-\boldsymbol\theta^*\|_2\) satisfies"
)


class TestWebMath2Word(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.converter = MathConverter()

    @classmethod
    def tearDownClass(cls) -> None:
        cls.converter.close()
        try:
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.CloseClipboard()
        except Exception:
            pass

    def test_01_user_sample_hybrid_text_mode_html(self) -> None:
        res = self.converter.extract_from_clipboard_data(
            USER_SAMPLE, None, parse_markdown=True, render_mode="hybrid_text"
        )
        self.assertTrue(res.has_math)
        self.assertEqual(res.formula_count, 5)
        self.assertEqual(res.success_count, 5)
        self.assertEqual(res.text_math_count, 5)
        self.assertEqual(res.omml_math_count, 0)

        self.assertNotIn("<m:oMath", res.word_html)
        self.assertNotIn("\u2217", res.word_html)
        for ch in res.word_html:
            self.assertFalse(0x1D400 <= ord(ch) <= 0x1D7FF, f"Found Plane-1 char U+{ord(ch):04X}")

        self.assertIn("<i>μ</i>", res.word_html)
        self.assertIn("<i>b</i><sub>−</sub>", res.word_html)
        self.assertIn("‖<b>H</b>‖<sub>2</sub><i>ρ</i>", res.word_html)
        self.assertIn("<b><i>θ</i></b><sup>*</sup>", res.word_html)
        self.assertIn("<i>a</i><sub><i>k</i></sub>", res.word_html)
        self.assertIn("<i>E</i><sub><i>k</i></sub>", res.word_html)

        cf_bytes = build_cf_html_bytes(res.word_html)
        header_part, _, _ = cf_bytes.partition(b"<html")
        header_lines = dict(
            line.split(":", 1) for line in header_part.decode("utf-8").strip().splitlines() if ":" in line
        )
        self.assertEqual(int(header_lines["EndHTML"]), len(cf_bytes))
        frag = cf_bytes[int(header_lines["StartFragment"]):int(header_lines["EndFragment"])].decode("utf-8")
        self.assertIn("disturbance-free projected updates", frag)

    def test_02_accents_primes_fractions_operators(self) -> None:
        text = r"Accents: \(\hat{x}, \bar{y}, \tilde{\theta}, f'(x), \frac{1}{b_+}, \frac{a+b}{c+d}, a \cdot b, -x, a - b\)"
        res = self.converter.extract_from_clipboard_data(
            text, None, parse_markdown=False, render_mode="hybrid_text"
        )
        self.assertEqual(res.formula_count, 1)
        self.assertEqual(res.text_math_count, 1)
        self.assertEqual(res.omml_math_count, 0)
        self.assertIn("\u0302", res.word_html)
        self.assertIn("\u0304", res.word_html)
        self.assertIn("\u0303", res.word_html)
        self.assertIn("′", res.word_html)
        self.assertIn("1/<i>b</i><sub>+</sub>", res.word_html)
        self.assertIn("(<i>a</i> + <i>b</i>)/(<i>c</i> + <i>d</i>)", res.word_html)
        self.assertIn("·", res.word_html)
        self.assertNotIn("\u22c5", res.word_html)
        self.assertIn("−<i>x</i>", res.word_html)
        self.assertIn("<i>a</i> − <i>b</i>", res.word_html)

    def test_03_currency_and_markdown_protection(self) -> None:
        res_cur = self.converter.extract_from_clipboard_data(
            "The price is $100 and $200, not math.", None, parse_markdown=True
        )
        self.assertFalse(res_cur.has_math)

        md = "# 标题一\n\n这是 **加粗** 和 `$x+1$` 以及公式 $y=x+1$。\n\n- 列表项 $\\alpha + \\beta$\n"
        res_md = self.converter.extract_from_clipboard_data(md, None, parse_markdown=True)
        self.assertEqual(res_md.formula_count, 2)
        self.assertEqual(res_md.text_math_count, 2)
        self.assertIn("<h1>", res_md.word_html)
        self.assertIn("<b>加粗</b>", res_md.word_html)
        self.assertIn("<code>$x+1$</code>", res_md.word_html)

    def test_04_katex_and_mathjax_html_extraction(self) -> None:
        web_html = (
            '<html><body>'
            '<p>由 KaTeX 渲染：'
            '<span class="katex"><math><semantics><mrow><mi>x</mi></mrow>'
            '<annotation encoding="application/x-tex">x^2+y^2=z^2</annotation>'
            '</semantics></math></span>，'
            '以及 MathJax：'
            '<mjx-container display="true"><math xmlns="http://www.w3.org/1998/Math/MathML">'
            '<mfrac><mi>a</mi><mi>b</mi></mfrac></math></mjx-container>'
            '</p></body></html>'
        )
        res = self.converter.extract_from_clipboard_data("由 KaTeX 渲染...", web_html, render_mode="hybrid_text")
        self.assertEqual(res.formula_count, 2)
        self.assertEqual(res.text_math_count, 1)
        self.assertEqual(res.omml_math_count, 1)
        self.assertIn("<i>x</i><sup>2</sup> + <i>y</i><sup>2</sup> = <i>z</i><sup>2</sup>", res.word_html)
        self.assertIn("<m:oMathPara>", res.word_html)

    def test_05_real_word_2021_com_all_modes(self) -> None:
        res_text = self.converter.extract_from_clipboard_data(
            USER_SAMPLE, None, parse_markdown=True, render_mode="hybrid_text"
        )
        hybrid_mixed = r"行内 \(x_k^2 + \hat{y}\) 与矩阵：$$\begin{bmatrix} 1 & 2 \\ 3 & 4 \end{bmatrix}$$"
        res_hybrid = self.converter.extract_from_clipboard_data(
            hybrid_mixed, None, parse_markdown=True, render_mode="hybrid_text"
        )
        self.assertEqual(res_hybrid.text_math_count, 1)
        self.assertEqual(res_hybrid.omml_math_count, 1)

        all_text_sample = r"行内 \(x_k\) 与行间 $$E_{k+1} \leq \frac{a+b}{c} + \sqrt{x}$$"
        res_all_text = self.converter.extract_from_clipboard_data(
            all_text_sample, None, parse_markdown=True, render_mode="all_text"
        )
        self.assertEqual(res_all_text.text_math_count, 2)
        self.assertEqual(res_all_text.omml_math_count, 0)

        res_omml = self.converter.extract_from_clipboard_data(
            USER_SAMPLE, None, parse_markdown=True, render_mode="omml"
        )
        self.assertEqual(res_omml.omml_math_count, 5)

        tmp_docx = os.path.join(tempfile.gettempdir(), "webmath2word_text_test.docx")
        self.converter.export_to_docx(USER_SAMPLE, tmp_docx, parse_markdown=True, render_mode="hybrid_text")

        docx_obj = Document(tmp_docx)
        runs = [r for p in docx_obj.paragraphs for r in p.runs]
        self.assertTrue(any(r.text == "H" and r.bold and not r.italic for r in runs))
        self.assertTrue(any(r.text == "θ" and r.bold and r.italic for r in runs))
        self.assertTrue(any(r.text == "*" and r.font.superscript for r in runs))
        self.assertTrue(any(r.text == "2" and r.font.subscript for r in runs))

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        try:
            write_word_clipboard(res_text.word_html, res_text.plain_text)
            doc1 = word.Documents.Add()
            doc1.Content.Paste()
            self.assertEqual(doc1.OMaths.Count, 0)
            txt1 = doc1.Content.Text
            self.assertIn("disturbance-free projected updates", txt1)
            self.assertIn("μ = b− − ‖H‖2ρ > 0", txt1)
            self.assertIn("0 < a ≤ 1/b+", txt1)
            self.assertIn("θ*", txt1)
            self.assertIn("Ek = ‖θk − θ*‖2", txt1)
            self.assertNotIn(r"\(", txt1)
            self.assertNotIn(r"\mu", txt1)
            self.assertNotIn(r"\mathbf", txt1)

            h_idx = txt1.index("‖H‖") + 1
            h_ch = doc1.Characters(h_idx + 1)
            self.assertEqual(h_ch.Text, "H")
            self.assertEqual(h_ch.Font.Bold, -1)
            self.assertEqual(h_ch.Font.Italic, 0)

            theta_idx = txt1.index("θ*")
            theta_ch = doc1.Characters(theta_idx + 1)
            star_ch = doc1.Characters(theta_idx + 2)
            self.assertEqual(theta_ch.Text, "θ")
            self.assertEqual(theta_ch.Font.Bold, -1)
            self.assertEqual(theta_ch.Font.Italic, -1)
            self.assertEqual(star_ch.Text, "*")
            self.assertEqual(star_ch.Font.Superscript, -1)

            sub2_idx = txt1.index("‖H‖2") + 3
            sub2_ch = doc1.Characters(sub2_idx + 1)
            self.assertEqual(sub2_ch.Text, "2")
            self.assertEqual(sub2_ch.Font.Subscript, -1)
            doc1.Close(False)

            write_word_clipboard(res_hybrid.word_html, res_hybrid.plain_text)
            doc2 = word.Documents.Add()
            doc2.Content.Paste()
            self.assertEqual(doc2.OMaths.Count, 1)
            self.assertIn("行内", doc2.Content.Text)
            doc2.Close(False)

            write_word_clipboard(res_all_text.word_html, res_all_text.plain_text)
            doc3 = word.Documents.Add()
            doc3.Content.Paste()
            self.assertEqual(doc3.OMaths.Count, 0)
            self.assertIn("√", doc3.Content.Text)
            doc3.Close(False)

            write_word_clipboard(res_omml.word_html, res_omml.plain_text)
            doc4 = word.Documents.Add()
            doc4.Content.Paste()
            self.assertEqual(doc4.OMaths.Count, 5)
            doc4.Close(False)

            doc5 = word.Documents.Open(tmp_docx, ReadOnly=True)
            self.assertEqual(doc5.OMaths.Count, 0)
            self.assertIn("disturbance-free projected updates", doc5.Content.Text)
            doc5.Close(False)
        finally:
            word.Quit(False)
            if os.path.exists(tmp_docx):
                os.remove(tmp_docx)

    def test_06_mathtype_mathml_and_clipboard(self) -> None:
        text, mml = self.converter.format_for_mathtype(
            r"\mu=b_--\|\mathbf H\|_2\rho>0", fmt="mathml", display=False
        )
        self.assertIsNotNone(mml)
        self.assertEqual(text, mml)
        self.assertTrue(text.startswith('<math xmlns="http://www.w3.org/1998/Math/MathML">'))
        self.assertNotIn("class=", text)
        self.assertNotIn("style=", text)
        self.assertIn('mathvariant="bold"', text)
        self.assertIn("&#956;", text)  # mu as pure ASCII XML entity
        for ch in text:
            self.assertLess(ord(ch), 128, "MathType MathML must be pure ASCII")
        etree.fromstring(text.encode("ascii"))

        write_mathtype_clipboard(text, mathml_str=mml)
        snap = read_clipboard()
        self.assertTrue(snap.has_our_marker)
        self.assertEqual(snap.text, text)
        win32clipboard.OpenClipboard()
        try:
            self.assertTrue(win32clipboard.IsClipboardFormatAvailable(CF_MATHML))
        finally:
            win32clipboard.CloseClipboard()

    def test_07_offline_ocr_engine(self) -> None:
        engine = FormulaOCREngine()
        img = Image.new("RGB", (520, 120), (255, 255, 255))
        draw = ImageDraw.Draw(img)
        font = None
        for font_name in ("timesi.ttf", "times.ttf", "arial.ttf"):
            try:
                font = ImageFont.truetype(font_name, 48)
                break
            except OSError:
                continue
        if font is None:
            font = ImageFont.load_default()
        draw.text((24, 32), "E = mc² + α/β", fill=(0, 0, 0), font=font)

        tex = engine.recognize(img)
        self.assertTrue(len(tex) > 3)
        self.assertIn("E", tex)
        self.assertIn("alpha", tex)
        self.assertIn("beta", tex)

        # Ensure OCR output converts cleanly to MathType MathML
        text, mml = self.converter.format_for_mathtype(tex, fmt="mathml")
        self.assertIsNotNone(mml)
        etree.fromstring(text.encode("ascii"))

    def test_08_local_bridge_and_extension_validation(self) -> None:
        received = []

        def on_grab(payload):
            received.append(payload)
            return {"ok": True, "format": "mathml", "format_label": "MathML", "tex": payload.get("tex", "")}

        srv = LocalBridgeServer(on_grab=on_grab, get_status=lambda: {"mathtype_format": "mathml"}, port=0)
        self.assertTrue(srv.start())
        try:
            with urllib.request.urlopen(f"http://127.0.0.1:{srv.port}/api/ping", timeout=3) as r:
                ping_data = json.loads(r.read().decode("utf-8"))
                self.assertTrue(ping_data["ok"])
                self.assertEqual(r.headers.get("Access-Control-Allow-Origin"), "*")

            req = urllib.request.Request(
                f"http://127.0.0.1:{srv.port}/api/grab_formula",
                data=json.dumps({"tex": r"\alpha+\beta", "source": "网页双击"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=3) as r:
                grab_data = json.loads(r.read().decode("utf-8"))
                self.assertTrue(grab_data["ok"])
                self.assertEqual(len(received), 1)
                self.assertEqual(received[0]["tex"], r"\alpha+\beta")
        finally:
            srv.stop()

        ext_dir = Path(__file__).resolve().parent / "browser_extension"
        manifest = json.loads((ext_dir / "manifest.json").read_text(encoding="utf-8"))
        self.assertEqual(manifest["manifest_version"], 3)
        for js_name in ("background.js", "page_bridge.js", "content.js", "popup.js"):
            js_path = ext_dir / js_name
            self.assertTrue(js_path.is_file(), f"Missing {js_path}")
            proc = subprocess.run(["node", "--check", str(js_path)], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, f"node --check failed for {js_name}: {proc.stderr}")

    def test_09_gui_startup_smoke(self) -> None:
        import app as gui_app

        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
        qapp = QApplication.instance() or QApplication([])
        conv = MathConverter()
        win = gui_app.MainWindow(conv, enable_bridge=False, preload_ocr=False)
        self.assertEqual(win.tabs.count(), 2)
        self.assertEqual(win.current_render_mode(), "hybrid_text")
        self.assertEqual(win.current_mathtype_format(), "mathml")

        win.fill_sample()
        win.convert_editor_to_clipboard()
        self.assertEqual(win.table.rowCount(), 6)

        res = win._process_mathtype_grab(
            tex=r"\alpha+\beta",
            raw_mathml=None,
            display=False,
            source="测试",
            fmt="mathml",
            show_corner_toast=False,
        )
        self.assertTrue(res["ok"])
        self.assertEqual(win.history_table.rowCount(), 1)
        QTimer.singleShot(300, win.quit_app)
        qapp.exec_()

    def test_10_snip_overlay_and_toast_qt59(self) -> None:
        import app as gui_app
        from snip_overlay import CornerToast, SnipOverlay

        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
        qapp = QApplication.instance() or QApplication([])

        toast = CornerToast()
        toast.show_message("Qt 5.9 提示测试", duration_ms=200)
        qapp.processEvents()
        toast.close()

        ov = SnipOverlay()
        cancelled_hits = []
        ov.cancelled.connect(lambda: cancelled_hits.append(True))
        ov.show()
        qapp.processEvents()

        # Simulate drag paint + tiny release (triggers paintEvent & mouseReleaseEvent)
        press_evt = QMouseEvent(
            QMouseEvent.MouseButtonPress, QPoint(20, 20), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier
        )
        move_evt = QMouseEvent(
            QMouseEvent.MouseMove, QPoint(120, 60), Qt.NoButton, Qt.LeftButton, Qt.NoModifier
        )
        ov.mousePressEvent(press_evt)
        ov.mouseMoveEvent(move_evt)
        ov.repaint()
        qapp.processEvents()

        # Cancel via right-click
        rpress_evt = QMouseEvent(
            QMouseEvent.MouseButtonPress, QPoint(20, 20), Qt.RightButton, Qt.RightButton, Qt.NoModifier
        )
        ov.mousePressEvent(rpress_evt)
        qapp.processEvents()
        self.assertEqual(len(cancelled_hits), 1)

        # Also test MainWindow._handle_hotkey(3) (Alt+Q path)
        conv = MathConverter()
        win = gui_app.MainWindow(conv, enable_bridge=False, preload_ocr=False)
        win._handle_hotkey(3)
        qapp.processEvents()
        self.assertIsNotNone(win._snip_overlay)
        win._snip_overlay.close()
        win._on_snip_cancelled()
        QTimer.singleShot(200, win.quit_app)
        qapp.exec_()

    def test_11_resource_cleanup_and_fast_short_circuit(self) -> None:
        # 1. Fast no-math short-circuit
        res = self.converter.extract_from_clipboard_data(
            "Just normal prose without formulas", None, require_math=True
        )
        self.assertFalse(res.has_math)
        self.assertEqual(res.word_html, "")

        # 2. Node worker idle close & transparent restart
        self.converter.format_for_mathtype(r"x^2", fmt="mathml")
        self.assertTrue(self.converter.worker.close_if_idle(0.0))
        text2, _ = self.converter.format_for_mathtype(r"y^2", fmt="mathml")
        self.assertIn("<math", text2)

        # 3. OCR engine unload
        eng = FormulaOCREngine()
        eng.load()
        self.assertTrue(eng.is_loaded)
        self.assertTrue(eng.unload())
        self.assertFalse(eng.is_loaded)

    def test_12_strip_eq_numbers_and_outer_spaces(self) -> None:
        from math_converter import clean_latex_formula, normalize_mathml_for_mathtype

        # 1. Exact user screenshot case: \mathbf{m}_D = \mathbf{R}\mathbf{m}_S + \mathbf{r} \times (\mathbf{R}\mathbf{f}_S). \tag{21}
        tex_21 = r"\mathbf{m}_D = \mathbf{R}\mathbf{m}_S + \mathbf{r} \times (\mathbf{R}\mathbf{f}_S). \tag{21}"
        mml_text, mml_payload = self.converter.format_for_mathtype(tex_21, fmt="mathml", display=True)
        self.assertIsNotNone(mml_payload)
        self.assertTrue(mml_text.startswith('<math xmlns="http://www.w3.org/1998/Math/MathML">'))
        self.assertNotIn("<mtable", mml_text)
        self.assertNotIn("<mtd", mml_text)
        self.assertNotIn("<mspace", mml_text)
        self.assertNotIn("(21)", mml_text)
        self.assertNotIn("<mn>21</mn>", mml_text)
        self.assertIn('mathvariant="bold"', mml_text)

        raw_text, _ = self.converter.format_for_mathtype(tex_21, fmt="latex_raw", display=True)
        self.assertEqual(raw_text, r"\mathbf{m}_D = \mathbf{R}\mathbf{m}_S + \mathbf{r} \times (\mathbf{R}\mathbf{f}_S).")

        # 2. Leading/trailing spaces, \quad, \qquad, OCR eq numbers, equation/aligned wrappers
        self.assertEqual(
            clean_latex_formula(r"  \quad \mathbf{m}_D = \mathbf{R}\mathbf{m}_S \qquad (21)  "),
            r"\mathbf{m}_D = \mathbf{R}\mathbf{m}_S",
        )
        self.assertEqual(
            clean_latex_formula(r"E_{k+1} \leq (1 - a_k \mu) E_k + a_k \|\mathbf{H}\|_2 \|\boldsymbol{\xi}_k\|_2. (27)"),
            r"E_{k+1} \leq (1 - a_k \mu) E_k + a_k \|\mathbf{H}\|_2 \|\boldsymbol{\xi}_k\|_2.",
        )
        self.assertEqual(
            clean_latex_formula(r"\begin{equation} a = b \label{eq:1} \tag{3.2a} \end{equation}"),
            "a = b",
        )
        self.assertEqual(
            clean_latex_formula(r"\begin{aligned} { } & { a = b } \\ \end{aligned}"),
            "a = b",
        )

        # 3. Raw MathJax <mlabeledtr> MathML with leading/trailing <mspace/>
        raw_mlabeled = (
            '<math xmlns="http://www.w3.org/1998/Math/MathML" display="block">'
            '<mspace width="1em"/>'
            '<mtable><mlabeledtr><mtd><mtext>(21)</mtext></mtd>'
            '<mtd><mrow><mi>x</mi><mo>=</mo><mn>1</mn></mrow></mtd></mlabeledtr></mtable>'
            '<mspace width="2em"/>'
            '</math>'
        )
        norm_mlabeled = normalize_mathml_for_mathtype(raw_mlabeled)
        self.assertNotIn("<mtable", norm_mlabeled)
        self.assertNotIn("<mspace", norm_mlabeled)
        self.assertNotIn("21", norm_mlabeled)
        self.assertIn("<mi>x</mi><mo>=</mo><mn>1</mn>", norm_mlabeled)

        # 4. Non-regression: legitimate parentheses in math MUST NOT be stripped
        for keep_tex in (
            r"y = f(1)",
            r"y = x + (2)",
            r"y = \sin(0)",
            r"\mathbf{x} = (1, 2)",
        ):
            self.assertEqual(clean_latex_formula(keep_tex), keep_tex)

    def test_13_mathtype_script_mpadded_and_aligned(self) -> None:
        import re
        from math_converter import normalize_mathml_for_mathtype

        # 1. Exact user formula with \mathcal, \mathbf, \mathrm, \begin{aligned}, and \tag{1}
        tex = (
            r"\begin{aligned}"
            r" \mathcal{S} &= \mathcal{E}(\mathcal{D}_{\mathrm{src}}), \quad \mathcal{G} = \mathcal{P}(\mathbf{P}), \quad \mathbf{J}_0 = \mathcal{C}(\mathcal{D}_{\mathrm{cal}}), \\"
            r" \mathbf{T}_{F,k}^{\mathrm{cmd}} &= \mathcal{U}(\mathcal{S}, \mathcal{G}, \mathbf{J}_0; s_k, \mathcal{W}_k, \mathbf{x}_k)."
            r" \end{aligned} \tag{1}"
        )
        mml_text, mml_payload = self.converter.format_for_mathtype(tex, fmt="mathml", display=True)
        self.assertIsNotNone(mml_payload)
        self.assertNotIn("<mpadded", mml_text)
        self.assertNotIn("<mphantom", mml_text)
        self.assertNotIn("<menclose", mml_text)
        self.assertNotIn("(1)", mml_text)

        # Every numeric entity must be BMP (<= 0xFFFF) so MathType 6.9 never renders black diamonds
        for code_str in re.findall(r"&#(\d+);", mml_text):
            self.assertLessEqual(int(code_str), 0xFFFF, f"Found non-BMP entity &#{code_str};")

        for ch_sym in ("S", "D", "G", "P", "C", "U", "W"):
            self.assertIn(f'<mi mathvariant="script">{ch_sym}</mi>', mml_text)
        self.assertIn("<mi>&#8496;</mi>", mml_text)  # BMP U+2130 script E
        for roman in ("src", "cal", "cmd"):
            self.assertIn(f'<mi mathvariant="normal">{roman}</mi>', mml_text)
        self.assertIn('columnalign="right"', mml_text)
        self.assertIn('columnalign="left"', mml_text)
        etree.fromstring(mml_text.encode("ascii"))

        # 2. All Plane-1 math styles (\mathbb, \mathfrak, \mathsf, \mathtt, \boldsymbol)
        styles_tex = r"\mathbb{R}, \mathbb{E}, \mathfrak{g}, \mathsf{T}, \mathtt{x}, \boldsymbol{\theta}"
        styles_mml, _ = self.converter.format_for_mathtype(styles_tex, fmt="mathml", display=False)
        for code_str in re.findall(r"&#(\d+);", styles_mml):
            self.assertLessEqual(int(code_str), 0xFFFF, f"Found non-BMP entity &#{code_str};")
        self.assertIn('<mi mathvariant="double-struck">E</mi>', styles_mml)
        self.assertIn('<mi mathvariant="fraktur">g</mi>', styles_mml)
        self.assertIn('<mi mathvariant="sans-serif">T</mi>', styles_mml)
        self.assertIn('<mi mathvariant="monospace">x</mi>', styles_mml)
        self.assertIn('<mi mathvariant="bold-italic">&#952;</mi>', styles_mml)
        etree.fromstring(styles_mml.encode("ascii"))

        # 3. Direct <mphantom> and <menclose> sanitization
        dirty_mml = (
            '<math xmlns="http://www.w3.org/1998/Math/MathML">'
            '<mrow><mphantom><mi>x</mi></mphantom><menclose notation="box"><mi>y</mi></menclose>'
            '<msub><mi>A</mi><mphantom><mi>z</mi></mphantom></msub></mrow></math>'
        )
        clean_dirty = normalize_mathml_for_mathtype(dirty_mml)
        self.assertNotIn("<mphantom", clean_dirty)
        self.assertNotIn("<menclose", clean_dirty)
        self.assertIn("<mi>y</mi>", clean_dirty)
        self.assertIn("<msub><mi>A</mi><mrow", clean_dirty)
        etree.fromstring(clean_dirty.encode("ascii"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
