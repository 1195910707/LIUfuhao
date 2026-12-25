"""Offline LaTeX formula OCR engine powered by breezedeus/pix2text-mfr-1.5 (ONNX)."""

from __future__ import annotations

import gc
import os
import re
import threading
import time
from pathlib import Path
from typing import Callable, Optional

import numpy as np
import onnxruntime as ort
from PIL import Image, ImageOps
from tokenizers import Tokenizer

MODEL_REPO_ID = "breezedeus/pix2text-mfr-1.5"
REQUIRED_MODEL_FILES = (
    "encoder_model.onnx",
    "decoder_model.onnx",
    "tokenizer.json",
    "config.json",
    "preprocessor_config.json",
    "generation_config.json",
)


def _clean_decoded_tex(tex: str) -> str:
    """Clean minor BPE spacing artifacts without breaking LaTeX commands."""
    s = tex.strip()
    # Collapse spaces just inside braces: "{ 2 }" -> "{2}"
    s = re.sub(r"\{\s+", "{", s)
    s = re.sub(r"\s+\}", "}", s)
    # Remove spaces before _ and ^
    s = re.sub(r"\s+([_^])", r"\1", s)
    # Simplify LaTeX \mathord{\left/{\vphantom{...}}\right.\kern-\nulldelimiterspace} -> /
    s = re.sub(
        r"\\mathord\s*\{\s*\\left\s*/\s*\{\s*\\vphantom\s*\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}\s*\}\s*\\right\.\s*\\kern\s*-\s*\\nulldelimiterspace\s*\}",
        "/",
        s,
    )
    # Remove unsupported \kern-\nulldelimiterspace and fix \kern - <num> spacing
    s = re.sub(r"\\kern\s*-?\s*\\nulldelimiterspace", "", s)
    s = re.sub(r"\\kern\s*-\s*([0-9.])", r"\\kern-\1", s)
    s = re.sub(r"\\kern\s+([0-9.])", r"\\kern\1", s)
    # Collapse multiple spaces
    s = re.sub(r"\s{2,}", " ", s)
    from math_converter import clean_latex_formula

    return clean_latex_formula(s, strip_eq_number=True)


def preprocess_formula_image(pil_img: Image.Image) -> np.ndarray:
    """Preprocess formula crop into (1, 3, 384, 384) float32 tensor for pix2text-mfr-1.5."""
    rgb = pil_img.convert("RGB")
    arr = np.asarray(rgb, dtype=np.uint8)

    # Detect dark-mode background from border pixels and invert to black-on-white
    h, w = arr.shape[:2]
    if h >= 4 and w >= 4:
        border = np.concatenate(
            [arr[0, :, :], arr[-1, :, :], arr[:, 0, :], arr[:, -1, :]], axis=0
        )
        luma = 0.299 * border[:, 0] + 0.587 * border[:, 1] + 0.114 * border[:, 2]
        if float(np.median(luma)) < 110.0:
            arr = 255 - arr

    padded = ImageOps.expand(Image.fromarray(arr), border=16, fill=(255, 255, 255))
    bicubic = getattr(Image, "Resampling", Image).BICUBIC
    resized = padded.resize((384, 384), bicubic)
    px = (np.asarray(resized, dtype=np.float32) / 255.0 - 0.5) / 0.5
    return np.transpose(px, (2, 0, 1))[None, ...].astype(np.float32)


class FormulaOCREngine:
    """Thread-safe lazy-loaded offline formula OCR engine."""

    def __init__(self, model_dir: Optional[str] = None) -> None:
        base_dir = Path(__file__).resolve().parent
        self.model_dir = Path(model_dir) if model_dir else (base_dir / "models" / "pix2text-mfr-1.5")
        self._lock = threading.Lock()
        self._enc_sess: Optional[ort.InferenceSession] = None
        self._dec_sess: Optional[ort.InferenceSession] = None
        self._tokenizer: Optional[Tokenizer] = None
        self._loading = False
        self._load_error: Optional[str] = None
        self.last_used_monotonic: float = 0.0

    @property
    def is_loaded(self) -> bool:
        return (
            self._enc_sess is not None
            and self._dec_sess is not None
            and self._tokenizer is not None
        )

    @property
    def load_error(self) -> Optional[str]:
        return self._load_error

    def _ensure_model_files(self) -> None:
        self.model_dir.mkdir(parents=True, exist_ok=True)
        missing = [fn for fn in REQUIRED_MODEL_FILES if not (self.model_dir / fn).is_file()]
        if not missing:
            return
        from huggingface_hub import hf_hub_download

        for fn in missing:
            try:
                hf_hub_download(
                    repo_id=MODEL_REPO_ID,
                    filename=fn,
                    local_dir=str(self.model_dir),
                )
            except Exception:
                if os.environ.get("HF_ENDPOINT"):
                    raise
                hf_hub_download(
                    repo_id=MODEL_REPO_ID,
                    filename=fn,
                    local_dir=str(self.model_dir),
                    endpoint="https://hf-mirror.com",
                )

    def load(self) -> None:
        with self._lock:
            if self.is_loaded:
                return
            self._loading = True
            try:
                self._ensure_model_files()
                opts = ort.SessionOptions()
                opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
                opts.intra_op_num_threads = min(4, os.cpu_count() or 4)
                opts.inter_op_num_threads = 1
                opts.enable_mem_pattern = True
                providers = ["CPUExecutionProvider"]
                self._enc_sess = ort.InferenceSession(
                    str(self.model_dir / "encoder_model.onnx"),
                    sess_options=opts,
                    providers=providers,
                )
                self._dec_sess = ort.InferenceSession(
                    str(self.model_dir / "decoder_model.onnx"),
                    sess_options=opts,
                    providers=providers,
                )
                self._tokenizer = Tokenizer.from_file(str(self.model_dir / "tokenizer.json"))
                self._load_error = None
                self.last_used_monotonic = time.monotonic()
            except Exception as exc:
                self._load_error = str(exc)
                raise
            finally:
                self._loading = False

    def unload(self) -> bool:
        """Release ONNX Runtime sessions and tokenizer to free ~270 MB RAM when idle."""
        with self._lock:
            if not self.is_loaded:
                return False
            self._enc_sess = None
            self._dec_sess = None
            self._tokenizer = None
            self.last_used_monotonic = 0.0
        gc.collect()
        return True

    def preload_async(self, on_done: Optional[Callable[[bool, Optional[str]], None]] = None) -> None:
        """Preload ONNX sessions in a background daemon thread."""
        if self.is_loaded:
            if on_done:
                on_done(True, None)
            return

        def _worker() -> None:
            try:
                self.load()
                if on_done:
                    on_done(True, None)
            except Exception as exc:
                if on_done:
                    on_done(False, str(exc))

        t = threading.Thread(target=_worker, daemon=True)
        t.start()

    def recognize(self, pil_img: Image.Image, max_tokens: int = 512) -> str:
        """Run offline ONNX inference on a formula image and return cleaned LaTeX."""
        self.load()
        assert self._enc_sess is not None
        assert self._dec_sess is not None
        assert self._tokenizer is not None

        px = preprocess_formula_image(pil_img)
        with self._lock:
            enc_out = self._enc_sess.run(None, {"pixel_values": px})[0]
            input_ids = [1]  # bos_token_id
            for _ in range(max_tokens):
                ids_arr = np.array([input_ids], dtype=np.int64)
                logits = self._dec_sess.run(
                    None,
                    {"input_ids": ids_arr, "encoder_hidden_states": enc_out},
                )[0]
                next_id = int(np.argmax(logits[0, -1]))
                input_ids.append(next_id)
                if next_id == 2:  # eos_token_id
                    break
            decoded = self._tokenizer.decode(input_ids, skip_special_tokens=True)
            self.last_used_monotonic = time.monotonic()
        return _clean_decoded_tex(decoded)
