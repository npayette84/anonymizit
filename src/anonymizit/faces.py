"""Where the faces are in a picture. Uses the CenterFace model that comes with anonymizit."""

from __future__ import annotations

import os
from functools import lru_cache
from pathlib import Path

import numpy as np

MODEL = Path(__file__).with_name("models") / "centerface.onnx"
LONGEST = 1920


def available() -> bool:
    try:
        import cv2  # noqa: F401
        import onnxruntime  # noqa: F401
    except ImportError:
        return False
    return True


@lru_cache(maxsize=1)
def _model():
    import onnxruntime

    options = onnxruntime.SessionOptions()
    options.log_severity_level = 3
    if os.environ.get("ANONYMIZIT_THREADS"):
        options.intra_op_num_threads = int(os.environ["ANONYMIZIT_THREADS"])
    return onnxruntime.InferenceSession(str(MODEL), options, providers=["CPUExecutionProvider"])


def _look(pixels: np.ndarray, longest: int, lowest: float, zoom: float = 1.0) -> list[tuple[float, float, float, float, float]]:
    import cv2

    height, width = pixels.shape[:2]
    scale = min(zoom, longest / max(height, width))
    # The model wants sides that divide by 32.
    w, h = max(32, round(width * scale / 32) * 32), max(32, round(height * scale / 32) * 32)
    small = cv2.resize(pixels, (w, h), interpolation=cv2.INTER_AREA if scale < 1 else cv2.INTER_CUBIC)
    batch = small[:, :, ::-1].astype(np.float32).transpose(2, 0, 1)[None]
    heat, size, shift, _ = _model().run(None, {"input.1": batch})
    rows, cols = np.nonzero(heat[0, 0] > lowest)
    score = heat[0, 0, rows, cols]
    tall, wide = np.exp(size[0, 0, rows, cols]) * 4, np.exp(size[0, 1, rows, cols]) * 4
    y, x = (rows + shift[0, 0, rows, cols] + 0.5) * 4, (cols + shift[0, 1, rows, cols] + 0.5) * 4
    sx, sy = width / w, height / h
    return [
        (float(a * sx), float(b * sy), float(c * sx), float(d * sy), float(s))
        for a, b, c, d, s in zip(x - wide / 2, y - tall / 2, x + wide / 2, y + tall / 2, score)
    ]


def _sideways(pixels: np.ndarray, lowest: float) -> list[tuple[float, float, float, float, float]]:
    """Faces of people who lie down, and of films made with the phone held the wrong way. The model only knows upright ones."""
    import cv2

    height, width = pixels.shape[:2]
    k = max(1.0, max(height, width) / 640)
    small = cv2.resize(pixels, (round(width / k), round(height / k)), interpolation=cv2.INTER_AREA) if k > 1 else pixels
    h, w = small.shape[:2]
    out = []
    for turns in (1, 2, 3):
        for x0, y0, x1, y1, score in _look(np.ascontiguousarray(np.rot90(small, turns)), 640, lowest):
            if turns == 1:
                x0, y0, x1, y1 = w - y1, x0, w - y0, x1
            elif turns == 2:
                x0, y0, x1, y1 = w - x1, h - y1, w - x0, h - y0
            else:
                x0, y0, x1, y1 = y0, h - x1, y1, h - x0
            out.append((x0 * k, y0 * k, x1 * k, y1 * k, score))
    return out


def overlap(a, b) -> float:
    """Shared area as a part of the smaller box."""
    w, h = min(a[2], b[2]) - max(a[0], b[0]), min(a[3], b[3]) - max(a[1], b[1])
    if w <= 0 or h <= 0:
        return 0.0
    return w * h / max(1e-6, min((a[2] - a[0]) * (a[3] - a[1]), (b[2] - b[0]) * (b[3] - b[1])))


def find(pixels: np.ndarray, lowest: float = 0.3, closer: bool = False) -> list[tuple[float, float, float, float, float]]:
    """Boxes (x0, y0, x1, y1, score) in a picture with blue, green, red order, best first.

    closer also looks for small faces, in a picture twice as large, and for faces on their side or upside down.
    That takes several times as long.
    """
    found = _look(pixels, LONGEST, lowest)
    if max(pixels.shape[:2]) > 800:
        # A face that fills the screen is found more easily in a small copy.
        found += _look(pixels, 640, lowest)
    if closer:
        found += _look(pixels, LONGEST * 2, max(lowest, 0.3), zoom=2.0)
        found += _sideways(pixels, max(lowest, 0.4))
    kept: list = []
    for box in sorted(found, key=lambda b: -b[4]):
        if all(overlap(box, other) < 0.5 for other in kept):
            kept.append(box)
    return kept
