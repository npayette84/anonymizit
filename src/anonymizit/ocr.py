"""Text inside pictures, with a box for every word. Uses RapidOCR when it is installed."""

from __future__ import annotations

import os
from dataclasses import dataclass
from functools import lru_cache

import numpy as np
from PIL import Image


@dataclass(frozen=True)
class Word:
    text: str
    start: int
    end: int
    box: tuple[int, int, int, int]


@dataclass(frozen=True)
class Line:
    text: str
    words: tuple[Word, ...]
    box: tuple[int, int, int, int]
    score: float


def available() -> bool:
    try:
        import rapidocr  # noqa: F401
    except ImportError:
        return False
    return True


@lru_cache(maxsize=1)
def _reader():
    from rapidocr import RapidOCR

    params = {"Global.log_level": "error"}
    if os.environ.get("ANONYMIZIT_THREADS"):
        params["EngineConfig.onnxruntime.intra_op_num_threads"] = int(os.environ["ANONYMIZIT_THREADS"])
    return RapidOCR(params=params)


def _bounds(points) -> tuple[int, int, int, int]:
    xs = [float(p[0]) for p in points]
    ys = [float(p[1]) for p in points]
    return int(min(xs)), int(min(ys)), int(max(xs)) + 1, int(max(ys)) + 1


def read(image: Image.Image) -> list[Line]:
    if min(image.size) < 12:
        return []
    # OpenCV order, as the reader expects from an array.
    pixels = np.asarray(image.convert("RGB"))[:, :, ::-1]
    result = _reader()(pixels, return_word_box=True)
    if result is None or not result.txts:
        return []
    lines = []
    word_rows = result.word_results or [()] * len(result.txts)
    for text, score, points, row in zip(result.txts, result.scores, result.boxes, word_rows):
        box = _bounds(points)
        words, at = [], 0
        for piece, _, corners in row or ():
            found = text.find(piece, at)
            if found < 0:
                words = []
                break
            words.append(Word(piece, found, found + len(piece), _bounds(corners)))
            at = found + len(piece)
        lines.append(Line(text, tuple(words), box, float(score)))
    return lines


def boxes_for(line: Line, start: int, end: int) -> list[tuple[int, int, int, int]]:
    """The boxes that hold these characters. The whole line when words could not be placed."""
    hit = [w for w in line.words if w.start < end and w.end > start]
    if not hit:
        return [line.box]
    pad = max(2, (line.box[3] - line.box[1]) // 8)
    x0, x1 = min(w.box[0] for w in hit), max(w.box[2] for w in hit)
    y0, y1 = min(line.box[1], *(w.box[1] for w in hit)), max(line.box[3], *(w.box[3] for w in hit))
    return [(x0 - pad, y0 - pad, x1 + pad, y1 + pad)]
