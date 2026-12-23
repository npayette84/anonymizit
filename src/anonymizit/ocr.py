"""Text inside pictures, with a box for every word. Uses RapidOCR when it is installed."""

from __future__ import annotations

import os
from dataclasses import dataclass
from functools import lru_cache

import numpy as np
from PIL import Image


SURE = 0.93  # below this score a line is read twice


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
    result = _reader()(pixels, use_det=True, use_cls=True, use_rec=True, return_word_box=True)  # it remembers what the last call asked for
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
        line = Line(text, tuple(words), box, float(score))
        lines.append(_upright(pixels, line) if score < SURE else line)
    return lines


def _upright(pixels: np.ndarray, line: Line) -> Line:
    """The reader sometimes takes a line for one that stands on its head. Read it again as it is, and keep the better reading."""
    x0, y0, x1, y1 = max(0, line.box[0]), max(0, line.box[1]), line.box[2], line.box[3]
    part = pixels[y0:y1, x0:x1]
    if part.shape[0] < 8 or part.shape[1] < part.shape[0]:
        return line
    again = _reader()(part, use_det=False, use_cls=False, use_rec=True, return_word_box=True)
    if again is None or not again.txts or again.scores[0] <= line.score:
        return line
    text, words, at = again.txts[0], [], 0
    found = again.word_results[0] if again.word_results else None
    step = part.shape[1] / found.line_txt_len if found and found.line_txt_len else 0
    for letters, columns in zip(found.words, found.word_cols) if step else ():
        piece = "".join(letters)
        start = text.find(piece, at)
        if start < 0:
            words = []  # the whole line is covered then
            break
        at = start + len(piece)
        words.append(Word(piece, start, at, (int(x0 + (columns[0] - 1) * step), y0, int(x0 + (columns[-1] + 2) * step) + 1, y1)))
    return Line(text, tuple(words), line.box, float(again.scores[0]))


def boxes_for(line: Line, start: int, end: int) -> list[tuple[int, int, int, int]]:
    """The boxes that hold these characters. The whole line when words could not be placed."""
    hit = [w for w in line.words if w.start < end and w.end > start]
    if not hit:
        return [line.box]
    pad = max(2, (line.box[3] - line.box[1]) // 8)
    x0, x1 = min(w.box[0] for w in hit), max(w.box[2] for w in hit)
    y0, y1 = min(line.box[1], *(w.box[1] for w in hit)), max(line.box[3], *(w.box[3] for w in hit))
    return [(x0 - pad, y0 - pad, x1 + pad, y1 + pad)]
