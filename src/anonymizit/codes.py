"""QR codes and barcodes. A phone reads them, so they are covered like the text they stand for."""

from __future__ import annotations

from functools import lru_cache

import numpy as np
from PIL import Image

Boxed = tuple[int, int, int, int]
MAX_SIDE = 5000


def available() -> bool:
    try:
        import cv2  # noqa: F401
    except ImportError:
        return False
    return True


@lru_cache(maxsize=1)
def _readers():
    import cv2

    return cv2.QRCodeDetector(), cv2.barcode.BarcodeDetector()


def _corners(answer) -> list:
    """OpenCV answers with a flag and corners, and with None for nothing."""
    found, points = answer[0], answer[1]
    return [] if not found or points is None else [np.asarray(p, float).reshape(-1, 2) for p in points]


def find(image: Image.Image | np.ndarray, scales: tuple[float, ...] = (1, 2, 0.5)) -> list[Boxed]:
    """A box around every code, with its quiet edge."""
    if not available():
        return []
    import cv2

    grey = np.ascontiguousarray(np.asarray(image.convert("L")) if isinstance(image, Image.Image) else cv2.cvtColor(np.ascontiguousarray(image), cv2.COLOR_RGB2GRAY))
    height, width = grey.shape
    if min(grey.shape) < 21:  # the smallest QR code has 21 dots a side
        return []
    square, striped = _readers()
    boxes = []
    # The readers miss small codes and very large ones, so each size is tried.
    for scale in scales:
        if max(grey.shape) * scale > MAX_SIDE or min(grey.shape) * scale < 21:
            continue
        dark = grey if scale == 1 else cv2.resize(grey, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA if scale < 1 else cv2.INTER_CUBIC)
        light = 255 - dark  # a phone also reads a white code on a dark ground
        ways = ((square.detectMulti, 20, dark), (square.detect, 20, dark), (square.detectMulti, 20, light), (square.detect, 20, light), (striped.detectMulti, 50, dark))
        for reader, calm, shown in ways:
            try:
                found = _corners(reader(shown))
            except cv2.error:
                continue
            for points in (p for p in found if len(p) == 4 and _busy(shown, p, calm)):
                (x0, y0), (x1, y1) = points.min(axis=0) / scale, points.max(axis=0) / scale
                edge = max(4, 0.08 * max(x1 - x0, y1 - y0))
                box = max(0, int(x0 - edge)), max(0, int(y0 - edge)), min(width, int(x1 + edge) + 1), min(height, int(y1 + edge) + 1)
                if box[2] - box[0] >= 21 and box[3] - box[1] >= 10 and not any(_inside(box, other) for other in boxes):
                    boxes.append(box)
    return boxes


def _inside(box: Boxed, other: Boxed) -> bool:
    return other[0] <= box[0] and other[1] <= box[1] and other[2] >= box[2] and other[3] >= box[3]


def _busy(grey: np.ndarray, points: np.ndarray, calm: int) -> bool:
    """A code changes between dark and light many times in nearly every line. Coloured squares and tables do not."""
    import cv2

    side = 210
    level = np.array([(0, 0), (side, 0), (side, side), (0, side)], np.float32)
    part = cv2.warpPerspective(grey, cv2.getPerspectiveTransform(points.astype(np.float32), level), (side, side))
    dark = part < (int(part.min()) + int(part.max())) / 2
    changes = [np.percentile((lines[:, 1:] != lines[:, :-1]).sum(axis=1), calm) for lines in (dark, dark.T)]
    # A QR code is busy both ways, a barcode one way.
    return min(changes) >= 6 if calm < 50 else max(changes) >= 16
