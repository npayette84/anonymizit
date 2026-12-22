"""Follows things from frame to frame, so that nothing shows in the frames where a finder missed it."""

from __future__ import annotations

from collections import deque
from dataclasses import dataclass, field

import cv2
import numpy as np

from .faces import overlap

START, KEEP = 0.3, 0.15  # a new face needs the first score, a followed one only the second
SMALL = 480  # width of the grey copies used for following


def small_grey(pixels: np.ndarray) -> tuple[np.ndarray, float]:
    scale = min(1.0, SMALL / pixels.shape[1])
    grey = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
    return cv2.resize(grey, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1 else grey, scale


def is_cut(before: np.ndarray, after: np.ndarray) -> bool:
    """Another shot: most of the picture changed at once and its tones did too."""
    difference = cv2.absdiff(before, after)
    if float((difference > 25).mean()) < 0.5:
        return False
    a, b = (cv2.normalize(cv2.calcHist([g], [0], None, [32], [0, 256]), None, 1, 0, cv2.NORM_L1) for g in (before, after))
    return float(np.abs(a - b).sum()) > 0.35 or float(difference.mean()) > 45


def follow(before: np.ndarray, after: np.ndarray, box, scale: float):
    """The same box one frame later, moved with what is inside it."""
    x0, y0, x1, y1 = (v * scale for v in box)
    xs, ys = np.linspace(x0, x1, 8)[1:-1], np.linspace(y0, y1, 8)[1:-1]
    points = np.array([(x, y) for y in ys for x in xs], np.float32).reshape(-1, 1, 2)
    moved, state, _ = cv2.calcOpticalFlowPyrLK(before, after, points, None, winSize=(15, 15), maxLevel=3)
    if moved is None:
        return box
    good = state.ravel() == 1
    if good.sum() < 6:
        return box
    dx, dy = np.median((moved - points).reshape(-1, 2)[good], axis=0) / scale
    limit = max(box[2] - box[0], box[3] - box[1])
    if abs(dx) > limit or abs(dy) > limit:
        return box
    return box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy


def grown(box, part: float):
    dx, dy = (box[2] - box[0]) * part, (box[3] - box[1]) * part
    return box[0] - dx, box[1] - dy, box[2] + dx, box[3] + dy


def hull(*boxes):
    return min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)


@dataclass
class Track:
    boxes: dict[int, tuple] = field(default_factory=dict)
    last: tuple = ()
    seen: int = 0  # frame of the last real sighting
    seen_box: tuple = ()
    hits: int = 0
    best: float = 0.0


class FaceTracks:
    """Feed it every frame in order, then ask for the boxes of any frame."""

    def __init__(self, rate: float) -> None:
        self.hold = max(3, round(rate * 1.5))  # frames a face stays covered after it was last seen
        self.early = max(2, round(rate))  # and before it was first seen
        self.active: list[Track] = []
        self.done: list[Track] = []
        self.past: deque = deque(maxlen=self.early + 1)
        self.scale = 1.0

    def add(self, number: int, grey: np.ndarray, scale: float, found, cut: bool) -> None:
        self.scale = scale
        if cut:
            self.done += self.active
            self.active = []
            self.past.clear()
        before = self.past[-1][1] if self.past else None
        for track in self.active:
            track.last = follow(before, grey, track.last, scale)
        free = [f for f in found if f[4] >= KEEP]
        pairs = []
        for t, track in enumerate(self.active):
            for f, face in enumerate(free):
                size = max(track.last[2] - track.last[0], face[2] - face[0])
                away = np.hypot((track.last[0] + track.last[2] - face[0] - face[2]) / 2, (track.last[1] + track.last[3] - face[1] - face[3]) / 2)
                if overlap(track.last, face) > 0.25 or away < size * 0.7:
                    pairs.append((away / size - face[4] * 0.2, t, f))
        used_t, used_f = set(), set()
        for _, t, f in sorted(pairs):
            if t in used_t or f in used_f:
                continue
            used_t.add(t)
            used_f.add(f)
            self._seen(self.active[t], number, free[f])
        for t, track in enumerate(self.active):
            if t not in used_t:
                # Out of sight for the finder: turned away or behind something. It stays covered and the box grows a little.
                lost = number - track.seen
                track.boxes[number] = grown(track.last, min(0.25, 0.02 * lost))
        self.done += [t for t in self.active if number - t.seen >= self.hold]
        self.active = [t for t in self.active if number - t.seen < self.hold]
        self.past.append((number, grey))
        for f, face in enumerate(free):
            if f not in used_f and face[4] >= START:
                # A second box on a face that is already followed is not a new face.
                same = next((t for t in self.active if t.seen == number and overlap(face, t.last) > 0.6), None)
                if same:
                    same.boxes[number] = hull(same.boxes[number], face[:4])
                    continue
                self.active.append(self._new(number, face))

    def _new(self, number: int, face) -> Track:
        track = Track(last=face[:4], seen=number, seen_box=face[:4], hits=1, best=face[4])
        track.boxes[number] = face[:4]
        box, after = face[:4], self.past[-1][1]
        for step, (earlier, grey) in enumerate(list(self.past)[-2::-1], 1):
            box = follow(after, grey, box, self.scale)
            track.boxes[earlier] = grown(box, min(0.25, 0.02 * step))
            after = grey
        return track

    def _seen(self, track: Track, number: int, face) -> None:
        gap = number - track.seen
        for n in range(track.seen + 1, number):
            # Two guesses for each missed frame: moved with the picture, and on a straight line. Both are covered.
            part = (n - track.seen) / gap
            straight = tuple(a + (b - a) * part for a, b in zip(track.seen_box, face[:4]))
            track.boxes[n] = hull(track.boxes.get(n, straight), straight)
        track.boxes[number] = track.last = track.seen_box = face[:4]
        track.seen = number
        track.hits += 1
        track.best = max(track.best, face[4])

    def finish(self) -> dict[int, list[tuple]]:
        self.done += self.active
        self.active = []
        out: dict[int, list[tuple]] = {}
        for track in self.done:
            for n in track.boxes:
                near = [track.boxes[k] for k in (n - 1, n, n + 1) if k in track.boxes]
                out.setdefault(n, []).append(hull(*near))
        return out
