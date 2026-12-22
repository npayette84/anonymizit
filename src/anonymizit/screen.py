"""Text and known logos on the screen: read when the picture changes, then followed in the frames between."""

from __future__ import annotations

from collections import deque
from dataclasses import dataclass, field

import cv2
import numpy as np
from PIL import Image

from . import ocr

BLOCK = 8  # changes are looked for in squares of this many pixels of the half-size copy
QUICK, SLOW = 0.3, 1.0  # seconds between two readings while the picture keeps changing


@dataclass
class Sighting:
    """A line of text or a logo, from its first to its last frame, with the places it moved to."""

    line: ocr.Line | None
    box: tuple[int, int, int, int]
    first: int
    last: int
    moves: dict[int, tuple[int, int]] = field(default_factory=dict)
    logo: str = ""
    # How far letters go on to the left and right of the line without having been read.
    reach: tuple[int, int] | None = None

    def place(self, frame: int, box) -> tuple[int, int, int, int]:
        dx, dy = self.moves.get(frame, (0, 0))
        return box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy

    def place_by(self, dx: int, dy: int) -> tuple[int, int, int, int]:
        return self.box[0] + dx, self.box[1] + dy, self.box[2] + dx, self.box[3] + dy


class Logo:
    """One logo the user showed, looked for at any size."""

    def __init__(self, name: str, picture: Image.Image) -> None:
        self.name = name
        flat = Image.new("RGB", picture.size, "white")
        rgba = picture.convert("RGBA")
        flat.paste(rgba, mask=rgba.getchannel("A"))
        grey = cv2.cvtColor(np.asarray(flat), cv2.COLOR_RGB2GRAY)
        # Empty margins would only make the match weaker.
        ink = np.abs(grey.astype(int) - int(grey[0, 0])) > 25
        if ink.any():
            ys, xs = np.nonzero(ink)
            grey = grey[ys.min() : ys.max() + 1, xs.min() : xs.max() + 1]
        if max(grey.shape) > 400:
            k = 400 / max(grey.shape)
            grey = cv2.resize(grey, None, fx=k, fy=k, interpolation=cv2.INTER_AREA)
        self.grey = grey

    def find(self, grey: np.ndarray, floor: float = 0.72) -> list[tuple[int, int, int, int]]:
        """grey is a half-size copy of the frame. Boxes are in the size of that copy."""
        height, width = self.grey.shape
        hits = []
        size = 14.0
        while size <= min(grey.shape[0] * 0.8, 420):
            k = size / height
            w, h = max(8, round(width * k)), round(size)
            size *= 1.12
            if w >= grey.shape[1] or h >= grey.shape[0]:
                break
            part = cv2.resize(self.grey, (w, h), interpolation=cv2.INTER_AREA if k < 1 else cv2.INTER_LINEAR)
            if part.std() < 4:
                continue
            match = cv2.matchTemplate(grey, part, cv2.TM_CCOEFF_NORMED)
            np.nan_to_num(match, copy=False, posinf=0, neginf=0)
            # The same logo in white on black counts too.
            for sheet in (match, -match):
                while True:
                    _, best, _, (x, y) = cv2.minMaxLoc(sheet)
                    if best < floor:
                        break
                    hits.append((best, (x, y, x + w, y + h)))
                    sheet[max(0, y - h // 2) : y + h // 2 + 1, max(0, x - w // 2) : x + w // 2 + 1] = 0
                    if len(hits) > 200:
                        break
        kept: list = []
        for _, box in sorted(hits, key=lambda b: -b[0]):
            if all(min(box[2], o[2]) <= max(box[0], o[0]) or min(box[3], o[3]) <= max(box[1], o[1]) for o in kept):
                kept.append(box)
        pad = 3
        return [(b[0] - pad, b[1] - pad, b[2] + pad, b[3] + pad) for b in kept]


class Screen:
    """Feed it every frame in order. sightings then says what stood where, and when."""

    def __init__(self, rate: float, read_text: bool, logos: list[Logo]) -> None:
        self.rate, self.read_text, self.logos = rate, read_text, logos
        self.sightings: list[Sighting] = []
        self.live: list[Sighting] = []
        self.readings: list[int] = []
        self._base: np.ndarray | None = None  # what the last reading saw
        self._read_at = 0.0
        self._wait = QUICK
        self._usual: np.ndarray = np.zeros((1, 1), bool)  # squares that keep changing
        self._since: deque = deque()  # frames since the last reading
        self._pages: deque = deque(maxlen=60)  # what the last readings of this shot saw
        self._latest: tuple | None = None  # the newest frame that changed and was not read

    @staticmethod
    def _half(pixels: np.ndarray) -> np.ndarray:
        grey = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
        return cv2.resize(grey, None, fx=0.5, fy=0.5, interpolation=cv2.INTER_AREA)

    def _changed(self, a: np.ndarray, b: np.ndarray) -> np.ndarray:
        difference = cv2.blur(cv2.absdiff(a, b), (3, 3))
        h, w = difference.shape
        rows, cols = -(-h // BLOCK), -(-w // BLOCK)
        difference = cv2.copyMakeBorder(difference, 0, rows * BLOCK - h, 0, cols * BLOCK - w, cv2.BORDER_CONSTANT)
        return difference.reshape(rows, BLOCK, cols, BLOCK).max(axis=(1, 3)) > 14

    def add(self, number: int, time: float, pixels: np.ndarray, cut: bool) -> None:
        half = self._half(pixels)
        if self._base is None or cut:
            self._close(number - 1)
            self._since.clear()
            self._latest = None
            self._pages.clear()
            self._read(number, time, pixels, half, None)
            return
        changed = self._changed(self._base, half)
        if not changed.any():
            if self._latest is not None:
                # Something came and went between two readings: read it from the copy that was kept.
                kept, self._latest = self._latest, None
                self._read(*kept)
                changed = self._changed(self._base, half)
            else:
                for sighting in self.live:
                    sighting.last = number
                return
        self._since.append((number, half))
        # A camera picture changes all the time. A change where it was still is what a new word looks like.
        news = int((changed & ~self._usual).sum()) >= 3
        if time - self._read_at >= (QUICK if news else self._wait):
            self._read(number, time, pixels, half, changed)
        else:
            self._latest = (number, time, pixels.copy(), half, changed)

    def _close(self, last: int) -> None:
        if self._latest is not None:
            kept, self._latest = self._latest, None
            self._read(*kept)
        for sighting in self.live:
            sighting.last = max(sighting.last, last)
            self._carry(sighting, self._base, self._since, True)
        self.sightings += self.live
        self.live = []

    def _carry(self, sighting: Sighting, start: np.ndarray, frames, forward: bool) -> None:
        """Follow a line from one frame through the next ones (or the ones before), by looking for its own picture."""
        x0, y0, x1, y1 = (v // 2 for v in sighting.box)
        h, w = start.shape
        x0, y0, x1, y1 = max(0, x0), max(0, y0), min(w, x1 + 1), min(h, y1 + 1)
        if x1 - x0 < 4 or y1 - y0 < 4:
            return
        part = start[y0:y1, x0:x1]
        if part.std() < 2:
            return
        dx = dy = vx = vy = 0
        for number, grey in frames:
            tall, wide = max(40, (y1 - y0) * 2), 48
            best = None
            for gx, gy in {(dx, dy), (dx + vx, dy + vy)}:
                ax, ay = max(0, x0 + gx - wide), max(0, y0 + gy - tall)
                area = grey[ay : min(h, y1 + gy + tall), ax : min(w, x1 + gx + wide)]
                if area.shape[0] < part.shape[0] or area.shape[1] < part.shape[1]:
                    continue
                match = cv2.matchTemplate(area, part, cv2.TM_CCOEFF_NORMED)
                _, score, _, (mx, my) = cv2.minMaxLoc(match)
                if best is None or score > best[0] + 0.02:
                    best = (score, ax + mx - x0, ay + my - y0)
            if best is None or best[0] < 0.6:
                if vx or vy:
                    # Half off the screen or smeared: one more frame at the speed it had.
                    sighting.moves[number] = ((dx + vx) * 2, (dy + vy) * 2)
                    sighting.first, sighting.last = (sighting.first, max(sighting.last, number)) if forward else (min(sighting.first, number), sighting.last)
                break
            vx, vy = best[1] - dx, best[2] - dy
            dx, dy = best[1], best[2]
            if dx or dy:
                sighting.moves[number] = (dx * 2, dy * 2)
            if forward:
                sighting.last = max(sighting.last, number)
            else:
                sighting.first = min(sighting.first, number)

    def _read(self, number: int, time: float, pixels: np.ndarray, half: np.ndarray, changed) -> None:
        area = None
        start = number
        gone: list[Sighting] = []
        survivors: list[Sighting] = []
        done: list = []  # lines that need no second reading
        new = 0
        if changed is not None:
            start = self._since[0][0] if self._since else number
            rows, cols = np.nonzero(changed)
            size = BLOCK * 2
            area = [int(cols.min()) * size, int(rows.min()) * size, (int(cols.max()) + 1) * size, (int(rows.max()) + 1) * size]
            stay = []
            for sighting in self.live:
                x0, y0, x1, y1 = sighting.box
                hit = changed[max(0, y0 // size) : y1 // size + 1, max(0, x0 // size) : x1 // size + 1].any()
                (gone if hit else stay).append(sighting)
            for sighting in stay:
                sighting.last = number
                if sighting.line:
                    done.append(sighting.box)
            for sighting in gone:
                # Something moved near it, but its own picture is still there: it stays, whatever the next reading makes of it.
                if _still(self._base, half, sighting.box):
                    sighting.last = number
                    survivors.append(sighting)
                    if self._whole(sighting, half, 0, 0):
                        done.append(sighting.box)
                    continue
                # Still covered where it stood until this reading, and where it moved to.
                static = Sighting(sighting.line, sighting.box, sighting.first, number, dict(sighting.moves), sighting.logo, sighting.reach)
                self.sightings.append(static)
                mover = Sighting(sighting.line, sighting.box, start, start - 1, {}, sighting.logo, sighting.reach)
                self._carry(mover, self._base, self._since, True)
                if mover.moves:
                    self.sightings.append(mover)
                    if mover.last == number:
                        dx, dy = mover.moves.get(number, (0, 0))
                        line = _moved(sighting.line, dx, dy) if sighting.line else None
                        reach = (sighting.reach[0] + dx, sighting.reach[1] + dx) if sighting.reach else None
                        survivors.append(Sighting(line, sighting.place_by(dx, dy), number, number, {}, sighting.logo, reach))
                        if self._whole(sighting, half, dx, dy):
                            done.append(sighting.place_by(dx, dy))
                area = [min(area[0], sighting.box[0]), min(area[1], sighting.box[1]), max(area[2], sighting.box[2]), max(area[3], sighting.box[3])]
            self.live = stay
            gone = [s for s in gone if s not in survivors]
        height, width = pixels.shape[:2]
        if area is None:
            area = [0, 0, width, height]
        # A line that is only partly in the changed area has to be read whole, so the crop is generous.
        margin = 48
        area = [max(0, area[0] - margin * 3), max(0, area[1] - margin), min(width, area[2] + margin * 3), min(height, area[3] + margin)]
        if (area[2] - area[0]) * (area[3] - area[1]) > 0.6 * width * height:
            area = [0, 0, width, height]
        fresh: list[Sighting] = []
        if self.read_text:
            sheet = pixels
            if done:
                sheet = pixels.copy()
                for x0, y0, x1, y1 in done:
                    part = sheet[max(0, y0) : y1, max(0, x0) : x1]
                    if part.size:
                        part[:] = np.median(part.reshape(-1, 3), axis=0)
            for line in ocr.read(Image.fromarray(sheet[area[1] : area[3], area[0] : area[2], ::-1])):
                if _drawing(line, height):
                    continue
                line = _moved(line, area[0], area[1])
                # The crop can hold half of a neighbour that was already read whole.
                if any(s.line and _shared(line.box, s.box) > 0.5 for s in self.live):
                    continue
                fresh.append(Sighting(line, line.box, start, number, reach=_beside(half, line.box)))
        if self.logos:
            for logo in self.logos:
                part = half[area[1] // 2 : area[3] // 2, area[0] // 2 : area[2] // 2]
                for box in logo.find(part):
                    box = tuple(v * 2 + area[i % 2] for i, v in enumerate(box))
                    fresh.append(Sighting(None, box, start, number, logo=logo.name))
        for sighting in fresh:
            same = next((s for s in [*self.live, *survivors] if s.logo == sighting.logo and _same(s, sighting)), None)
            if same:
                same.last = number
                continue
            new += 1
            # A reading can skip a line that was there all along. It counts from when its picture first stood there.
            for earlier, grey in reversed(self._pages):
                if not _still(half, grey, sighting.box):
                    break
                sighting.first = min(sighting.first, earlier)
            if changed is not None and len(self._since) > 1:
                back = Sighting(sighting.line, sighting.box, number, number, {}, sighting.logo, sighting.reach)
                self._carry(back, half, list(self._since)[-2::-1], False)
                if back.moves:
                    self.sightings.append(back)
            self.live.append(sighting)
        for sighting in survivors:
            # The same place can be read in slightly different ways. A few of them are enough.
            if sum(_shared(sighting.box, s.box) > 0.8 and _shared(s.box, sighting.box) > 0.8 for s in self.live) < 4:
                self.live.append(sighting)
            else:
                self.sightings.append(sighting)
        self.readings.append(number)
        self._pages.append((number, half))
        self._base = half
        self._latest = None
        self._read_at = time
        # Nothing new was read: the next reading can wait a little longer.
        self._wait = QUICK if new or gone else min(SLOW, self._wait * 1.5)
        self._usual = np.zeros((-(-half.shape[0] // BLOCK), -(-half.shape[1] // BLOCK)), bool)
        if changed is not None:
            self._usual = cv2.dilate(changed.astype(np.uint8), np.ones((3, 3), np.uint8)) > 0
        self._since.clear()

    def _whole(self, sighting: Sighting, half: np.ndarray, dx: int, dy: int) -> bool:
        """A line that was read well and has nothing new beside it. Typing more letters makes it a new line."""
        if sighting.line is None or sighting.line.score < 0.93:
            return False
        tall = (sighting.box[3] - sighting.box[1]) // 2
        return _still(self._base, half, sighting.box, dx, dy, beside=tall * 2)

    def finish(self, last: int) -> list[Sighting]:
        self._close(last)
        return self.sightings


def _moved(line: ocr.Line, dx: int, dy: int) -> ocr.Line:
    def at(b):
        return b[0] + dx, b[1] + dy, b[2] + dx, b[3] + dy

    return ocr.Line(line.text, tuple(ocr.Word(w.text, w.start, w.end, at(w.box)) for w in line.words), at(line.box), line.score)


def _drawing(line: ocr.Line, height: int) -> bool:
    """Shapes in the room read as one huge letter. A real title that big is read without doubt."""
    tall = line.box[3] - line.box[1]
    return tall > max(60, height / 8) and (line.score < 0.9 or len(line.text.strip()) < 3)


def _beside(half: np.ndarray, box) -> tuple[int, int]:
    """Follow the letters past both ends of a line that was read. A short first name is easily skipped by the reader."""
    x0, y0, x1, y1 = (max(0, v // 2) for v in box)
    band = half[y0 : y1 + 1].astype(int)
    tall = y1 - y0
    if tall < 5 or x1 - x0 < 4:
        return box[0], box[2]
    paper = int(np.median(band[:, x0:x1]))
    near = np.abs(band - paper) < 25
    # Letters leave some of the paper free in every column. Another picture next to the line does not.
    paper_there, ink = near.mean(axis=0) > 0.3, ~near.all(axis=0)

    def walk(x: int, step: int) -> int:
        end, blank, limit = x, 0, x + step * tall * 9
        while 0 <= x < band.shape[1] and x != limit and paper_there[x] and blank <= tall * 0.6:
            if ink[x]:
                end, blank = x, 0
            else:
                blank += 1
            x += step
        return end

    left, right = walk(x0, -1), walk(min(x1, band.shape[1] - 1), 1)
    return min(box[0], left * 2 - 2), max(box[2], right * 2 + 4)


def _still(before: np.ndarray, after: np.ndarray, box, dx: int = 0, dy: int = 0, beside: int = 0) -> bool:
    """The same letters stand in this place in both frames, or dx and dy further in the second one."""
    h, w = before.shape
    left, right = max(0, -(dx // 2)), min(w, w - dx // 2)
    x0, y0, x1, y1 = max(left, box[0] // 2 - beside), max(0, box[1] // 2), min(right, box[2] // 2 + 1 + beside), min(h, box[3] // 2 + 1)
    dx, dy = dx // 2, dy // 2
    if y0 + dy < 0 or y1 + dy > h or x1 <= x0 or y1 <= y0:
        return False
    a, b = before[y0:y1, x0:x1], after[y0 + dy : y1 + dy, x0 + dx : x1 + dx]
    if a.shape != b.shape or a.size < 16 or a.std() < 2 or b.std() < 2:
        return False
    return float(cv2.matchTemplate(a, b, cv2.TM_CCOEFF_NORMED)[0, 0]) > 0.9


def _shared(box, other) -> float:
    w, h = min(box[2], other[2]) - max(box[0], other[0]), min(box[3], other[3]) - max(box[1], other[1])
    return max(0, w) * max(0, h) / max(1, (box[2] - box[0]) * (box[3] - box[1]))


def _same(a: Sighting, b: Sighting) -> bool:
    if (a.line and a.line.text) != (b.line and b.line.text):
        return False
    return all(abs(p - q) <= 6 for p, q in zip(a.box, b.box))
