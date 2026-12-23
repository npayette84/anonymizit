"""Text and known logos on the screen: read when the picture changes, then followed in the frames between."""

from __future__ import annotations

from collections import deque
from dataclasses import dataclass, field, replace
from os.path import commonprefix

import cv2
import numpy as np
from PIL import Image

from . import codes, ocr

BLOCK = 8  # changes are looked for in squares of this many pixels of the half-size copy
CODE = "QR code or barcode"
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
    # The same line with fewer or more letters, as it stood a moment before.
    grew_from: Sighting | None = None

    def place(self, frame: int, box) -> tuple[int, int, int, int]:
        dx, dy = self.moves.get(frame, (0, 0))
        return box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy

    def place_by(self, dx: int, dy: int) -> tuple[int, int, int, int]:
        return self.box[0] + dx, self.box[1] + dy, self.box[2] + dx, self.box[3] + dy


@dataclass
class _Reading:
    """One frame that is read, and what is known about it so far."""

    number: int
    start: int  # the first frame after the last reading
    pixels: np.ndarray
    half: np.ndarray
    changed: np.ndarray | None  # squares that differ from the last reading
    area: list[int] | None = None  # the part to read
    survivors: list[Sighting] = field(default_factory=list)
    done: list[tuple] = field(default_factory=list)  # lines that need no second reading
    gone: int = 0

    def changes_in(self, box) -> bool:
        size = BLOCK * 2
        x0, y0, x1, y1 = (max(0, v) // size for v in box)
        return bool(self.changed[y0 : y1 + 1, x0 : x1 + 1].any())

    def changes_beside(self, box) -> bool:
        """Somebody can be typing the next word of this line. Then all of it has to be read again."""
        x0, y0, x1, y1 = box
        wide = (y1 - y0) * 5
        return self.changes_in((x0 - wide, y0, x1 + wide, y1))

    def widen(self) -> None:
        """A line that is only partly in the changed area has to be read whole, so the part is generous."""
        height, width = self.pixels.shape[:2]
        margin = 48
        x0, y0, x1, y1 = self.area or (0, 0, width, height)
        for box in [s.box for s in self.survivors if s.box not in self.done]:
            x0, y0, x1, y1 = min(x0, box[0]), min(y0, box[1]), max(x1, box[2]), max(y1, box[3])
        self.area = [max(0, x0 - margin * 3), max(0, y0 - margin), min(width, x1 + margin * 3), min(height, y1 + margin)]
        if (self.area[2] - self.area[0]) * (self.area[3] - self.area[1]) > 0.6 * width * height:
            self.area = [0, 0, width, height]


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
        now = _Reading(number, self._since[0][0] if changed is not None and self._since else number, pixels, half, changed)
        if changed is not None:
            self._sort_live(now)
        now.widen()
        new = self._admit([*self._lines(now), *self._logos(now), *self._codes(now)], now)
        self.readings.append(number)
        self._pages.append((number, half))
        self._base = half
        self._latest = None
        self._read_at = time
        # Nothing new was read: the next reading can wait a little longer.
        self._wait = QUICK if new or now.gone else min(SLOW, self._wait * 1.5)
        self._usual = np.zeros((-(-half.shape[0] // BLOCK), -(-half.shape[1] // BLOCK)), bool)
        if changed is not None:
            self._usual = cv2.dilate(changed.astype(np.uint8), np.ones((3, 3), np.uint8)) > 0
        self._since.clear()

    # --- the steps of one reading ------------------------------------------------------------------

    def _sort_live(self, now: _Reading) -> None:
        """Which of the known lines still stand where they were, which moved and which are gone."""
        rows, cols = np.nonzero(now.changed)
        size = BLOCK * 2
        now.area = [int(cols.min()) * size, int(rows.min()) * size, (int(cols.max()) + 1) * size, (int(rows.max()) + 1) * size]
        stay = [s for s in self.live if not now.changes_in(s.box)]
        for sighting in stay:
            sighting.last = now.number
            if sighting.line and not now.changes_beside(sighting.box):
                now.done.append(sighting.box)
        for sighting in [s for s in self.live if s not in stay]:
            if _still(self._base, now.half, sighting.box):
                # Something moved near it, but its own picture is still there: it stays, whatever the next reading makes of it.
                sighting.last = now.number
                now.survivors.append(sighting)
                if self._whole(sighting, now, 0, 0):
                    now.done.append(sighting.box)
            else:
                now.gone += not self._followed(sighting, now)
                box = sighting.box
                now.area = [min(now.area[0], box[0]), min(now.area[1], box[1]), max(now.area[2], box[2]), max(now.area[3], box[3])]
        self.live = stay

    def _followed(self, sighting: Sighting, now: _Reading) -> bool:
        """Look for a line that left its place. It stays covered where it stood until this reading, and where it moved to."""
        self.sightings.append(replace(sighting, last=now.number, moves=dict(sighting.moves)))
        mover = replace(sighting, first=now.start, last=now.start - 1, moves={})
        self._carry(mover, self._base, self._since, True)
        if not mover.moves:
            return False
        self.sightings.append(mover)
        if mover.last != now.number:
            return False
        dx, dy = mover.moves.get(now.number, (0, 0))
        line = _moved(sighting.line, dx, dy) if sighting.line else None
        reach = (sighting.reach[0] + dx, sighting.reach[1] + dx) if sighting.reach else None
        now.survivors.append(replace(sighting, line=line, box=sighting.place_by(dx, dy), first=now.number, last=now.number, moves={}, reach=reach))
        if self._whole(sighting, now, dx, dy):
            now.done.append(sighting.place_by(dx, dy))
        return True

    def _lines(self, now: _Reading) -> list[Sighting]:
        if not self.read_text:
            return []
        sheet = now.pixels
        if now.done:
            sheet = sheet.copy()
            for x0, y0, x1, y1 in now.done:
                part = sheet[max(0, y0) : y1, max(0, x0) : x1]
                if part.size:
                    part[:] = np.median(part.reshape(-1, 3), axis=0)
        left, top, right, bottom = now.area
        out = []
        for line in ocr.read(Image.fromarray(sheet[top:bottom, left:right, ::-1])):
            if _drawing(line, now.pixels.shape[0]):
                continue
            line = _moved(line, left, top)
            # The crop can hold half of a neighbour that was already read whole.
            if any(s.line and _shared(line.box, s.box) > 0.5 and not _longer(line.box, s.box) for s in self.live):
                continue
            out.append(Sighting(line, line.box, now.start, now.number, reach=_beside(now.half, line.box)))
        return out

    def _logos(self, now: _Reading) -> list[Sighting]:
        left, top, right, bottom = now.area
        part = now.half[top // 2 : bottom // 2, left // 2 : right // 2]
        found = [(logo.name, box) for logo in self.logos for box in logo.find(part)]
        return [Sighting(None, tuple(v * 2 + now.area[i % 2] for i, v in enumerate(box)), now.start, now.number, logo=name) for name, box in found]

    def _codes(self, now: _Reading) -> list[Sighting]:
        left, top, right, bottom = now.area
        found = codes.find(now.pixels[top:bottom, left:right, ::-1], scales=(1,))
        return [Sighting(None, (b[0] + left, b[1] + top, b[2] + left, b[3] + top), now.start, now.number, logo=CODE) for b in found]

    def _admit(self, fresh: list[Sighting], now: _Reading) -> int:
        """Take in what this reading found, and the lines that moved. Gives how many are new."""
        new = 0
        for sighting in fresh:
            known = [*self.live, *now.survivors]
            same = next((s for s in known if s.logo == sighting.logo and _same(s, sighting)), None)
            if same:
                same.last = now.number
                continue
            new += 1
            sighting.grew_from = next((s for s in [*known, *reversed(self.sightings[-60:])] if _grew(s, sighting)), None)
            # A reading can skip a line that was there all along. It counts from when its picture first stood there.
            for earlier, grey in reversed(self._pages):
                if not _still(now.half, grey, sighting.box):
                    break
                sighting.first = min(sighting.first, earlier)
            if now.changed is not None and len(self._since) > 1:
                back = replace(sighting, first=now.number, last=now.number, moves={}, grew_from=None)
                self._carry(back, now.half, list(self._since)[-2::-1], False)
                if back.moves:
                    self.sightings.append(back)
            self.live.append(sighting)
        for sighting in now.survivors:
            # The same place can be read in slightly different ways. A few of them are enough.
            if sum(_shared(sighting.box, s.box) > 0.8 and _shared(s.box, sighting.box) > 0.8 for s in self.live) < 4:
                self.live.append(sighting)
            else:
                self.sightings.append(sighting)
        return new

    def _whole(self, sighting: Sighting, now: _Reading, dx: int, dy: int) -> bool:
        """A line that was read well and has nothing new beside it. Typing more letters makes it a new line."""
        if sighting.line is None or sighting.line.score < 0.93:
            return False
        tall = (sighting.box[3] - sighting.box[1]) // 2
        return _still(self._base, now.half, sighting.box, dx, dy, beside=tall * 2) and not now.changes_beside(sighting.place_by(dx, dy))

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


def _longer(box, other) -> bool:
    """This line goes on where the other one stopped, on one side at least."""
    more = (box[3] - box[1]) * 0.3
    return box[0] < other[0] - more or box[2] > other[2] + more


def _grew(old: Sighting, new: Sighting) -> bool:
    """The same line while somebody types in it or takes letters away, at its end or anywhere else."""
    if not old.line or not new.line or old.last < new.first - 2:
        return False
    a, b = (sighting.line.text.replace(" ", "").casefold() for sighting in (old, new))
    tall = new.box[3] - new.box[1]
    if a == b or abs(old.box[1] - new.box[1]) > tall * 0.5 or abs(old.box[0] - new.box[0]) > tall:
        return False
    start = len(commonprefix([a, b]))
    same = start + len(commonprefix([a[start:][::-1], b[start:][::-1]]))
    # The last letter is often misread while it is drawn.
    return same >= min(len(a), len(b)) - 2 and same >= 1


def _same(a: Sighting, b: Sighting) -> bool:
    if (a.line and a.line.text) != (b.line and b.line.text):
        return False
    return all(abs(p - q) <= 6 for p, q in zip(a.box, b.box))
