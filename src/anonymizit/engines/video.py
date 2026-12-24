from __future__ import annotations

import html
import re
from collections import defaultdict
from fractions import Fraction
from pathlib import Path

import numpy as np

from .. import faces, ocr, sound
from ..errors import AnonymizitError, LeakFound, Unsupported
from ..finders import Block, Finder
from ..labels import NAME_KINDS
from ..report import Report
from ..settings import Settings

NEEDS = "video needs: pip install 'anonymizit[video]'"
PAGES = 16  # covered frames that are read again
FACE_MARGIN = 0.12  # added on each side of a face before the ellipse is drawn around it


def _seconds(text: str) -> float:
    if not re.fullmatch(r"\s*(?:\d+:){0,2}\d+(?:\.\d+)?\s*", text):
        raise AnonymizitError(f"not a time: {text.strip() or 'nothing'}. Write 12, 0:12 or 1:02:30")
    total = 0.0
    for part in text.split(":"):
        total = total * 60 + float(part)
    return total


def times(text: str) -> tuple[float, float]:
    start, dash, end = text.partition("-")
    if not dash:
        raise AnonymizitError(f"write a start and an end, like 0:12-0:15, not {text}")
    span = _seconds(start), _seconds(end)
    if span[1] <= span[0]:
        raise AnonymizitError(f"{text} ends before it starts")
    return span


def check_choices(cover: list[str], silence: list[str]) -> None:
    """Says at once when an area or a time cannot be read, and not after the whole film was."""
    for one in cover:
        area(one, 10**9, 10**9)
    for one in silence:
        times(one)


def area(text: str, width: int, height: int) -> tuple[tuple[int, int, int, int], tuple[float, float] | None]:
    place, at, when = text.partition("@")
    parts = [p.strip() for p in place.split(",")]
    if len(parts) != 4 or not all(re.fullmatch(r"\d+(?:\.\d+)?%?", p) for p in parts):
        raise AnonymizitError(f"write an area as x,y,width,height in pixels or percent, not {place}")
    x, y, w, h = (float(p[:-1]) * side / 100 if p.endswith("%") else float(p) for p, side in zip(parts, (width, height) * 2))
    if w <= 0 or h <= 0 or x >= width or y >= height:
        raise AnonymizitError(f"the area {place} is not inside the {width} by {height} picture")
    return (int(x), int(y), int(np.ceil(x + w)), int(np.ceil(y + h))), times(when) if at else None


def _open(path: Path):
    import av

    try:
        return av.open(str(path))
    except (av.error.FFmpegError, OSError, ValueError) as error:
        raise Unsupported("this video cannot be opened. It may be damaged") from error


def _frames(path: Path):
    """Number, time in seconds and picture of every frame, upright."""
    import av

    with _open(path) as film:
        stream = next((s for s in film.streams.video if not s.disposition & s.disposition.__class__.attached_pic), None)
        if stream is None:
            raise Unsupported("there is no picture in this file")
        stream.thread_type = "AUTO"
        rate = float(stream.average_rate or stream.guessed_rate or 25)
        before = None
        number = 0
        try:
            for frame in film.decode(stream):
                time = frame.time
                if time is None or (before is not None and time <= before):
                    time = 0.0 if before is None else before + 1 / rate
                before = time
                pixels = frame.to_ndarray(format="bgr24")
                turn = round((frame.rotation or 0) / 90) % 4
                if turn:
                    pixels = np.rot90(pixels, turn)
                yield number, time, np.ascontiguousarray(pixels)
                number += 1
        except av.error.FFmpegError as error:
            raise Unsupported(f"this video is damaged after {number} frames") from error


class _Plan:
    """What to cover in each frame."""

    def __init__(self) -> None:
        self.faces: dict[int, list] = defaultdict(list)
        self.text: dict[int, list] = defaultdict(list)  # box and label
        self.blocks: dict[int, list] = defaultdict(list)
        self.times: list[float] = []
        self.size = (0, 0)
        self.readings: list[int] = []

    def frames(self, sighting) -> range:
        return range(max(0, sighting.first), min(len(self.times) - 1, sighting.last) + 1)


def _look(source: Path, settings: Settings, finder: Finder, report: Report, review: list) -> tuple[_Plan, float]:
    from ..screen import Logo, Screen
    from ..tracks import START, FaceTracks, is_cut, small_grey

    from .image import ocr_on

    plan, rate = _Plan(), _rate(source)
    read_text = ocr_on(settings)
    logos = [Logo(Path(p).name, _picture(p)) for p in settings.logos]
    if not read_text:
        report.add(report.to_review, "Text on the screen was not read, because OCR is off or not installed. Names in the picture can still be there.")
    screen = Screen(rate, read_text, logos)
    tracks = FaceTracks(rate)
    before = same = None
    closer = max(1, round(rate / 5))
    doubts = -9.0
    for number, time, pixels in _frames(source):
        grey, scale = small_grey(pixels)
        size = (pixels.shape[1], pixels.shape[0])
        if number == 0:
            plan.size = size
        elif size != plan.size:
            raise Unsupported("the picture size changes in the middle of this video")
        cut = before is not None and is_cut(before, grey)
        if number and not cut and np.array_equal(before, grey) and same is not None:
            found = same  # a still picture has the same faces
        else:
            found = faces.find(pixels, lowest=0.15, closer=number % closer == 0 or cut)
        same = found
        tracks.add(number, grey, scale, found, cut)
        weak = [f for f in found if f[4] < START]
        if weak and settings.review_folder and time - doubts >= 1.0 and len(review) < 60:
            doubts = time
            review.append((number, time, weak[0][:4], pixels.copy()))
        screen.add(number, time, pixels, cut)
        plan.times.append(time)
        before = grey
    if not plan.times:
        raise Unsupported("there is no picture in this file")
    plan.faces.update(tracks.finish())
    report.replaced["FACE"] += len(tracks.done)
    sightings = screen.finish(len(plan.times) - 1)
    plan.readings = screen.readings
    _text(plan, sightings, finder, settings, report)
    return plan, rate


def _rate(source: Path) -> float:
    with _open(source) as film:
        if not film.streams.video:
            raise Unsupported("there is no picture in this file")
        stream = film.streams.video[0]
        return float(stream.average_rate or stream.guessed_rate or 25)


def _picture(path):
    from PIL import Image

    try:
        with Image.open(path) as opened:
            opened.load()
            return opened.convert("RGBA")
    except (OSError, ValueError) as error:
        raise AnonymizitError(f"the logo {path} cannot be opened: {error}") from error


class _Lines:
    """The text of a film: which lines stood on the screen together, and what to cover in each."""

    def __init__(self, plan: _Plan, sightings) -> None:
        from .image import join_lines

        self.lines = {id(s.line): s.line for s in sightings if s.line}
        self.reach = {id(s.line): s.reach for s in sightings if s.line and s.reach}
        self.boxes: dict[int, dict] = defaultdict(dict)
        # Lines that stood on the screen together read on from one another.
        self.texts = []
        for reading in plan.readings:
            now = {id(s.line): s.line for s in sightings if s.line and s.first <= reading <= s.last}
            self.texts += join_lines(list(now.values()))
        self.texts += [(line.text, [(0, line)]) for line in self.lines.values()]

    def _box(self, line, start: int, end: int, box, is_name: bool):
        x0, y0, x1, y1 = box
        tall = y1 - y0
        box = x0 - tall // 10, y0, x1 + tall // 10, y1
        if not is_name or id(line) not in self.reach:
            return box
        # Unread letters right beside a name belong to it, also when the reader kept half of a first name.
        from_x, to_x = self.reach[id(line)]
        words = line.text.split()
        first = 0 if line.box[0] - from_x < tall // 3 else len(words[0]) + 1
        last = len(line.text) - (0 if to_x - line.box[2] < tall // 3 else len(words[-1]) + 1)
        return min(box[0], from_x) if start <= first else box[0], y0, max(box[2], to_x) if end >= last else box[2], y1

    def cover(self, span, places, label: str) -> None:
        for offset, line in places:
            start, end = max(0, span.start - offset), min(len(line.text), span.end - offset)
            if start < end:
                for box in ocr.boxes_for(line, start, end):
                    self.boxes[id(line)][self._box(line, start, end, box, span.kind in NAME_KINDS)] = label


def _text(plan: _Plan, sightings, finder: Finder, settings: Settings, report: Report) -> None:
    lines = _Lines(plan, sightings)
    finder.learn(Block(text) for text in dict.fromkeys(text for text, _ in lines.texts))
    counted, left = set(), {}
    for text, places in lines.texts:
        for span in finder.spans(text):
            if (span.kind, span.label) not in counted:
                counted.add((span.kind, span.label))
                report.replaced[span.kind] += 1
            lines.cover(span, places, finder.replacement(span) if settings.text == "label" else "")
        if settings.hide_details and finder.numbers_left(text):
            left[text] = finder.numbers_left(text)
        if finder.maybe_names(text):
            report.add(report.to_review, "Words on the screen could be names nobody recognized. The review folder lists them.")
    if left:
        report.add(report.to_review, f"{sum(left.values())} numbers were left on the screen. Check that none points to a person or a deal.")
    _place_text(plan, sightings, _typed(sightings, lines.boxes))
    _place_logos(plan, sightings, settings, report)


def _typed(sightings, boxes: dict[int, dict]) -> dict[int, dict]:
    """While a name is typed, its first letters stand there alone. What goes from a line goes from the same line with fewer letters."""
    before = {id(s.line): id(s.grew_from.line) for s in sightings if s.line and s.grew_from is not None}
    families: dict[int, dict] = defaultdict(dict)
    out = {}
    for key in {id(s.line): None for s in sightings if s.line}:
        first, seen = key, {key}
        while before.get(first) is not None and before[first] not in seen:
            first = before[first]
            seen.add(first)
        out[key] = families[first]
        for box, label in boxes.get(key, {}).items():
            families[first].setdefault(box, label)
    return out


def _place_text(plan: _Plan, sightings, boxes: dict[int, dict]) -> None:
    for sighting in sightings:
        for box, label in boxes.get(id(sighting.line), {}).items() if sighting.line else ():
            for frame in plan.frames(sighting):
                plan.text[frame].append((sighting.place(frame, box), label))


def _place_logos(plan: _Plan, sightings, settings: Settings, report: Report) -> None:
    from ..screen import CODE

    seen = {s.logo for s in sightings if s.logo}
    for sighting in sightings:
        if sighting.logo:
            for frame in plan.frames(sighting):
                plan.blocks[frame].append(sighting.place(frame, sighting.box))
    if CODE in seen:
        report.pictures_covered.append("QR codes or barcodes on the screen")
    if seen - {CODE}:
        report.replaced["LOGO"] += len(seen - {CODE})
    missing = {Path(p).name for p in settings.logos} - seen
    if missing:
        report.add(report.to_review, f"{len(missing)} of the logos you showed were not found in the video. Check that they are not there in another form.")


# --- drawing --------------------------------------------------------------------------------------


def _hide_face(pixels: np.ndarray, box, how: str) -> None:
    import cv2

    from ..tracks import grown

    height, width = pixels.shape[:2]
    x0, y0, x1, y1 = grown(box, FACE_MARGIN)
    middle, half = ((x0 + x1) / 2, (y0 + y1) / 2), ((x1 - x0) / 2, (y1 - y0) / 2)
    # An ellipse through the corners of the box, so the whole box is covered.
    ax, ay = half[0] * 1.42, half[1] * 1.42
    a, b, c, d = int(max(0, middle[0] - ax)), int(max(0, middle[1] - ay)), int(min(width, middle[0] + ax + 1)), int(min(height, middle[1] + ay + 1))
    if c - a < 2 or d - b < 2:
        return
    part = pixels[b:d, a:c]
    if how == "box":
        cover = np.full_like(part, 40)
    else:
        # Five by five averages of the area: too little is left to rebuild a face from.
        few = cv2.resize(part, (5, 5), interpolation=cv2.INTER_AREA)
        cover = cv2.resize(few, (c - a, d - b), interpolation=cv2.INTER_CUBIC)
    mask = np.zeros(part.shape[:2], np.uint8)
    cv2.ellipse(mask, (int(middle[0]) - a, int(middle[1]) - b), (max(1, int(np.ceil(ax))), max(1, int(np.ceil(ay)))), 0, 0, 360, 255, -1)
    part[mask > 0] = cover[mask > 0]


def _hide_text(pixels: np.ndarray, box, label: str) -> None:
    import cv2

    height, width = pixels.shape[:2]
    x0, y0, x1, y1 = max(0, int(box[0])), max(0, int(box[1])), min(width, int(box[2])), min(height, int(box[3]))
    if x1 <= x0 or y1 <= y0:
        return
    pixels[y0:y1, x0:x1] = 0
    if not label:
        return
    (w, h), _ = cv2.getTextSize(label, cv2.FONT_HERSHEY_SIMPLEX, 1.0, 1)
    size = min((x1 - x0 - 4) / w, (y1 - y0) * 0.55 / h, height / 25 / h)
    if size * h < 6:
        return
    spot = int(x0 + (x1 - x0 - w * size) / 2), int(y0 + (y1 - y0 + h * size) / 2)
    cv2.putText(pixels[y0:y1, x0:x1], label, (spot[0] - x0, spot[1] - y0), cv2.FONT_HERSHEY_SIMPLEX, size, (255, 255, 255), 1, cv2.LINE_AA)


def _draw(pixels: np.ndarray, number: int, plan: _Plan, settings: Settings, areas) -> None:
    for box in plan.faces.get(number, ()):
        _hide_face(pixels, box, settings.faces)
    for box in plan.blocks.get(number, ()):
        _hide_text(pixels, box, "")
    drawn = set()
    for box, label in sorted(plan.text.get(number, ()), key=lambda b: b[0]):
        if (box, label) not in drawn:
            drawn.add((box, label))
            _hide_text(pixels, box, label)
    time = plan.times[number]
    for box, when in areas:
        if when is None or when[0] <= time <= when[1]:
            _hide_text(pixels, box, "")


# --- writing --------------------------------------------------------------------------------------


def _voice(source: Path, settings: Settings, report: Report) -> tuple[np.ndarray | None, float]:
    """The masked sound and when it starts, or nothing for a silent result."""
    import av

    with _open(source) as film:
        streams = list(film.streams.audio)
        if not streams:
            report.limits.append("This video had no sound")
            return None, 0.0
        if settings.voice == "mute":
            report.hidden_parts.append("The sound")
            return None, 0.0
        if not sound.available():
            raise AnonymizitError("the voice mask needs: pip install 'anonymizit[voice]'")
        to_mono = av.AudioResampler(format="flt", layout="mono", rate=sound.RATE)
        pieces, start = [], None
        for frame in film.decode(streams[0]):
            start = frame.time or 0.0 if start is None else start
            pieces += [part.to_ndarray()[0] for part in to_mono.resample(frame)]
        pieces += [part.to_ndarray()[0] for part in to_mono.resample(None)]
    if len(streams) > 1:
        report.hidden_parts.append(f"{len(streams) - 1} more sound tracks")
    heard = np.concatenate(pieces).astype(np.float64) if pieces else np.zeros(0)
    start = start or 0.0
    sound.silence(heard, sound.RATE, [(a - start, b - start) for a, b in map(times, settings.silence)])
    made = sound.Mask()(heard)
    # Again on the result, because the voice model lets a breath of sound run over.
    sound.silence(made, sound.RATE, [(a - start, b - start) for a, b in map(times, settings.silence)])
    report.replaced["VOICE"] += 1
    report.add(report.to_review, "The voice is masked, not replaced. People who know it can still recognize it, and the change can partly be undone. Use mute when that matters.")
    report.add(report.to_review, "Names that are spoken are still heard. Listen once, and silence those moments with --silence.")
    return made, start


def _write(source: Path, target: Path, plan: _Plan, settings: Settings, heard, heard_at: float, areas, rate: float, inspect) -> None:
    import av

    zero = min(plan.times[0], heard_at) if heard is not None else plan.times[0]
    clock = Fraction(1, 90000)
    width, height = plan.size[0] + plan.size[0] % 2, plan.size[1] + plan.size[1] % 2
    with av.open(str(target), "w", format="mp4", options={"movflags": "+faststart", "fflags": "+bitexact"}) as film:
        # A fixed number of threads gives the same file on every computer. Several lookahead threads do not, and mbtree reads
        # memory that nobody has filled: the film then depends on what the program did before.
        fixed = {"threads": "4", "x264-params": "lookahead-threads=1:mbtree=0"}
        picture = film.add_stream("libx264", rate=Fraction(rate).limit_denominator(1001), options={"crf": "20", "preset": "medium", **fixed})
        picture.width, picture.height, picture.pix_fmt = width, height, "yuv420p"
        picture.codec_context.time_base = clock
        voice = film.add_stream("aac", rate=sound.RATE, layout="mono") if heard is not None else None
        if voice is not None:
            voice.bit_rate = 96000
        at = 0

        def speak(until: float) -> None:
            nonlocal at
            while voice is not None and at < len(heard) and at / sound.RATE + heard_at - zero <= until:
                part = heard[at : at + 1024].astype(np.float32)
                frame = av.AudioFrame.from_ndarray(part[None], format="flt", layout="mono")
                frame.sample_rate, frame.time_base = sound.RATE, Fraction(1, sound.RATE)
                frame.pts = at + round((heard_at - zero) * sound.RATE)
                film.mux(voice.encode(frame))
                at += 1024

        for number, time, pixels in _frames(source):
            _draw(pixels, number, plan, settings, areas)
            inspect(number, pixels)
            if (width, height) != plan.size:
                pixels = np.pad(pixels, ((0, height - plan.size[1]), (0, width - plan.size[0]), (0, 0)), mode="edge")
            frame = av.VideoFrame.from_ndarray(pixels, format="bgr24")
            frame.time_base, frame.pts = clock, round((time - zero) / clock)
            film.mux(picture.encode(frame))
            speak(time - zero)
        speak(float("inf"))
        film.mux(picture.encode(None))
        if voice is not None:
            film.mux(voice.encode(None))


# --- checking -------------------------------------------------------------------------------------


def _spread(readings: list[int], most: int) -> list[int]:
    """A sample over the whole film, with its last reading in it."""
    step = max(1, -(-len(readings) // most))
    return sorted(set(readings[::-step]))


class _Inspector:
    """Looks at the covered frames with the same finders. What it still finds is covered in a second round."""

    def __init__(self, plan: _Plan, finder: Finder, rate: float, read_text: bool) -> None:
        self.plan, self.finder, self.read_text = plan, finder, read_text
        self.step = max(1, round(rate / 4))
        self.spread = self.step * 2
        self.pages = _spread(plan.readings, PAGES) if read_text else []
        self.frames_seen = self.pages_read = self.left = 0

    def __call__(self, number: int, pixels: np.ndarray) -> None:
        last = len(self.plan.times) - 1
        near = range(max(0, number - self.spread), min(last, number + self.spread) + 1)
        if number % self.step == 0 or number == last:
            self.frames_seen += 1
            for *box, score in faces.find(pixels, lowest=0.4):
                middle = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
                # A blurred face can still look like one. Only a face nothing was drawn on counts.
                if not any(b[0] <= middle[0] <= b[2] and b[1] <= middle[1] <= b[3] for b in self.plan.faces.get(number, ())):
                    self.left += 1
                    for n in near:
                        self.plan.faces[n].append(tuple(box))
        if number in self.pages:
            from PIL import Image

            self.pages_read += 1
            for line in ocr.read(Image.fromarray(pixels[:, :, ::-1])):
                if self.finder.leaks(line.text):
                    self.left += 1
                    # Nobody looked at the frames up to the pages before and after this one.
                    at = self.pages.index(number)
                    until = self.pages[at + 1] if at + 1 < len(self.pages) else last + 1
                    for n in range(self.pages[at - 1] + 1 if at else 0, until):
                        self.plan.text[n].append((line.box, ""))


def _nothing_else(target: Path) -> None:
    """The result holds a picture, a sound if there is one, and no other track or note."""
    with _open(target) as film:
        kinds = [s.type for s in film.streams]
        notes = dict(film.metadata)
        for stream in film.streams:
            notes.update(stream.metadata)
        chapters = list(film.chapters()) if callable(getattr(film, "chapters", None)) else []
    allowed = {"major_brand", "minor_version", "compatible_brands", "encoder", "language", "handler_name", "vendor_id"}
    if kinds not in (["video"], ["video", "audio"]) or set(notes) - allowed or chapters:
        raise LeakFound("the result still holds a track or a note from the source. Nothing was written.")


def _review(folder: Path, finder: Finder, review: list, plan: _Plan) -> int:
    """Pictures of spots that could be a face and were not covered."""
    import cv2

    from ..tracks import grown

    cards = []
    for number, time, box, pixels in review:
        middle = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
        if any(b[0] <= middle[0] <= b[2] and b[1] <= middle[1] <= b[3] for b in plan.faces.get(number, ())):
            continue
        x0, y0, x1, y1 = (int(max(0, v)) for v in grown(box, 0.6))
        name = f"spot-{len(cards) + 1}.png"
        folder.mkdir(parents=True, exist_ok=True)
        cv2.imencode(".png", pixels[y0:y1, x0:x1])[1].tofile(folder / name)
        place = f"{x0},{y0},{x1 - x0},{y1 - y0}@{max(0, time - 1):.1f}-{time + 1:.1f}"
        finder.spots.append((name, place))
        cards.append(f"<figure><img src={name} alt=><figcaption>{int(time // 60)}:{time % 60:04.1f}<br><code>{html.escape(place)}</code></figcaption></figure>")
    if cards:
        (folder / "possible-faces.html").write_text(
            "<!doctype html><meta charset=utf-8><title>Possible faces</title>"
            "<style>body{font:16px system-ui;margin:2rem;max-width:70rem}figure{display:inline-block;margin:1rem}img{max-width:240px;border:1px solid #ccc}</style>"
            "<h1>Possible faces</h1><p>These spots looked a little like a face and were left as they are. To cover one, run anonymizit again with "
            "<code>--cover</code> and the text under it. This page shows originals: keep it private and delete it afterwards.</p>" + "".join(cards),
            encoding="utf-8",
        )
    return len(cards)


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    from .image import ocr_on

    try:
        import av  # noqa: F401
    except ImportError as error:
        raise AnonymizitError(NEEDS) from error
    if not faces.available():
        raise AnonymizitError(NEEDS)
    spoken = [times(t) for t in settings.silence]
    review: list = []
    plan, rate = _look(source, settings, finder, report, review)
    areas = [area(a, *plan.size) for a in settings.cover]
    heard, heard_at = _voice(source, settings, report)
    for attempt in range(3):
        inspector = _Inspector(plan, finder, rate, ocr_on(settings))
        _write(source, target, plan, settings, heard, heard_at, areas, rate, inspector)
        if not inspector.left:
            break
    else:
        raise LeakFound("a face or a name can still be seen after three rounds. Nothing was written. Cover that part with --cover.")
    _nothing_else(target)
    report.hidden_parts.append("Location, camera, date, title, chapters, subtitles, cover picture and every other track or metadata field")
    if areas:
        report.pictures_covered.append(f"{len(areas)} areas you asked to cover")
    if spoken and heard is not None:
        report.hidden_parts.append(f"{len(spoken)} moments of sound you asked to silence")
    report.add(report.to_review, "Watch the result once. A face seen from behind, very small or very dark can be missed, and so can a name on screen for a blink.")
    report.add(report.to_review, "Logos are only covered when you show them with --logo, or when their text is a known name.")
    if settings.review_folder:
        spots = _review(settings.review_folder, finder, review, plan)
        if spots:
            report.add(report.to_review, f"{spots} spots looked a little like a face and were left. possible-faces.html in the review folder shows them.")
    report.checked.append(f"{inspector.frames_seen} covered frames were searched again for faces")
    if inspector.pages_read:
        report.checked.append(f"{inspector.pages_read} covered frames, spread over the film, were read again and searched for what was found")
    report.checked.append("The result holds no other track and no metadata from the source")
