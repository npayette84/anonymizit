"""Invented films for the video tests, with the place of every face, name and logo in every frame.

Nobody in them is real: the heads are drawn by heads.py and the names are made up.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from fractions import Fraction
from pathlib import Path

import cv2
import heads
import numpy as np
from PIL import Image, ImageDraw, ImageFont

RATE = 25
FIRST = "Odile Karim Sanna Tobias Renaud Ingrid Mateo Priya Lucie Anders Farah Gaspard Noor Elise Viktor Maude".split()
LAST = "Vasseur Benali Lindqvist Okafor Thibodeau Marchetti Haugen Dhillon Castonguay Petrov Laframboise Nakagawa Brisebois Quintero".split()
FIRMS = ["Norvane Logistics Inc.", "Peltram Group", "Quorvia Foods Ltd.", "Solmarque inc.", "Tarvik Rail Corp.", "Yelbrook Partners LLP"]


@dataclass
class Film:
    path: Path
    size: tuple[int, int]
    faces: dict[int, list] = field(default_factory=dict)  # frame: boxes of the visible features
    text: dict[int, list] = field(default_factory=dict)  # frame: (box, value)
    logos: dict[int, list] = field(default_factory=dict)
    known: list[str] = field(default_factory=list)
    logo: Path | None = None
    plain: list[str] = field(default_factory=list)


def font(size: int, bold: bool = False):
    try:
        return ImageFont.truetype(f"DejaVuSans{'-Bold' if bold else ''}.ttf", size)
    except OSError:
        return ImageFont.load_default(size)


def sound(seconds: float, rate: int = 48000, pitch: float = 120.0) -> np.ndarray:
    """Something with the build of a voice: a buzz through three moving resonances, in syllables."""
    t = np.arange(int(seconds * rate)) / rate
    f0 = pitch * (1 + 0.12 * np.sin(2 * np.pi * 0.7 * t))
    phase = 2 * np.pi * np.cumsum(f0) / rate
    out = np.zeros_like(t)
    for k in range(1, 30):
        freq = k * f0
        gain = 0.8 / k + sum(a * np.exp(-(((freq - c) / w) ** 2)) for a, c, w in ((1, 600 + 150 * np.sin(2 * np.pi * 1.3 * t), 120), (0.6, 1400 + 400 * np.sin(2 * np.pi * 0.9 * t), 160), (0.3, 2600, 250)))
        out += gain * np.sin(k * phase)
    beat = np.clip(np.sin(2 * np.pi * 2.2 * t) * 1.6 + 0.5, 0, 1)
    out *= beat
    return (0.4 * out / np.abs(out).max()).astype(np.float32)


def write(path: Path, frames, size, seconds: float, *, voice=True, stamps=None, rotate=0, notes=True, crf="26") -> None:
    import av

    with av.open(str(path), "w") as film:
        if notes:
            film.metadata.update({"title": "Norvane kickoff", "artist": "Odile Vasseur", "comment": "secret", "location": "+45.5017-073.5673/"})
        web = path.suffix == ".webm"
        picture = film.add_stream("libvpx-vp9" if web else "libx264", rate=RATE, options={"crf": crf, "deadline": "realtime"} if web else {"crf": crf, "preset": "veryfast"})
        picture.width, picture.height, picture.pix_fmt = size[0], size[1], "yuv420p"
        picture.codec_context.time_base = Fraction(1, 1000)
        track = film.add_stream("libopus" if web else "aac", rate=48000, layout="mono") if voice else None
        for n, pixels in enumerate(frames):
            frame = av.VideoFrame.from_ndarray(pixels, format="bgr24")
            frame.time_base = Fraction(1, 1000)
            frame.pts = round(1000 * (stamps[n] if stamps else n / RATE))
            film.mux(picture.encode(frame))
        film.mux(picture.encode(None))
        if track:
            data = sound(seconds)
            for at in range(0, len(data), 1024):
                frame = av.AudioFrame.from_ndarray(data[None, at : at + 1024], format="flt", layout="mono")
                frame.sample_rate, frame.pts, frame.time_base = 48000, at, Fraction(1, 48000)
                film.mux(track.encode(frame))
            film.mux(track.encode(None))


def _room(rng, w, h) -> np.ndarray:
    a, b = rng.uniform(60, 200, 3), rng.uniform(40, 170, 3)
    ramp = np.linspace(0, 1, h)[:, None, None]
    room = np.broadcast_to(a * (1 - ramp) + b * ramp, (h, w, 3)).copy()
    for _ in range(12):
        x, y = rng.integers(0, w), rng.integers(0, h)
        cv2.rectangle(room, (int(x), int(y)), (int(x + rng.integers(40, w // 3)), int(y + rng.integers(30, h // 2))), tuple(float(c) for c in rng.uniform(30, 225, 3)), -1)
    return cv2.GaussianBlur(room, (0, 0), 2)


def _add_text(film: Film, n: int, draw, x: int, y: int, text: str, face, fill, value: str | None = None) -> None:
    draw.text((x, y), text, font=face, fill=fill)
    if value:
        at = text.index(value)
        x0 = x + draw.textlength(text[:at], font=face)
        box = draw.textbbox((x0, y), value, font=face)
        film.text.setdefault(n, []).append((box, value))


def walk(folder: Path, seed: int, seconds: float = 6, size=(1280, 720)) -> Film:
    """People who walk, turn away, pass behind a post and come back. Two shots."""
    rng = np.random.default_rng(seed)
    film = Film(folder / f"walk-{seed}.mp4", size)
    w, h = size
    total = int(seconds * RATE)
    shots = []
    for s in range(2):
        people = [
            dict(seed=int(rng.integers(1000)), size=rng.uniform(60, 330), y=rng.uniform(0.3, 0.65) * h, x=rng.uniform(0.1, 0.9) * w,
                 speed=rng.uniform(-9, 9), turn=rng.uniform(-3, 3), yaw=rng.uniform(-50, 50), nod=rng.uniform(0, 14), tilt=rng.uniform(-15, 15), phase=rng.uniform(0, 6))
            for _ in range(rng.integers(1, 4))
        ]
        shots.append((_room(rng, w, h), people, int(rng.integers(w // 4, 3 * w // 4)), rng.uniform(0.35, 1.0)))

    def frames():
        for n in range(total):
            room, people, post, light = shots[0 if n < total // 2 else 1]
            k = n if n < total // 2 else n - total // 2
            pixels = np.clip(room + rng.normal(0, 3, (h, w, 1)), 0, 255).astype(np.uint8)
            for p in sorted(people, key=lambda p: p["size"]):
                x = p["x"] + p["speed"] * k
                if x < -100 or x > w + 100:
                    continue
                yaw = (p["yaw"] + p["turn"] * k + 180) % 360 - 180
                box = heads.paste(pixels, p["seed"], x, p["y"] + 6 * np.sin(k / 4 + p["phase"]), p["size"], yaw, p["nod"] * np.sin(k / 9 + p["phase"]), p["tilt"] * np.sin(k / 15))
                others = film.faces.setdefault(n, [])
                # Somebody in front hides whoever is behind.
                bodies = (x - p["size"] * 0.3, p["y"] - p["size"] * 0.4, x + p["size"] * 0.3, p["y"] + p["size"] * 0.5)
                others[:] = [o for o in others if not (bodies[0] < (o[0] + o[2]) / 2 < bodies[2] and bodies[1] < (o[1] + o[3]) / 2 < bodies[3])]
                if box and box[2] - box[0] > 8:
                    others.append(box)
            cv2.rectangle(pixels, (post, 0), (post + 60, h), (70, 80, 90), -1)
            film.faces[n] = [b for b in film.faces.get(n, []) if not (b[0] < post + 60 and b[2] > post and min(b[2], post + 60) - max(b[0], post) > (b[2] - b[0]) * 0.5)]
            yield (pixels * light).astype(np.uint8)

    write(film.path, frames(), size, seconds)
    return film


def call(folder: Path, seed: int, seconds: float = 6, size=(1280, 720)) -> Film:
    """A video call: four people in tiles, each with a name under the picture, and a company in the title."""
    rng = np.random.default_rng(seed)
    film = Film(folder / f"call-{seed}.mp4", size)
    w, h = size
    firm = str(rng.choice(FIRMS))
    people = []
    for i in range(4):
        name = f"{rng.choice(FIRST)} {rng.choice(LAST)}"
        people.append(dict(seed=int(rng.integers(1000)), name=name, phase=rng.uniform(0, 6), look=rng.uniform(10, 65), size=rng.uniform(150, 270), room=_room(rng, 600, 300)))
    film.known = [firm]
    small, big = font(17), font(22, True)

    def frames():
        for n in range(int(seconds * RATE)):
            pixels = np.full((h, w, 3), 28, np.uint8)
            for i, p in enumerate(people):
                x0, y0 = 30 + (i % 2) * 620, 60 + (i // 2) * 325
                tile = np.clip(p["room"] + rng.normal(0, 2, (300, 600, 1)), 0, 255).astype(np.uint8)
                box = heads.paste(tile, p["seed"], 300 + 25 * np.sin(n / 30 + p["phase"]), 150 + 5 * np.sin(n / 7), p["size"], p["look"] * np.sin(n / 22 + p["phase"]), 10 * np.sin(n / 13 + p["phase"]), 0)
                pixels[y0 : y0 + 300, x0 : x0 + 600] = tile
                if box:
                    film.faces.setdefault(n, []).append((box[0] + x0, box[1] + y0, box[2] + x0, box[3] + y0))
            image = Image.fromarray(pixels)
            draw = ImageDraw.Draw(image)
            _add_text(film, n, draw, 30, 18, f"Weekly planning with {firm}", big, "white", firm)
            for i, p in enumerate(people):
                x0, y0 = 30 + (i % 2) * 620, 60 + (i // 2) * 325
                draw.rectangle((x0, y0 + 272, x0 + 14 + draw.textlength(p["name"], font=small), y0 + 300), fill=(20, 20, 20))
                _add_text(film, n, draw, x0 + 7, y0 + 275, p["name"], small, "white", p["name"])
            yield np.asarray(image)

    write(film.path, frames(), size, seconds)
    return film


def make_logo(folder: Path, seed: int) -> Path:
    rng = np.random.default_rng(seed + 77)
    image = Image.new("RGBA", (300, 200), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    a, b = (tuple(int(v) for v in rng.integers(20, 200, 3)) + (255,) for _ in range(2))
    draw.ellipse((60, 10, 240, 190), fill=a)
    draw.polygon([(int(150 + r * np.cos(t)), int(100 + r * np.sin(t))) for t, r in zip(np.linspace(0, 2 * np.pi, 9)[:-1], rng.integers(25, 85, 8))], fill=b)
    draw.rectangle((140, 20, 160, 60), fill=(255, 255, 255, 255))
    path = folder / f"logo-{seed}.png"
    image.save(path)
    return path


def desk(folder: Path, seed: int, seconds: float = 6, size=(1280, 720)) -> Film:
    """A screen recording: a list that scrolls, a form somebody types in, a message that flashes, a logo and a camera bubble."""
    rng = np.random.default_rng(seed)
    film = Film(folder / f"desk-{seed}.mp4", size)
    w, h = size
    firm = str(rng.choice(FIRMS))
    film.logo = make_logo(folder, seed)
    logo = Image.open(film.logo).resize((90, 60))
    film.known = [firm]
    rows = [(f"{rng.choice(FIRST)} {rng.choice(LAST)}", f"${int(rng.integers(10, 900)) * 1000 + int(rng.integers(1000)):,}") for _ in range(40)]
    typed = f"{rng.choice(FIRST)} {rng.choice(LAST)}"
    guest = f"{rng.choice(FIRST)} {rng.choice(LAST)}"
    person = int(rng.integers(1000))
    face, bold, tiny = font(18), font(20, True), font(15)
    speed = int(rng.integers(4, 15))
    total = int(seconds * RATE)
    film.plain = ["Open requests", "Requested by"]

    def frames():
        for n in range(total):
            image = Image.new("RGB", size, (246, 247, 249))
            draw = ImageDraw.Draw(image)
            # The list scrolls for a while, then stands still.
            moving = min(max(0, n - 25), 60) + min(max(0, n - 130), 20)
            offset = moving * speed
            for i, (name, amount) in enumerate(rows):
                y = 150 + i * 38 - offset
                if 110 < y < h - 30:
                    draw.line((40, y + 30, 760, y + 30), fill=(220, 222, 226))
                    _add_text(film, n, draw, 50, y, f"Requested by {name}", face, (30, 30, 30), name)
                    _add_text(film, n, draw, 560, y, amount, face, (30, 30, 30), amount)
            draw.rectangle((0, 0, w, 108), fill=(255, 255, 255))
            draw.text((50, 70), "Open requests", font=bold, fill=(30, 30, 30))
            _add_text(film, n, draw, 170, 26, f"{firm} purchasing", bold, (30, 30, 30), firm)
            # What scrolled under the top bar cannot be seen.
            film.text[n] = [(b, v) for b, v in film.text.get(n, []) if v == firm or b[1] > 112]
            image.paste(logo, (50, 8), logo)
            film.logos.setdefault(n, []).append((72, 11, 122, 65))
            draw.rectangle((800, 150, 1240, 330), fill="white", outline=(200, 200, 205))
            draw.text((815, 165), "Approver", font=tiny, fill=(90, 90, 90))
            letters = min(len(typed), max(0, n - 60) // 3)
            draw.rectangle((815, 190, 1220, 226), outline=(120, 140, 220))
            if letters:
                draw.text((822, 197), typed[:letters], font=face, fill=(20, 20, 20))
                if letters == len(typed):
                    _add_text(film, n, draw, 822, 197, typed, face, (20, 20, 20), typed)
            if n % 25 < 12:
                x = 823 + draw.textlength(typed[:letters], font=face)
                draw.line((x, 196, x, 219), fill=(20, 20, 20))
            if 150 <= n < 155:  # a fifth of a second
                draw.rectangle((820, 380, 1230, 440), fill=(40, 44, 60))
                _add_text(film, n, draw, 835, 398, f"{guest} joined", face, "white", guest)
            pixels = np.asarray(image).copy()
            bubble = np.full((180, 180, 3), (120, 110, 90), np.uint8)
            box = heads.paste(bubble, person, 90, 92, 170, 35 * np.sin(n / 25), 6 * np.sin(n / 11), 0)
            pixels[520:700, 1080:1260] = bubble
            if box:
                film.faces.setdefault(n, []).append((box[0] + 1080, box[1] + 520, box[2] + 1080, box[3] + 520))
            cv2.fillPoly(pixels, [np.array([(600 + n, 300), (612 + n, 312), (600 + n, 317)])], (0, 0, 0))
            yield pixels

    write(film.path, frames(), size, seconds)
    return film


MAKERS = {"walk": walk, "call": call, "desk": desk}
