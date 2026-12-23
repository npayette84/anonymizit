from __future__ import annotations

import io
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageOps

from .. import codes, ocr
from ..errors import AnonymizitError, Unsupported
from ..finders import Block, Finder
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings

COVER = (217, 217, 217)
FORMATS = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".tif": "TIFF", ".tiff": "TIFF", ".bmp": "BMP", ".webp": "WEBP"}


def ocr_on(settings: Settings) -> bool:
    if settings.ocr == "auto":
        return ocr.available()
    if settings.ocr and not ocr.available():
        raise AnonymizitError("ocr needs: pip install 'anonymizit[ocr]'")
    return bool(settings.ocr)


def pixels_only(image: Image.Image) -> Image.Image:
    """A copy with the picture and nothing else: no location, camera, date or colour profile."""
    image = ImageOps.exif_transpose(image)
    if image.mode in {"P", "LA", "PA"}:
        image = image.convert("RGBA")
    elif image.mode not in {"RGB", "RGBA", "L", "1"}:
        image = image.convert("RGB")
    clean = Image.new(image.mode, image.size)
    clean.paste(image)
    return clean


def _snap(grey, box) -> tuple[int, int, int, int]:
    """Move the sides of a box to the nearest gap between words, so no sliver of a letter stays and no neighbour is cut."""
    x0, y0, x1, y1 = max(0, box[0]), max(0, box[1]), min(grey.shape[1], box[2]), min(grey.shape[0], box[3])
    tall = y1 - y0
    reach, gap = int(tall * 0.6), max(3, int(tall * 0.12))
    if tall < 8 or x1 - x0 < 4:
        return x0, y0, x1, y1
    trim = tall // 5  # the lines above and below can touch the box
    left = max(0, x0 - reach * 2)
    strip = grey[y0 + trim : y1 - trim, left : x1 + reach * 2]
    blank = (np.abs(strip - int(np.median(strip))) < 60).all(axis=0)

    def nearest(x: int) -> int:
        best = None
        start = None
        for i, empty in enumerate([*blank, False]):
            if empty and start is None:
                start = i
            elif not empty and start is not None:
                if i - start >= gap:
                    # The closest point of this gap, a pixel or two away from the letters.
                    spot = min(max(x - left, start + 1), i - 2)
                    if best is None or abs(spot - (x - left)) < abs(best - (x - left)):
                        best = spot
                start = None
        return x if best is None or abs(best + left - x) > reach else best + left

    a, b = nearest(x0), nearest(x1)
    return (a, y0, b, y1) if b - a > (x1 - x0) * 0.6 else (x0, y0, x1, y1)


def cover(image: Image.Image, boxes, fill=(0, 0, 0)) -> None:
    if fill == (0, 0, 0) and boxes:
        grey = np.asarray(image.convert("L")).astype(int)
        boxes = [_snap(grey, box) for box in boxes]
    draw = ImageDraw.Draw(image)
    for x0, y0, x1, y1 in boxes:
        colour = fill if image.mode in {"RGB", "RGBA"} else (0 if fill == (0, 0, 0) else 1 if image.mode == "1" else 217)
        draw.rectangle((max(0, x0), max(0, y0), min(image.width, x1) - 1, min(image.height, y1) - 1), fill=colour)


def join_lines(lines: list[ocr.Line]) -> list[tuple[str, list[tuple[int, ocr.Line]]]]:
    """Lines that read on from one another, so a name cut by a line break is still found."""
    groups: list[list[ocr.Line]] = []
    for line in sorted(lines, key=lambda r: (r.box[1], r.box[0])):
        height = line.box[3] - line.box[1]
        for group in groups:
            last = group[-1]
            gap = line.box[1] - last.box[3]
            if -height * 0.3 <= gap <= height * 0.9 and abs(line.box[0] - last.box[0]) < height * 1.5:
                group.append(line)
                break
        else:
            groups.append([line])
    out = []
    for group in groups:
        text, places = "", []
        for line in group:
            if text:
                text += " "
            places.append((len(text), line))
            text += line.text
        out.append((text, places))
    return out


def boxes_in(groups, finder: Finder, settings: Settings, report: Report) -> tuple[list, int]:
    """What to cover in a picture that was already read."""
    boxes, left = [], 0
    for text, places in groups:
        for span in finder.spans(text):
            report.replaced[span.kind] += 1
            for offset, line in places:
                start, end = span.start - offset, span.end - offset
                if start < len(line.text) and end > 0:
                    boxes += ocr.boxes_for(line, max(0, start), min(len(line.text), end))
        left += finder.numbers_left(text) if settings.hide_details else 0
        maybe = finder.maybe_names(text)
        if maybe:
            report.add(report.to_review, "Words in a picture could be names nobody recognized. The review folder lists them.")
    return boxes, left


def find_boxes(image: Image.Image, finder: Finder, settings: Settings, report: Report) -> tuple[list, list[ocr.Line], int]:
    lines = ocr.read(image)
    groups = join_lines(lines)
    finder.learn(Block(text) for text, _ in groups)
    boxes, left = boxes_in(groups, finder, settings, report)
    return boxes, lines, left


def cover_all(image: Image.Image, boxes: list, report: Report, where: str, logos: list | None = None) -> None:
    """Cover the text that goes, marks without text, and every QR code and barcode, whatever it says."""
    squares = codes.find(image)  # first, because a row of black boxes looks like a barcode
    cover(image, boxes)
    cover(image, [*(logos or []), *squares], COVER)
    if squares:
        report.pictures_covered.append(f"{where}: {len(squares)} QR codes or barcodes")


def check(image: Image.Image, finder: Finder, where: str) -> None:
    text = "\n".join(text for text, _ in join_lines(ocr.read(image)))
    stop_on_leaks(finder.leaks(text), where)


def _grow(ink, box, step: int, limit: int = 40):
    """Widen a box until its edges cross no ink, so half a logo does not stay."""
    x0, y0, x1, y1 = (max(0, box[0]), max(0, box[1]), min(ink.shape[1], box[2]), min(ink.shape[0], box[3]))
    for _ in range(limit):
        old = (x0, y0, x1, y1)
        if x0 > 0 and ink[y0:y1, x0 : x0 + 2].any():
            x0 = max(0, x0 - step)
        if x1 < ink.shape[1] and ink[y0:y1, x1 - 2 : x1].any():
            x1 = min(ink.shape[1], x1 + step)
        if y0 > 0 and ink[y0 : y0 + 2, x0:x1].any():
            y0 = max(0, y0 - step)
        if y1 < ink.shape[0] and ink[y1 - 2 : y1, x0:x1].any():
            y1 = min(ink.shape[0], y1 + step)
        if old == (x0, y0, x1, y1):
            break
    return x0, y0, x1, y1


def marks_without_text(image: Image.Image, lines: list[ocr.Line], band: float = 0.15) -> list[tuple[int, int, int, int]]:
    """Drawings in the top and bottom margin of a scanned page. That is where letterhead logos sit."""
    grey = np.asarray(image.convert("L")).astype(int)
    height, width = grey.shape
    paper = int(np.median(grey))
    ink = np.abs(grey - paper) > 60
    whole = ink.copy()
    for line in lines:
        # A logo is often misread as a letter or two.
        if line.score < 0.8 or len(line.text.strip()) < 3:
            continue
        x0, y0, x1, y1 = line.box
        ink[max(0, y0 - 4) : y1 + 4, max(0, x0 - 4) : x1 + 4] = False
    size = max(8, width // 100)
    rows, cols = height // size, width // size
    if not rows or not cols:
        return []
    grid = ink[: rows * size, : cols * size].reshape(rows, size, cols, size).mean(axis=(1, 3)) > 0.03
    top, bottom = int(rows * band), int(rows * (1 - band))
    grid[top:bottom] = False
    seen = np.zeros_like(grid)
    boxes = []
    for r, c in zip(*np.nonzero(grid)):
        if seen[r, c]:
            continue
        stack, cells = [(r, c)], []
        seen[r, c] = True
        while stack:
            y, x = stack.pop()
            cells.append((y, x))
            for dy in (-2, -1, 0, 1, 2):
                for dx in (-2, -1, 0, 1, 2):
                    ny, nx = y + dy, x + dx
                    if 0 <= ny < rows and 0 <= nx < cols and grid[ny, nx] and not seen[ny, nx]:
                        seen[ny, nx] = True
                        stack.append((ny, nx))
        ys, xs = [y for y, _ in cells], [x for _, x in cells]
        tall, wide = max(ys) - min(ys) + 1, max(xs) - min(xs) + 1
        # A thin rule across the page is not a logo.
        if len(cells) >= 4 and tall >= 2 and wide >= 2:
            boxes.append(_grow(whole, ((min(xs) - 1) * size, (min(ys) - 1) * size, (max(xs) + 2) * size, (max(ys) + 2) * size), size))
    return boxes


def clean_picture(data: bytes, finder: Finder, settings: Settings, report: Report) -> bytes | None:
    """A picture somebody chose to keep: metadata gone, text in it cleaned. None when it cannot be read."""
    try:
        with Image.open(io.BytesIO(data)) as opened:
            if opened.format not in {"PNG", "JPEG"} or getattr(opened, "n_frames", 1) > 1:
                return None
            kind = opened.format
            image = pixels_only(opened)
    except (OSError, ValueError, Image.DecompressionBombError):
        return None
    if ocr_on(settings):
        boxes, _, _ = find_boxes(image, finder, settings, report)
        cover_all(image, boxes, report, "a picture somebody chose to keep")
        check(image, finder, "a picture")
    out = io.BytesIO()
    image.convert("RGB").save(out, "JPEG", quality=92) if kind == "JPEG" else image.save(out, kind)
    return out.getvalue()


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    if not ocr_on(settings):
        raise Unsupported("a picture needs OCR to be anonymized: pip install 'anonymizit[ocr]'")
    try:
        with Image.open(source) as opened:
            frames = []
            for number in range(getattr(opened, "n_frames", 1)):
                opened.seek(number)
                frames.append(pixels_only(opened))
    except (OSError, ValueError) as error:
        raise Unsupported("this picture cannot be opened. It may be damaged") from error
    if len(frames) > 1 and target.suffix.lower() not in {".tif", ".tiff"}:
        raise Unsupported("moving pictures cannot be anonymized yet")
    left = marks = 0
    for frame in frames:
        boxes, lines, more = find_boxes(frame, finder, settings, report)
        logos = marks_without_text(frame, lines) if len(lines) >= 5 else []
        cover_all(frame, boxes, report, "the picture", logos)
        check(frame, finder, "the picture")
        left, marks = left + more, marks + len(logos)
    report.hidden_parts.append("Location, camera, date and every other metadata field")
    if marks:
        report.pictures_covered.append(f"{marks} marks without text in the page margins")
    report.add(report.to_review, "Logos and faces inside a picture are not recognized yet. Look at the result before you share it.")
    if left:
        report.add(report.to_review, f"{left} numbers were left in the picture. Check that none points to a person or a deal.")
    report.checked.append("The result was read again and searched for what was found")
    kind = FORMATS[target.suffix.lower()]
    first = frames[0].convert("RGB") if kind in {"JPEG", "BMP"} else frames[0]
    if len(frames) > 1:
        first.save(target, kind, save_all=True, append_images=frames[1:])
    elif kind == "JPEG":
        first.save(target, kind, quality=92)
    else:
        first.save(target, kind)
