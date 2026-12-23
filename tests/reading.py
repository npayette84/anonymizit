"""Reads a result back with its own code, so a mistake in anonymizit's own check does not hide a miss."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import numpy as np


def grid(path: Path) -> str:
    """The cells of a workbook, one row to a line. A formula stands beside what it shows."""
    import openpyxl

    typed, shown = openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True)
    out = []
    for sheet in typed.worksheets:
        out.append(f"# {sheet.title}")
        for row in sheet.iter_rows():
            cells = []
            for cell in row:
                if cell.value is not None:
                    value = shown[sheet.title][cell.coordinate].value
                    cells.append(f"{cell.coordinate} {value if value == cell.value else f'{cell.value} -> {value}'}")
            if cells:
                out.append(" | ".join(cells))
    return "\n".join(out)


def read_all(path: Path) -> str:
    if path.suffix in {".txt", ".md"}:
        return path.read_text(encoding="utf-8")
    if path.suffix in {".docx", ".pptx", ".xlsx"}:
        out = []
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if name.endswith((".xml", ".rels")):
                    raw = z.read(name).decode("utf-8")
                    out.append(re.sub(r"<[^>]+>", "", re.sub(r"</(?:w:p|a:p)>|<(?:w:br|a:br|w:tab)[^>]*>", "\n", raw)))
                    out += re.findall(r'"([^"]*)"', raw)
        return "\n".join(out).replace("&amp;", "&").replace("&#8217;", "’")
    if path.suffix == ".pdf":
        import pypdfium2

        document = pypdfium2.PdfDocument(path)
        text = "\n".join(p.get_textpage().get_text_range() for p in document)
        if "scan" not in path.name:
            return text + str(document.get_metadata_dict())
        from anonymizit import ocr

        return "\n".join(r.text for p in document for r in ocr.read(p.render(scale=200 / 72).to_pil()))
    from PIL import Image, ImageSequence

    from anonymizit import ocr

    with Image.open(path) as image:
        exif = image.getexif()
        hidden = [*exif.values(), *(value for part in (0x8769, 0x8825) for value in exif.get_ifd(part).values())]
        return "\n".join([r.text for page in ImageSequence.Iterator(image) for r in ocr.read(page.convert("RGB"))] + [str(value) for value in hidden])


def visible(path: Path) -> str:
    if path.suffix not in {".docx", ".pptx"}:
        return read_all(path)
    with zipfile.ZipFile(path) as z:
        return "\n".join(re.sub(r"<[^>]+>", "", re.sub(r"</(?:w:p|a:p)>", "\n", z.read(n).decode("utf-8"))) for n in z.namelist() if re.search(r"(?:document|slide\d+|notesSlide\d+|header\d*|footer\d*|comments\d*)\.xml$", n))


def flat(text: str) -> str:
    return re.sub(r"\s+", " ", text.replace("\u00a0", " ").replace("’", "'")).casefold()


def frames(path: Path):
    import av

    with av.open(str(path)) as film:
        for frame in film.decode(video=0):
            yield frame.to_ndarray(format="bgr24")


def showing(before: np.ndarray, after: np.ndarray, box) -> float:
    """The part of the fine detail in a box that is still there. Flat parts tell nothing and do not count."""
    import cv2

    x0, y0, x1, y1 = (int(v) for v in box)
    a, b = (cv2.cvtColor(p[y0:y1, x0:x1], cv2.COLOR_BGR2GRAY).astype(np.float32) if y1 - y0 > 3 and x1 - x0 > 3 else None for p in (before, after))
    if a is None:
        return 0.0
    soft = max(1.0, min(a.shape) / 6)
    a, b = (p - cv2.GaussianBlur(p, (0, 0), soft) for p in (a, b))
    cell = max(5, min(a.shape) // 3)
    whole = still = 0.0
    for y in range(0, a.shape[0], cell):
        for x in range(0, a.shape[1], cell):
            p, q = a[y : y + cell, x : x + cell], b[y : y + cell, x : x + cell]
            energy = float((p * p).sum())
            whole += energy
            # As strong as before and with the same shape. A label drawn over it is strong but has another shape.
            both = float((p * q).sum())
            if energy > 4 * p.size and both > 0.5 * energy and both > 0.6 * (energy * float((q * q).sum())) ** 0.5:
                still += energy
    return still / whole if whole else 0.0
