"""PDF files. Text is taken out of the page, not hidden under a box.

pdf_read finds out which instruction draws each letter, pdf_text writes the page again without some of them,
pdf_fonts builds the fonts again without theirs, and the page is read once more to prove that the rest is still there.
A page that cannot be written again safely becomes a picture with the findings burned in.
"""

from __future__ import annotations

import copy
import io
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from functools import cached_property
from pathlib import Path

import numpy as np
import pikepdf
import pypdfium2 as pdfium
from PIL import Image

from .. import codes as barcodes
from .. import ocr
from ..errors import Unsupported
from ..finders import Block, Finder
from ..pictures import ReviewSheet, picture_id
from ..report import Report
from ..settings import Settings
from . import image as pictures
from . import pdf_fonts
from .pdf_hidden import check, clean_font_names, clean_outline, leaking_pages, open_pdf, outline_titles, strip_hidden, text_in_patterns
from .pdf_read import PageRead, read_pages
from .pdf_text import Box, PagePlan, forms_of, inverse, lines_in_pairs, plan_gaps, same_except, share_forms, used_letters, write_pages

MARGIN = 0.15
TILE = 8  # about one letter, where two pages are compared
DPI = 200


# --- pictures ------------------------------------------------------------------------------------


@dataclass
class Picture:
    stream: object
    pages: set[int] = field(default_factory=set)
    edge: bool = False


def find_pictures(pdf: pikepdf.Pdf, reads: list[PageRead]) -> dict[tuple, Picture]:
    found: dict[tuple, Picture] = {}
    for number, page in enumerate(pdf.pages):
        height = reads[number].layout.height or 1
        places = defaultdict(list)
        for item in reads[number].images:
            places[item.name].append(item)
        for path, thing in forms_of(page):
            if thing.get("/Subtype") != "/Image":
                continue
            picture = found.setdefault(thing.objgen, Picture(thing))
            picture.pages.add(number)
            for item in places.get(path[-1], []):
                if item.y0 > height * (1 - MARGIN) or item.y1 < height * MARGIN:
                    picture.edge = True
    masks = set()
    for thing in pdf.objects:
        if isinstance(thing, pikepdf.Stream) and thing.get("/Subtype") == "/Image":
            for key in ("/SMask", "/Mask"):
                if isinstance(thing.get(key), pikepdf.Stream):
                    masks.add(thing[key].objgen)
    for thing in pdf.objects:
        # Pictures inside patterns and other places a page list does not show.
        if isinstance(thing, pikepdf.Stream) and thing.get("/Subtype") == "/Image" and thing.objgen not in masks:
            found.setdefault(thing.objgen, Picture(thing))
    return found


def _fill(stream, data: bytes, width: int, height: int, space: str, compressed: str | None = None) -> None:
    for key in list(stream.keys()):
        if key not in {"/Type", "/Subtype", "/Length"}:
            del stream[key]
    if compressed:
        stream.write(data, filter=pikepdf.Name(compressed))
    else:
        stream.write(data)
    stream.Width, stream.Height, stream.BitsPerComponent = width, height, 8
    stream.ColorSpace = pikepdf.Name(space)


def _shown(stream) -> Image.Image | None:
    try:
        return pikepdf.PdfImage(stream).as_pil_image()
    except Exception:  # pikepdf raises many kinds for unusual pictures, and all mean "cannot be kept"
        return None


def _keep(stream, shown: Image.Image, finder: Finder, settings: Settings, report: Report) -> None:
    """A picture somebody chose to keep: metadata gone, text in it cleaned."""
    clean = pictures.pixels_only(shown).convert("RGB")
    if pictures.ocr_on(settings):
        boxes, _, _ = pictures.find_boxes(clean, finder, settings, report)
        pictures.cover_all(clean, boxes, report, "a picture somebody chose to keep")
        pictures.check(clean, finder, "a picture")
    out = io.BytesIO()
    clean.save(out, "JPEG", quality=92)
    mask = stream.get("/SMask")
    _fill(stream, out.getvalue(), clean.width, clean.height, "/DeviceRGB", "/DCTDecode")
    if mask is not None:
        stream.SMask = mask


def _why_covered(picture: Picture) -> str:
    if picture.edge:
        return "in the top or bottom margin"
    return "the same picture is on more than one page" if len(picture.pages) > 1 else "nobody reviewed it"


def clean_pictures(pdf: pikepdf.Pdf, reads: list[PageRead], as_picture: set[int], finder: Finder, settings: Settings, report: Report) -> None:
    sheet = ReviewSheet(settings, finder.pictures)
    here = [p for p in find_pictures(pdf, reads).values() if not (p.pages and p.pages <= as_picture)]  # the others are redrawn with their page
    for number, picture in enumerate(here, 1):
        shown = _shown(picture.stream)
        data = io.BytesIO()
        if shown is not None:
            shown.convert("RGB").save(data, "PNG")
            if picture_id(data.getvalue()) in settings.keep_pictures:
                _keep(picture.stream, shown, finder, settings, report)
                report.pictures_kept.append(f"picture {number}: kept on request, its own metadata removed")
                continue
        why = _why_covered(picture)
        if shown is not None:
            sheet.add(data.getvalue(), why)
        report.cover_picture(f"picture {number}", why)
        _fill(picture.stream, b"\xd9", 1, 1, "/DeviceGray")
    sheet.save()


# --- boxes ------------------------------------------------------------------------------------------------


def draw_boxes(pdf: pikepdf.Pdf, number: int, boxes: list[Box]) -> None:
    page = pdf.pages[number]
    lines = []
    for box in boxes:
        (ax, ay, bx, by), label = box.corners, box.label
        # Draw in the direction the text was read in, so that turned pages get level labels too.
        lines.append("q " + " ".join(f"{v:.5f}" for v in inverse(box.matrix)) + " cm")
        lines.append(f"0 g {ax:.2f} {ay:.2f} {bx - ax:.2f} {by - ay:.2f} re f")
        size = min((by - ay) * 0.7, (bx - ax - 2) / (0.7 * max(1, len(label))))
        if label and size >= 3.5:
            lines.append(f"BT 1 g /AnonymizitLabel {size:.2f} Tf {ax + 1:.2f} {ay + (by - ay - size * 0.7) / 2:.2f} Td ({label}) Tj ET")
        lines.append("Q")
    if "/Resources" not in page:
        page.Resources = pikepdf.Dictionary()
    page.contents_add(b"q\n", prepend=True)
    page.contents_add(("\nQ\n" + "\n".join(lines)).encode("ascii"))
    fonts = page.Resources.get("/Font")
    # The font list can be shared by every page, so this page gets its own copy.
    mine = pikepdf.Dictionary(dict(fonts.items()) if fonts is not None else {})
    mine["/AnonymizitLabel"] = pikepdf.Dictionary(Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1, BaseFont=pikepdf.Name("/Helvetica-Bold"))
    resources = pikepdf.Dictionary(dict(page.Resources.items()))
    resources.Font = mine
    page.Resources = resources


# --- pages that become a picture ----------------------------------------------------------------------


@dataclass
class ScanRead:
    picture: Image.Image
    lines: list
    groups: list


def render(data: bytes, number: int, dpi: int = DPI) -> Image.Image:
    document = pdfium.PdfDocument(data)
    try:
        return document[number].render(scale=dpi / 72, may_draw_forms=False).to_pil().convert("RGB")
    finally:
        document.close()


def picture_page(pdf: pikepdf.Pdf, number: int, picture: Image.Image) -> None:
    page = pdf.pages[number]
    out = io.BytesIO()
    picture.save(out, "JPEG", quality=88, dpi=(DPI, DPI))
    stream = pdf.make_stream(out.getvalue())
    stream.Type, stream.Subtype = pikepdf.Name.XObject, pikepdf.Name.Image
    stream.Width, stream.Height, stream.BitsPerComponent = picture.width, picture.height, 8
    stream.ColorSpace, stream.Filter = pikepdf.Name.DeviceRGB, pikepdf.Name.DCTDecode
    width, height = picture.width * 72 / DPI, picture.height * 72 / DPI
    for key in ("/CropBox", "/BleedBox", "/TrimBox", "/ArtBox", "/Rotate", "/UserUnit", "/Group"):
        if key in page:
            del page.obj[key]
    page.MediaBox = pikepdf.Array([0, 0, round(width, 2), round(height, 2)])
    page.Resources = pikepdf.Dictionary(XObject=pikepdf.Dictionary(Scan=stream))
    page.Contents = pdf.make_stream(f"q {width:.2f} 0 0 {height:.2f} 0 0 cm /Scan Do Q".encode("ascii"))


def why_picture(read: PageRead) -> str | None:
    """A reason to treat this page as a picture, or None when its text can be edited."""
    area = (read.layout.width * read.layout.height) or 1
    if sum(i.width * i.height for i in {i.bbox: i for i in read.images}.values()) > area * 0.5:  # some scanners cut a page into strips
        return "a scan or a full-page picture"
    height = read.layout.height
    edge = [c for c in read.curves if c.y0 > height * (1 - MARGIN) or c.y1 < height * MARGIN]
    if len(edge) >= 4:
        return "a drawing in the margin that can be a logo"
    if len(read.curves) > 300:
        return "a drawing with many curves, which can hold text"
    if read.chars:
        unknown = sum(c.get_text().startswith("(cid:") for c in read.chars)
        if unknown > len(read.chars) * 0.02:
            return "text whose letters cannot be read from the file"
    if any(not s.safe for s in read.shows.values()):
        return "text stored in a way that cannot be cut safely"
    return None


# --- the whole file --------------------------------------------------------------------------------------


@dataclass
class _Draft:
    """One try at the result. The report of a try that is not good enough goes with it."""

    data: bytes
    report: Report
    trouble: dict[int, str]  # pages that cannot stay text, and why
    left: Counter


class _Paper:
    """One PDF on its way through."""

    def __init__(self, source: Path, finder: Finder, settings: Settings, report: Report) -> None:
        self.finder, self.settings, self.report = finder, settings, report
        pdf = open_pdf(source)
        strip_hidden(pdf, report)
        out = io.BytesIO()
        pdf.save(out)
        self.start = out.getvalue()
        try:
            self.reads = read_pages(self.start)
        except Exception as error:  # pdfminer has no common error type for broken files
            raise Unsupported("the text of this PDF cannot be read") from error
        self.scans: dict[int, ScanRead] = {}
        self.reasons: dict[int, str] = {}
        with self._open() as pdf:
            if len(self.reads) != len(pdf.pages):
                raise Unsupported("the pages of this PDF cannot be read reliably")
            self.titles = outline_titles(pdf)
            for number, read in enumerate(self.reads):
                why = why_picture(read) or ("text inside a pattern or a mask" if text_in_patterns(pdf.pages[number]) else None)
                if why:
                    self.make_scan(number, why)

    def _open(self) -> pikepdf.Pdf:
        pdf = pikepdf.open(io.BytesIO(self.start))
        if "/ID" in pdf.trailer:
            del pdf.trailer["/ID"]  # it would stay in the result, and it says something about the original
        return pdf

    @cached_property
    def reader(self) -> bool:
        return pictures.ocr_on(self.settings)

    def make_scan(self, number: int, why: str) -> None:
        """From here on this page is a picture."""
        if not self.reader:
            raise Unsupported(f"page {number + 1} is {why}, and that needs OCR: pip install 'anonymizit[ocr]'")
        self.reasons[number] = why
        picture = render(self.start, number)
        lines = ocr.read(picture)
        self.scans[number] = ScanRead(picture, lines, pictures.join_lines(lines))

    def learn(self) -> None:
        """Read everything before replacing anything."""
        self.finder.learn(
            [Block(b.text, b.context) for r in self.reads for b in r.blocks]
            + [Block(text) for s in self.scans.values() for text, _ in s.groups]
            + [Block(title) for title in self.titles]
        )

    # --- one try ---------------------------------------------------------------------------------------

    def _plan(self, number: int, report: Report, left: Counter, maybe: Counter) -> PagePlan:
        """Which letters of a page go, and under which label."""
        plan = PagePlan()
        for block in self.reads[number].blocks:
            for span in self.finder.spans(block.text, block.context):
                report.replaced[span.kind] += 1
                label = self.finder.replacement(span) if self.settings.text == "label" else ""
                for char in block.chars[span.start : span.end]:
                    for one in [char, *char.twins] if char is not None else []:
                        plan.labels.setdefault(one.place, label)
            maybe[number] += len(self.finder.maybe_names(block.text, block.context))
            if self.settings.hide_details:
                left[number] += self.finder.numbers_left(block.text, block.context)
        for text, chars in lines_in_pairs(self.reads[number]):
            for span in self.finder.known(text):
                left_over = [char for char in chars[span.start : span.end] if char is not None and char.place not in plan.labels]
                report.replaced[span.kind] += bool(left_over)
                for char in left_over:
                    plan.labels[char.place] = self.finder.replacement(span) if self.settings.text == "label" else ""
        return plan

    def _fonts_at_risk(self, plans: dict[int, PagePlan]) -> set[int]:
        """Fonts that hold letters of something that goes."""
        fonts = {self.reads[n].shows[key].font for n, plan in plans.items() for key, _ in plan.labels}
        return {f for f in fonts | {show.font for n in self.scans for show in self.reads[n].shows.values()} if f is not None}

    def _write_text(self, pdf: pikepdf.Pdf, plans: dict[int, PagePlan], report: Report) -> dict[int, str]:
        """Take the text out and the fonts apart. Gives the pages where that did not work."""
        used = used_letters(self.reads, plans)
        codes, failed = pdf_fonts.rebuild(pdf, used)
        failed &= self._fonts_at_risk(plans)
        trouble = {}
        for number in plans:
            if failed & {show.font for show in self.reads[number].shows.values()}:
                trouble[number] = "a font that cannot be cleaned"
        if trouble and not self.reader:
            report.add(report.to_review, "Some fonts could not be built again. They can still hold letters that only a removed name used.")
            trouble = {}
        inline = write_pages(pdf, self.reads, plans, codes)
        if inline:
            report.pictures_covered.append(f"{inline} small pictures written into the pages themselves: removed")
        out = io.BytesIO()
        pdf.save(out)
        again = read_pages(out.getvalue())
        for number, plan in plans.items():
            if not same_except(self.reads[number], again[number], plan):
                trouble[number] = "text that could not be cut without disturbing the rest"
        if codes:
            for number in self._looks_different(out.getvalue(), plans):
                trouble.setdefault(number, "a font that cannot be cleaned")
        return trouble

    def _looks_different(self, data: bytes, plans: dict[int, PagePlan]) -> list[int]:
        """Compare with the same page in its old fonts. A letter that was built wrong shows here."""
        with self._open() as pdf:
            write_pages(pdf, self.reads, plans, {})
            out = io.BytesIO()
            pdf.save(out)
        return [number for number in plans if self.reads[number].chars and not _alike(render(out.getvalue(), number, 100), render(data, number, 100))]

    def _burn(self, pdf: pikepdf.Pdf, number: int, report: Report) -> int:
        """Put the page back as a picture, with its findings covered. Gives how many numbers were left."""
        page = self.scans[number]
        picture = page.picture.copy()
        boxes, left = pictures.boxes_in(page.groups, self.finder, self.settings, report)
        logos = pictures.marks_without_text(picture, page.lines) if len(page.lines) >= 3 else []
        pictures.cover_all(picture, boxes, report, f"page {number + 1}", logos)
        pictures.check(picture, self.finder, f"page {number + 1}")
        picture_page(pdf, number, picture)
        if logos:
            report.pictures_covered.append(f"page {number + 1}: {len(logos)} marks without text in the margins")
        return left

    def draft(self) -> _Draft:
        report, left, maybe = copy.deepcopy(self.report), Counter(), Counter()
        pdf = self._open()
        plans = {number: self._plan(number, report, left, maybe) for number in range(len(self.reads)) if number not in self.scans}
        share_forms(pdf, self.reads, plans)
        for number, plan in plans.items():
            plan_gaps(self.reads[number], plan)
        trouble = self._write_text(pdf, plans, report)
        if trouble:
            return _Draft(b"", report, trouble, left)
        clean_pictures(pdf, self.reads, set(self.scans), self.finder, self.settings, report)
        for number, plan in plans.items():
            if plan.boxes:
                draw_boxes(pdf, number, plan.boxes)
        for number in self.scans:
            left[number] += self._burn(pdf, number, report)
        clean_outline(pdf, self.finder)
        clean_font_names(pdf, self.finder)
        pdf.remove_unreferenced_resources()
        out = io.BytesIO()
        pdf.save(out, object_stream_mode=pikepdf.ObjectStreamMode.generate, compress_streams=True, deterministic_id=True)
        self._say(report, plans, left, maybe)
        if self.reader:
            trouble = self._still_visible(out.getvalue(), plans)
            trouble |= {n: "a value that could still be read after the text was removed" for n in leaking_pages(out.getvalue(), self.finder) if n in plans}
        else:
            self._say_codes(out.getvalue(), plans, report)
        return _Draft(out.getvalue(), report, trouble, left)

    def _say_codes(self, data: bytes, plans: dict[int, PagePlan], report: Report) -> None:
        """Without OCR no page can become a picture, so a drawn code is only pointed out."""
        if not barcodes.available():
            report.add(report.to_review, "QR codes and barcodes that are drawn with lines were not looked for. That needs pip install 'anonymizit[ocr]'.")
            return
        for number in plans:
            if barcodes.find(render(data, number)):
                report.add(report.to_review, f"Page {number + 1} seems to show a QR code or a barcode. It was not removed, because OCR is off.")

    def _still_visible(self, data: bytes, plans: dict[int, PagePlan]) -> dict[int, str]:
        """Look at the pages the way a person would. Text can be drawn without being stored as text."""
        trouble = {}
        for number in plans:
            shown = render(data, number)
            text = "\n".join(t for t, _ in pictures.join_lines(ocr.read(shown)))
            if self.finder.leaks(text):
                trouble[number] = "a value that was still visible after the text was removed"
            elif barcodes.find(shown) and barcodes.find(render(self.start, number)):  # black boxes can look like a barcode, so ask the old page too
                trouble[number] = "a QR code or a barcode"
        return trouble

    def _say(self, report: Report, plans: dict[int, PagePlan], left: Counter, maybe: Counter) -> None:
        for number, why in sorted(self.reasons.items()):
            report.add(report.limits, f"Page {number + 1} is now a picture and can no longer be searched: {why}.")
        if self.scans:
            pages = ", ".join(str(n + 1) for n in sorted(self.scans))
            report.add(report.to_review, f"Logos and faces inside scanned pages are not recognized yet, apart from marks in the margins. Look at pages {pages}.")
        drawn = [n + 1 for n in plans if self.reads[n].curves]
        if drawn:
            report.add(report.to_review, f"Drawings can be a logo or a signature: look at pages {', '.join(map(str, drawn[:20]))}.")
        if +maybe:
            places = ", ".join(f"{n} on page {p + 1}" for p, n in sorted((+maybe).items())[:12])
            report.add(report.to_review, f"Capitalized words that could be names nobody recognized: {places}. The review folder lists them.")
        spots = [f"{n} on page {p + 1}" for p, n in sorted(left.items()) if n]
        if spots:
            report.add(report.to_review, f"Numbers left as they were: {', '.join(spots[:12])}. Check that none points to a person or a deal.")
        if plans:
            report.checked.append("Every page with text was read again: what was found is gone, and the rest of the text is still there")
        if self.reader:
            report.checked.append("Every page was also read as a picture and searched for what was found")


def _alike(one: Image.Image, other: Image.Image) -> bool:
    """The same letters in the same places. Edges can differ a little, a wrong or missing letter cannot."""
    a, b = (np.asarray(image.convert("L").resize((image.width // 2, image.height // 2), Image.Resampling.BOX)).astype(int) for image in (one, other))
    if a.shape != b.shape:
        return False
    wrong = np.abs(a - b) > 90
    height, width = (side // TILE * TILE for side in wrong.shape)
    tiles = wrong[:height, :width].reshape(height // TILE, TILE, width // TILE, TILE).sum(axis=(1, 3))
    return tiles.max(initial=0) <= 3


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    paper = _Paper(source, finder, settings, report)
    while True:
        paper.learn()
        draft = paper.draft()
        if not draft.trouble:
            break
        for number, why in draft.trouble.items():
            paper.make_scan(number, why)
    vars(report).update(vars(draft.report))
    check(draft.data, finder)
    target.write_bytes(draft.data)
