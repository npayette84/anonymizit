"""PDF files. Text is taken out of the page, not hidden under a box.

pdfminer tells which instruction draws each character, pikepdf rewrites that instruction
without it, and the page is read again to prove that everything else stayed in place.
A page that cannot be rewritten safely becomes a picture with the findings burned in.
"""

from __future__ import annotations

import io
import math
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import pikepdf
import pypdfium2 as pdfium
from pdfminer import utils
from pdfminer.converter import PDFPageAggregator
from pdfminer.layout import LAParams, LTAnno, LTChar, LTContainer, LTCurve, LTImage, LTTextLine
from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
from pdfminer.pdfpage import PDFPage

from PIL import Image

from .. import ocr
from ..errors import Unsupported, AnonymizitError
from ..finders import Block, Finder
from ..finders.patterns import MONEY_CONTEXT
from ..pictures import ReviewSheet, picture_id
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings
from . import image as pictures

SHOW = {"Tj", "TJ", "'", '"'}
MARGIN = 0.15
DPI = 200
KEEP_ROOT = {"/Type", "/Pages", "/PageMode", "/PageLayout", "/Lang", "/Outlines", "/ViewerPreferences", "/OCProperties", "/Version"}
KEEP_PAGE = {"/Type", "/Parent", "/Contents", "/Resources", "/MediaBox", "/CropBox", "/BleedBox", "/TrimBox", "/ArtBox", "/Rotate", "/UserUnit", "/Group"}
LOOSE_KEYS = ("/Metadata", "/PieceInfo", "/LastModified", "/OPI", "/Alternates", "/ActualText", "/Alt", "/Measure", "/PtData")


# --- reading a page and remembering which instruction drew what --------------------------------


@dataclass
class Glyph:
    size: int
    advance: float


@dataclass
class ShowText:
    """One text instruction: what pdfminer decoded, so the same bytes can be cut out."""

    glyphs: list[Glyph] = field(default_factory=list)
    safe: bool = True


class _Device(PDFPageAggregator):
    def __init__(self, manager) -> None:
        super().__init__(manager, laparams=LAParams(all_texts=True))
        self.op: tuple | None = None
        self.shows: dict[tuple, ShowText] = {}
        self.at = 0
        self.page_matrix = None

    def begin_page(self, page, ctm):
        self.page_matrix = ctm
        self.shows = {}
        super().begin_page(page, ctm)

    def render_string(self, textstate, seq, ncs, graphicstate):
        show = ShowText()
        font, size = textstate.font, textstate.fontsize
        if font.is_vertical() or not size:
            show.safe = False
        for piece in seq:
            if isinstance(piece, (int, float)):
                continue
            data = piece if isinstance(piece, bytes) else bytes(piece)
            codes = list(font.decode(data))
            width = len(data) // len(codes) if codes else 1
            if codes and len(data) != width * len(codes):
                show.safe = False
            for code in codes:
                extra = textstate.charspace + (textstate.wordspace if code == 32 and not font.is_multibyte() else 0)
                show.glyphs.append(Glyph(width, font.char_width(code) * 1000 + (extra / size * 1000 if size else 0)))
        self.shows[self.op] = show
        self.at = 0
        super().render_string(textstate, seq, ncs, graphicstate)

    def render_string_horizontal(self, seq, matrix, pos, font, fontsize, scaling, charspace, wordspace, rise, dxscale, ncs, graphicstate):
        # The PDF rule: letter spacing follows every letter. pdfminer puts it between them.
        x, y = pos
        for piece in seq:
            if isinstance(piece, (int, float)):
                x -= piece * dxscale
            elif isinstance(piece, bytes):
                for code in font.decode(piece):
                    x += self.render_char(utils.translate_matrix(matrix, (x, y)), font, fontsize, scaling, rise, code, ncs, graphicstate)
                    x += charspace + (wordspace if code == 32 else 0)
        return x, y

    def render_char(self, *args, **kwargs):
        advance = super().render_char(*args, **kwargs)
        last = self.cur_item._objs[-1] if self.cur_item._objs else None
        if isinstance(last, LTChar):
            last.place = (self.op, self.at)
        self.at += 1
        return advance


class _Interpreter(PDFPageInterpreter):
    def __init__(self, manager, device, path=()) -> None:
        super().__init__(manager, device)
        self.path, self.count, self._next = path, 0, None

    def dup(self):
        return _Interpreter(self.rsrcmgr, self.device, self._next or self.path)

    def do_Do(self, xobjid_arg):
        self._next = (*self.path, getattr(xobjid_arg, "name", str(xobjid_arg)))
        super().do_Do(xobjid_arg)

    def do__w(self, aw, ac, s):
        # pdfminer leaves out the step to the next line.
        self.do_Tw(aw)
        self.do_Tc(ac)
        self.do_T_a()
        self.do_TJ([s])

    def do_TJ(self, seq):
        self.device.op = (self.path, self.count)
        self.count += 1
        super().do_TJ(seq)


@dataclass
class TextBlock:
    text: str
    context: str
    chars: list
    matrix: tuple = ()


@dataclass
class PageRead:
    layout: object
    matrix: tuple
    shows: dict
    blocks: list[TextBlock]
    chars: list
    images: list
    curves: list


def _walk(item):
    yield item
    if isinstance(item, LTContainer):
        for child in item:
            yield from _walk(child)


def _angle(char: LTChar) -> int:
    """How far the letter is turned on the page as it is shown: 0, 90, 180 or 270."""
    a, b = char.matrix[0], char.matrix[1]
    return round(math.degrees(math.atan2(b, a)) / 90) % 4 * 90


def _blocks(layout, matrix) -> list[TextBlock]:
    lines = [x for x in _walk(layout) if isinstance(x, LTTextLine)]
    groups: list[tuple[str, list, list]] = []
    seen_parent = {}
    for parent in _walk(layout):
        if isinstance(parent, LTContainer) and not isinstance(parent, LTTextLine):
            rows = [c for c in parent if isinstance(c, LTTextLine)]
            if rows:
                seen_parent[id(parent)] = rows
    for rows in seen_parent.values():
        text, chars = "", []
        for row in rows:
            for c in row:
                if isinstance(c, LTChar) and _angle(c):
                    continue  # read on its own, with the page turned
                piece = c.get_text()
                if isinstance(c, LTAnno):
                    piece = " " if piece.isspace() else piece
                elif piece.startswith("(cid:"):
                    piece = "\ufffd"
                # A line that ends in a space and then breaks reads as one space.
                if piece in {" ", "\u00a0"} and text[-1:] in {" ", "\u00a0"}:
                    continue
                text += piece
                chars += [c if isinstance(c, LTChar) else None] * len(piece)
        if any(chars):
            groups.append((text, chars, rows))

    def about(row) -> str:
        """The nearest words above a column of numbers and at the start of its row."""
        above = [o for o in lines if o.y0 >= row.y1 - 1 and o.x0 < row.x1 and o.x1 > row.x0 and MONEY_CONTEXT.search(o.get_text())]
        beside = [o for o in lines if o is not row and o.x1 <= row.x0 and abs((o.y0 + o.y1) - (row.y0 + row.y1)) < row.height]
        near = [min(above, key=lambda o: o.y0 - row.y1).get_text()] if above else []
        return " | ".join(t.strip() for t in near + [o.get_text() for o in sorted(beside, key=lambda o: o.x0)[:1]])[:200]

    out = []
    for text, chars, rows in groups:
        numeric = bool(re.fullmatch(r"[\s\d.,'’$€£%()\-\u00a0\u202f]+", text)) and any(c.isdigit() for c in text)
        out.append(TextBlock(text, about(rows[0]) if numeric else "", chars, matrix))
    return out


def read_pages(data: bytes) -> list[PageRead]:
    manager = PDFResourceManager()
    device = _Device(manager)
    interpreter = _Interpreter(manager, device)
    pages = []

    def layout_of(page):
        interpreter.path, interpreter.count = (), 0
        interpreter.process_page(page)
        return device.get_result()

    for page in PDFPage.get_pages(io.BytesIO(data)):
        shown = page.rotate
        layout = layout_of(page)
        matrix, shows = device.page_matrix, device.shows
        blocks = _blocks(layout, matrix)
        items = list(_walk(layout))
        chars = [x for x in items if isinstance(x, LTChar) and hasattr(x, "place")]
        chars.sort(key=lambda c: (c.place[0][0], c.place[0][1], c.place[1]))
        curves = [x for x in items if isinstance(x, LTCurve) and any(step[0] in "cvy" for step in (getattr(x, "original_path", None) or []))]
        # Text that runs up, down or upside down is read again with the page turned until it is level.
        for angle in sorted({_angle(c) for c in chars} - {0}):
            page.rotate = (shown + angle) % 360
            turned = layout_of(page)
            blocks += _blocks(turned, device.page_matrix)
        pages.append(PageRead(layout, matrix, shows, blocks, chars, [x for x in items if isinstance(x, LTImage)], curves))
    return pages


# --- cleaning what is not on the page ------------------------------------------------------------


def open_pdf(source: Path) -> pikepdf.Pdf:
    try:
        return pikepdf.open(source)
    except pikepdf.PasswordError as error:
        raise Unsupported("this PDF is protected by a password") from error
    except pikepdf.PdfError as error:
        raise Unsupported(f"this PDF cannot be opened: {error}") from error


def strip_hidden(pdf: pikepdf.Pdf, report: Report) -> None:
    if "/Info" in pdf.trailer:
        del pdf.trailer["/Info"]
    report.add(report.hidden_parts, "Author, title, program, dates and other file properties")
    root = pdf.Root
    names = root.get("/Names", {})
    if "/EmbeddedFiles" in names or "/AF" in root:
        report.add(report.hidden_parts, "Files attached to the PDF")
    if "/AcroForm" in root and "/XFA" in root.AcroForm:
        raise Unsupported("this PDF is an XFA form, which cannot be cleaned yet")

    notes = 0
    for page in pdf.pages:
        annotations = page.get("/Annots", [])
        kept = []
        for note in annotations:
            kind = str(note.get("/Subtype", ""))
            # What a form field or a stamp shows becomes part of the page. The rest is commentary.
            if kind in {"/Widget", "/FreeText", "/Stamp", "/Ink", "/Line", "/Square", "/Circle", "/Polygon", "/PolyLine", "/Highlight", "/Underline", "/StrikeOut", "/Squiggly"}:
                kept.append(note)
            if kind != "/Widget":
                notes += 1
        if len(annotations):
            page.Annots = pikepdf.Array(kept)
    if notes:
        report.add(report.hidden_parts, f"{notes} links and notes")
    if any("/Annots" in page for page in pdf.pages):
        if "/AcroForm" in root:
            report.add(report.hidden_parts, "Form fields: what they show is now plain text")
            pdf.generate_appearance_streams()
        pdf.flatten_annotations("screen")
    for key in list(root.keys()):
        if key not in KEEP_ROOT:
            del root[key]
    for page in pdf.pages:
        for key in list(page.keys()):
            if key not in KEEP_PAGE:
                del page.obj[key]
    for number, layer in enumerate(root.get("/OCProperties", {}).get("/OCGs", []), 1):
        layer.Name = pikepdf.String(f"Layer {number}")
        report.add(report.hidden_parts, "Layer names")
    for thing in pdf.objects:
        if isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
            for key in LOOSE_KEYS:
                if key in thing:
                    del thing[key]


def clean_outline(pdf: pikepdf.Pdf, finder: Finder) -> None:
    def walk(item, depth=0):
        while item is not None and depth < 5000:
            if "/Title" in item:
                item.Title = pikepdf.String(finder.clean(str(item.Title)))
            for key in ("/A", "/AA", "/SE"):
                if key in item:
                    del item[key]
            if "/First" in item:
                walk(item.First, depth + 1)
            item = item.get("/Next")
            depth += 1

    if "/Outlines" in pdf.Root and "/First" in pdf.Root.Outlines:
        walk(pdf.Root.Outlines.First)


def outline_titles(pdf: pikepdf.Pdf) -> list[str]:
    return [str(o.Title) for o in pdf.objects if isinstance(o, pikepdf.Dictionary) and "/Title" in o and "/Parent" in o]


# --- pictures ------------------------------------------------------------------------------------


@dataclass
class Picture:
    stream: object
    pages: set[int] = field(default_factory=set)
    edge: bool = False


def _forms(resources, path=(), seen=()):
    """Every form and picture a page can draw, with the path of names that leads to it."""
    if resources is None:
        return
    for name, thing in dict(resources.get("/XObject", {})).items():
        if not isinstance(thing, pikepdf.Stream):
            continue
        here = (*path, name.lstrip("/"))
        yield here, thing
        if thing.get("/Subtype") == "/Form" and thing.objgen not in seen:
            yield from _forms(thing.get("/Resources", resources), here, (*seen, thing.objgen))


def find_pictures(pdf: pikepdf.Pdf, reads: list[PageRead]) -> dict[tuple, Picture]:
    found: dict[tuple, Picture] = {}
    for number, page in enumerate(pdf.pages):
        height = reads[number].layout.height or 1
        places = defaultdict(list)
        for item in reads[number].images:
            places[item.name].append(item)
        for path, thing in _forms(page.get("/Resources")):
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


def clean_pictures(pdf: pikepdf.Pdf, reads: list[PageRead], as_picture: set[int], finder: Finder, settings: Settings, report: Report) -> None:
    sheet = ReviewSheet(settings)
    unreviewed = 0
    for picture in find_pictures(pdf, reads).values():
        if picture.pages and picture.pages <= as_picture:
            continue  # the whole page is redrawn, scanned picture included
        stream = picture.stream
        try:
            shown = pikepdf.PdfImage(stream).as_pil_image()
            data = io.BytesIO()
            shown.convert("RGB").save(data, "PNG")
            code = picture_id(data.getvalue())
        except Exception:  # pikepdf raises many kinds for unusual pictures, and all mean "cannot be kept"
            shown, data, code = None, None, picture_id(stream.read_raw_bytes())
        if code in settings.keep_pictures and shown is not None:
            clean = pictures.pixels_only(shown).convert("RGB")
            if pictures.ocr_on(settings):
                boxes, _, _ = pictures.find_boxes(clean, finder, settings, report)
                pictures.cover(clean, boxes)
                pictures.check(clean, finder, "a picture")
            out = io.BytesIO()
            clean.save(out, "JPEG", quality=92)
            mask = stream.get("/SMask")
            _fill(stream, out.getvalue(), clean.width, clean.height, "/DeviceRGB", "/DCTDecode")
            if mask is not None:
                stream.SMask = mask
            report.pictures_kept.append(f"{code}: kept on request, its own metadata removed")
            continue
        if picture.edge:
            why = "in the top or bottom margin"
        elif len(picture.pages) > 1:
            why = "the same picture is on more than one page"
        else:
            why = "nobody reviewed it"
            unreviewed += 1
        sheet.add(data.getvalue() if data else b"", why) if data else None
        report.pictures_covered.append(f"{code}: {why}")
        _fill(stream, b"\xd9", 1, 1, "/DeviceGray")
    sheet.save()
    if unreviewed:
        report.add(report.to_review, f"{unreviewed} pictures were covered because nobody reviewed them. Keep the harmless ones with --keep-picture.")


# --- taking text out --------------------------------------------------------------------------------


def _cut(sequence, show: ShowText, gone: set[int]) -> pikepdf.Array:
    """The same text instruction without some characters. Their room is kept, so nothing moves."""
    out: list = []
    index, shift, held = 0, 0.0, b""

    def flush() -> None:
        nonlocal held, shift
        if held:
            out.append(pikepdf.String(held))
            held = b""
        if shift:
            out.append(round(-shift, 3))
            shift = 0.0

    for piece in sequence:
        if not isinstance(piece, pikepdf.String):
            flush()
            out.append(piece)
            continue
        data, at = bytes(piece), 0
        while at < len(data) and index < len(show.glyphs):
            glyph = show.glyphs[index]
            if index in gone:
                if held:
                    flush()
                shift += glyph.advance
            else:
                if shift:
                    flush()
                held += data[at : at + glyph.size]
            at += glyph.size
            index += 1
    flush()
    return pikepdf.Array(out)


def _rewrite(holder, path: tuple, shows: dict, gone: dict[tuple, set[int]]) -> bytes:
    out, count = [], 0
    for instruction in pikepdf.parse_content_stream(holder):
        operator = str(instruction.operator)
        if operator == "INLINE IMAGE":
            continue
        operands = list(instruction.operands)
        if operator in {"BDC", "DP"} and len(operands) == 2 and isinstance(operands[1], pikepdf.Dictionary):
            for key in ("/ActualText", "/Alt", "/E", "/Contents"):
                if key in operands[1]:
                    del operands[1][key]
        if operator in SHOW:
            key = (path, count)
            count += 1
            if gone.get(key):
                sequence = list(operands[0]) if operator == "TJ" else [operands[-1]]
                if operator == '"':
                    out += [([operands[0]], pikepdf.Operator("Tw")), ([operands[1]], pikepdf.Operator("Tc"))]
                if operator in {"'", '"'}:
                    out.append(([], pikepdf.Operator("T*")))
                out.append(([_cut(sequence, shows[key], gone[key])], pikepdf.Operator("TJ")))
                continue
        out.append((operands, instruction.operator))
    return pikepdf.unparse_content_stream(out)


def remove_text(pdf: pikepdf.Pdf, reads: list[PageRead], gone_by_page: dict[int, dict[tuple, set[int]]]) -> None:
    """Cut the characters out. Adds to gone_by_page what goes because another page shares the form."""
    # A form can be drawn many times and on many pages. Whatever goes from one place goes from all of them.
    forms: dict[tuple, tuple] = {}
    cuts: dict[tuple, dict[int, set[int]]] = defaultdict(lambda: defaultdict(set))
    shows: dict[tuple, dict[int, ShowText]] = defaultdict(dict)
    for number, page in enumerate(pdf.pages):
        gone = gone_by_page.get(number, {})
        for path, form in _forms(page.get("/Resources")):
            if form.get("/Subtype") != "/Form":
                continue
            forms[form.objgen] = (form, path)
            for (where, op), show in reads[number].shows.items():
                if where == path:
                    shows[form.objgen][op] = show
                    cuts[form.objgen][op] |= gone.get((where, op), set())
    for key, (form, path) in forms.items():
        form.write(_rewrite(form, path, {(path, op): s for op, s in shows[key].items()}, {(path, op): g for op, g in cuts[key].items()}))
    for number, page in enumerate(pdf.pages):
        if number in gone_by_page:
            for path, form in _forms(page.get("/Resources")):
                for op, glyphs in cuts.get(form.objgen, {}).items():
                    gone_by_page[number][(path, op)] |= glyphs
    for number, gone in gone_by_page.items():
        pdf.pages[number].Contents = pdf.make_stream(_rewrite(pdf.pages[number], (), reads[number].shows, gone))


def _inverse(matrix) -> tuple:
    a, b, c, d, e, f = matrix
    det = a * d - b * c
    return d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det


def draw_boxes(pdf: pikepdf.Pdf, number: int, boxes: list[tuple[tuple, str, tuple]]) -> None:
    page = pdf.pages[number]
    lines = []
    for (ax, ay, bx, by), label, matrix in boxes:
        # Draw in the direction the text was read in, so that turned pages get level labels too.
        lines.append("q " + " ".join(f"{v:.5f}" for v in _inverse(matrix)) + " cm")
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


def same_except(before: PageRead, after: PageRead, gone: dict[tuple, set[int]]) -> bool:
    """Every character that should stay is still there, in the same place, and nothing else is."""
    expected = [c for c in before.chars if c.place[1] not in gone.get(c.place[0], ())]
    if len(expected) != len(after.chars):
        return False
    key = lambda c: (round(c.x0, 0), round(c.y0, 0), c.get_text())  # noqa: E731
    for old, new in zip(expected, after.chars):
        if old.get_text() != new.get_text() or abs(old.x0 - new.x0) > 0.7 or abs(old.y0 - new.y0) > 0.7:
            return sorted(map(key, expected)) == sorted(map(key, after.chars))
    return True


# --- pages that become a picture ----------------------------------------------------------------------


@dataclass
class ScanRead:
    picture: Image.Image
    lines: list
    groups: list


def render(data: bytes, number: int) -> Image.Image:
    document = pdfium.PdfDocument(data)
    try:
        return document[number].render(scale=DPI / 72, may_draw_forms=False).to_pil().convert("RGB")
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
    if any(i.width * i.height > area * 0.5 for i in read.images):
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


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    pdf = open_pdf(source)
    strip_hidden(pdf, report)
    start = io.BytesIO()
    pdf.save(start)
    pdf = pikepdf.open(io.BytesIO(start.getvalue()))
    data = start.getvalue()
    try:
        reads = read_pages(data)
    except Exception as error:  # pdfminer has no common error type for broken files
        raise Unsupported(f"the text of this PDF cannot be read: {error}") from error
    if len(reads) != len(pdf.pages):
        raise Unsupported("the pages of this PDF cannot be read reliably")

    reader = pictures.ocr_on(settings)
    reasons = {n: why for n, r in enumerate(reads) if (why := why_picture(r))}
    scans: dict[int, ScanRead] = {}

    def scan(number: int) -> None:
        if not reader:
            raise Unsupported(f"page {number + 1} is {reasons.get(number, 'a picture')}, and that needs OCR: pip install 'anonymizit[ocr]'")
        picture = render(data, number)
        lines = ocr.read(picture)
        scans[number] = ScanRead(picture, lines, pictures.join_lines(lines))

    for number in reasons:
        scan(number)
    # Read everything before replacing anything.
    finder.learn(
        [Block(b.text, b.context) for r in reads for b in r.blocks]
        + [Block(text) for s in scans.values() for text, _ in s.groups]
        + [Block(t) for t in outline_titles(pdf)]
    )

    left: Counter = Counter()
    maybe: Counter = Counter()
    gone_by_page, boxes_by_page = {}, {}
    for number, read in enumerate(reads):
        if number in scans:
            continue
        gone: dict[tuple, set[int]] = defaultdict(set)
        boxes = []
        for block in read.blocks:
            for span in finder.spans(block.text, block.context):
                report.replaced[span.kind] += 1
                rows: list[list] = []
                for char in (c for c in block.chars[span.start : span.end] if c is not None):
                    gone[char.place[0]].add(char.place[1])
                    if rows and abs(rows[-1][-1].y0 - char.y0) < char.height * 0.5 and char.x0 >= rows[-1][-1].x0 - 1:
                        rows[-1].append(char)
                    else:
                        rows.append([char])
                for row in rows:
                    box = (min(c.x0 for c in row), min(c.y0 for c in row), max(c.x1 for c in row), max(c.y1 for c in row))
                    boxes.append((box, finder.replacement(span) if settings.text == "label" else "", block.matrix))
            maybe[number] += len(finder.maybe_names(block.text, block.context))
            if settings.hide_details:
                left[number] += finder.numbers_left(block.text, block.context)
        if any(c.place is None for c in read.chars):
            reasons[number] = "text stored in a way that cannot be cut safely"
        gone_by_page[number], boxes_by_page[number] = gone, boxes
    remove_text(pdf, reads, gone_by_page)

    # Read the file again. A page where anything else moved or vanished is not good enough.
    middle = io.BytesIO()
    pdf.save(middle)
    again = read_pages(middle.getvalue())
    for number, gone in gone_by_page.items():
        if not same_except(reads[number], again[number], gone):
            reasons[number] = "text that could not be cut without disturbing the rest"
            scan(number)
    clean_pictures(pdf, reads, set(scans), finder, settings, report)
    for number, boxes in boxes_by_page.items():
        if number not in scans and boxes:
            draw_boxes(pdf, number, boxes)

    def burn(number: int) -> None:
        page = scans[number]
        boxes, more = pictures.boxes_in(page.groups, finder, settings, report)
        logos = pictures.marks_without_text(page.picture, page.lines) if len(page.lines) >= 3 else []
        pictures.cover(page.picture, boxes)
        pictures.cover(page.picture, logos, pictures.COVER)
        pictures.check(page.picture, finder, f"page {number + 1}")
        picture_page(pdf, number, page.picture)
        left[number] += more
        if logos:
            report.pictures_covered.append(f"page {number + 1}: {len(logos)} marks without text in the margins")

    for number in list(scans):
        burn(number)
    clean_outline(pdf, finder)

    def finish() -> bytes:
        pdf.remove_unreferenced_resources()
        out = io.BytesIO()
        pdf.save(out, object_stream_mode=pikepdf.ObjectStreamMode.generate, compress_streams=True, deterministic_id=True)
        return out.getvalue()

    result = finish()
    # Look at the pages the way a person would. Text can be drawn without being stored as text.
    if reader:
        surprises = []
        for number in range(len(pdf.pages)):
            if number not in scans:
                text = "\n".join(t for t, _ in pictures.join_lines(ocr.read(render(result, number))))
                if finder.leaks(text):
                    surprises.append(number)
        for number in surprises:
            reasons[number] = "a value that was still visible after the text was removed"
            scan(number)
            burn(number)
        if surprises:
            result = finish()

    for number, why in sorted(reasons.items()):
        report.add(report.limits, f"Page {number + 1} is now a picture and can no longer be searched: {why}.")
    if scans:
        report.add(report.to_review, "Logos and faces inside scanned pages are not recognized yet, apart from marks in the margins. Look at pages " + ", ".join(str(n + 1) for n in sorted(scans)) + ".")
    drawn = [n + 1 for n, r in enumerate(reads) if n not in scans and r.curves]
    if drawn:
        report.add(report.to_review, f"Drawings can be a logo: look at pages {', '.join(map(str, drawn[:20]))}.")
    if +maybe:
        places = ", ".join(f"{n} on page {p + 1}" for p, n in sorted((+maybe).items())[:12])
        report.add(report.to_review, f"Capitalized words that could be names nobody recognized: {places}. The review folder lists them.")
    spots = [f"{n} on page {p + 1}" for p, n in sorted(left.items()) if n]
    if spots:
        report.add(report.to_review, f"Numbers left as they were: {', '.join(spots[:12])}. Check that none points to a person or a deal.")

    check(result, finder)
    if len(scans) < len(reads):
        report.checked.append("Every page with text was read again: what was found is gone, and the rest of the text did not move")
    if reader:
        report.checked.append("Every page was also read as a picture and searched for every original value")
    target.write_bytes(result)


def check(data: bytes, finder: Finder) -> None:
    document = pdfium.PdfDocument(data)
    try:
        for number in range(len(document)):
            text = document[number].get_textpage().get_text_range()
            stop_on_leaks(finder.leaks(text), f"page {number + 1}")
            stop_on_leaks(finder.leaks(re.sub(r"\s*[\r\n]+\s*", " ", text)), f"page {number + 1}")
    finally:
        document.close()
    with pikepdf.open(io.BytesIO(data)) as pdf:
        words = []

        def strings(thing, depth=0):
            if isinstance(thing, pikepdf.String):
                words.append(str(thing))
            elif isinstance(thing, pikepdf.Array) and depth < 6:
                for item in thing:
                    if not getattr(item, "is_indirect", False):
                        strings(item, depth + 1)
            elif isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)) and depth < 6:
                for item in thing.values() if isinstance(thing, pikepdf.Dictionary) else [thing[k] for k in thing.keys()]:
                    if not getattr(item, "is_indirect", False):
                        strings(item, depth + 1)

        for thing in pdf.objects:
            strings(thing)
        stop_on_leaks(finder.leaks("\n".join(words)), "the hidden parts of the PDF")
        if "/Info" in pdf.trailer:
            raise AnonymizitError("file properties are still there")
