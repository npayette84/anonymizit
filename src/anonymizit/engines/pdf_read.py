"""Reads the pages of a PDF, and remembers which instruction of the page draws each letter."""

from __future__ import annotations

import io
import math
import re
from dataclasses import dataclass, field

from pdfminer import utils
from pdfminer.converter import PDFPageAggregator
from pdfminer.layout import LAParams, LTAnno, LTChar, LTContainer, LTCurve, LTImage, LTTextLine
from pdfminer.pdffont import PDFUnicodeNotDefined
from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
from pdfminer.pdfpage import PDFPage
from pdfminer.pdftypes import list_value, num_value, resolve1

from ..finders.keep import is_birth, is_personal
from ..finders.patterns import DATE, MONEY_CONTEXT


@dataclass
class Glyph:
    code: int
    data: bytes  # how the page writes it
    text: str
    width: float  # of the letter alone, in thousandths of the letter size
    after: float  # the step the page adds behind it
    word: float  # the part of that step that only single-byte spaces get
    gap: float = 0.0  # how far the page moves before it, on top of all that


@dataclass
class ShowText:
    """One text instruction: what pdfminer decoded, so that it can be written again without some letters."""

    font: int | None = None  # the number of the font object
    unit: float = 0.0  # a thousandth of the letter size, as the page counts
    glyphs: list[Glyph] = field(default_factory=list)
    end: float = 0.0  # a last move behind the last letter
    safe: bool = True


@dataclass
class Shape:
    """One painted path: the corners of its parts in its own units, and how those lie on the page."""

    parts: list[tuple[float, float, float, float]]
    plain: bool  # only level lines and rectangles
    matrix: tuple
    clip: bool = False  # it cuts out what is drawn next


def _letter(font, code: int) -> str:
    try:
        return font.to_unichr(code)
    except PDFUnicodeNotDefined:
        return ""


def _usual_width(font, code: int) -> float:
    """pdfminer knows no width for some letters of Helvetica and the like."""
    text = _letter(font, code)
    if code == 127 or text == "\u2022":
        return 0.35  # both are a bullet
    return 0.556 if text == "\u20ac" else 0.0


class _Fonts(PDFResourceManager):
    """Remembers which object of the file each font is."""

    def get_font(self, objid, spec):
        font = super().get_font(objid, spec)
        if objid:
            font.number = objid
        if not font.is_multibyte() and not getattr(font, "fontfile", None) and "widened" not in vars(font):
            font.widened, known = True, font.char_width
            font.char_width = lambda code: known(code) or _usual_width(font, code)
        return font


class _Device(PDFPageAggregator):
    def __init__(self, manager) -> None:
        super().__init__(manager, laparams=LAParams(all_texts=True))
        self.op: tuple | None = None
        self.shows: dict[tuple, ShowText] = {}
        self.shapes: dict[tuple, Shape] = {}
        self.frames: dict[tuple, Shape] = {}
        self.at = 0
        self.page_matrix = None

    def begin_page(self, page, ctm):
        self.page_matrix = ctm
        self.shows, self.shapes, self.frames = {}, {}, {}
        super().begin_page(page, ctm)

    def render_string(self, textstate, seq, ncs, graphicstate):
        font, size = textstate.font, textstate.fontsize
        show = ShowText(getattr(font, "number", None), size * textstate.scaling * 0.01 / 1000)
        # From mode 4 on the letters also cut a shape out of what is drawn next.
        if font.is_vertical() or not show.unit or textstate.render >= 4:
            show.safe = False
        gap = 0.0
        for piece in seq:
            if isinstance(piece, (int, float)):
                gap -= piece
                continue
            data = piece if isinstance(piece, bytes) else bytes(piece)
            codes = list(font.decode(data))
            width = len(data) // len(codes) if codes else 1
            if codes and len(data) != width * len(codes):
                show.safe = False
            for at, code in enumerate(codes):
                word = textstate.wordspace / size * 1000 if size and code == 32 and not font.is_multibyte() else 0.0
                after = textstate.charspace / size * 1000 if size else 0.0
                show.glyphs.append(Glyph(code, data[at * width : (at + 1) * width], _letter(font, code), font.char_width(code) * 1000, after + word, word, gap))
                gap = 0.0
        show.end = gap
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
            # The letter size on the page, whatever the page is scaled by.
            last.twins = []
            last.em = abs(args[2]) * math.hypot(last.matrix[0], last.matrix[1])
        self.at += 1
        return advance


class _Interpreter(PDFPageInterpreter):
    def __init__(self, manager, device, path=()) -> None:
        super().__init__(manager, device)
        self.path, self.count, self.painted, self._next = path, 0, 0, None
        self.clips = False

    def dup(self):
        return _Interpreter(self.rsrcmgr, self.device, self._next or self.path)

    def _keep_shape(self) -> None:
        corners, plain = [], True
        for step, *numbers in self.curpath:
            if step == "m" or not corners:
                corners.append([])
            corners[-1] += zip(numbers[::2], numbers[1::2])
            plain &= step not in "cvy"
        parts = [(min(x for x, _ in c), min(y for _, y in c), max(x for x, _ in c), max(y for _, y in c)) for c in corners if c]
        plain &= all(x in (p[0], p[2]) and y in (p[1], p[3]) for c, p in zip((c for c in corners if c), parts) for x, y in c)
        self.device.shapes[self.path, self.painted] = Shape(parts, plain, self.ctm, self.clips)
        self.painted, self.clips = self.painted + 1, False

    def _painting(name):  # noqa: N805
        def paint(self) -> None:
            self._keep_shape()
            getattr(super(_Interpreter, self), name)()
            self.curpath = []

        return paint

    # The other two, s and b, close the path and then do one of these.
    do_S, do_f, do_F, do_f_a, do_B, do_B_a, do_n = map(_painting, ("do_S", "do_f", "do_F", "do_f_a", "do_B", "do_B_a", "do_n"))
    del _painting

    def do_W(self) -> None:
        self.clips = True

    do_W_a = do_W

    def do_Do(self, xobjid_arg):
        self._next = (*self.path, getattr(xobjid_arg, "name", str(xobjid_arg)))
        form = resolve1(self.xobjmap.get(self._next[-1]))
        box, matrix = (list_value(form.get(key, usual)) if form is not None else usual for key, usual in (("BBox", []), ("Matrix", utils.MATRIX_IDENTITY)))
        if len(box) == 4 and len(matrix) == 6:
            self.device.frames[self._next] = Shape([tuple(map(num_value, box))], True, utils.mult_matrix(tuple(map(num_value, matrix)), self.ctm))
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
    rows: list = field(default_factory=list)  # the same letters, line by line


@dataclass
class PageRead:
    layout: object
    matrix: tuple
    shows: dict
    blocks: list[TextBlock]
    chars: list
    images: list
    curves: list
    shapes: dict = field(default_factory=dict)
    frames: dict = field(default_factory=dict)  # of the forms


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
                last = chars[-1] if chars else None
                if isinstance(c, LTChar) and last is not None and c.get_text() == last.get_text() and abs(c.x0 - last.x0) < 0.15 * c.em and abs(c.y0 - last.y0) < 0.15 * c.em:
                    last.twins.append(c)  # drawn twice to look bold
                    continue
                piece = c.get_text()
                if isinstance(c, LTAnno):
                    piece = " " if piece.isspace() else piece
                elif piece.startswith("(cid:"):
                    piece = "\ufffd"
                # A line that ends in a space and then breaks reads as one space.
                if piece in {" ", "\u00a0"} and text[-1:] in {" ", "\u00a0"}:
                    if isinstance(c, LTChar):  # it goes where the first space goes
                        if chars[-1] is None:
                            chars[-1] = c
                        else:
                            chars[-1].twins.append(c)
                    continue
                text += piece
                chars += [c if isinstance(c, LTChar) else None] * len(piece)
        if any(chars):
            groups.append((text, chars, rows))

    def about(row) -> str:
        """The nearest words above a column of numbers and at the start of its row."""
        above = [o for o in lines if o.y0 >= row.y1 - 1 and o.x0 < row.x1 and o.x1 > row.x0]
        beside = [o for o in lines if o is not row and o.x1 <= row.x0 and abs((o.y0 + o.y1) - (row.y0 + row.y1)) < row.height]
        # "Price" stands over "per unit", and both count.
        said = [[o for o in above if says(o.get_text())] for says in (MONEY_CONTEXT.search, is_personal, is_birth)]
        near = list(dict.fromkeys(min(some, key=lambda o: o.y0 - row.y1).get_text() for some in said if some))
        return " | ".join(t.strip() for t in near + [o.get_text() for o in sorted(beside, key=lambda o: o.x0)[:1]])[:200]

    out = []
    for text, chars, rows in groups:
        numeric = bool(re.fullmatch(r"[\s\d.,'’$€£%()\-\u00a0\u202f]+", text)) and any(c.isdigit() for c in text)
        level = [[c for c in row if isinstance(c, LTChar) and not _angle(c)] for row in rows]
        near = about(rows[0]) if numeric or DATE.match(text.strip()) else ""
        out.append(TextBlock(text, near if numeric or is_birth(near) else "", chars, matrix, level))
    return out


def read_pages(data: bytes) -> list[PageRead]:
    manager = _Fonts()
    device = _Device(manager)
    interpreter = _Interpreter(manager, device)
    pages = []

    def layout_of(page):
        interpreter.path, interpreter.count, interpreter.painted = (), 0, 0
        interpreter.process_page(page)
        return device.get_result()

    for page in PDFPage.get_pages(io.BytesIO(data)):
        shown = page.rotate
        layout = layout_of(page)
        matrix, shows, shapes, frames = device.page_matrix, device.shows, device.shapes, device.frames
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
        pages.append(PageRead(layout, matrix, shows, blocks, chars, [x for x in items if isinstance(x, LTImage)], curves, shapes, frames))
    return pages
