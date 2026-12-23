"""Takes letters out of the instructions of a page.

The page gets no exact width of what is gone. A gap is as wide as the nearest half letter size,
and the rest of its line moves by that small difference.
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterator
from dataclasses import dataclass, field

import pikepdf
from pdfminer import utils

from .pdf_read import PageRead, ShowText

PAINT = {"S", "s", "f", "F", "f*", "B", "B*", "b", "b*", "n"}
PATH = {"m", "l", "c", "v", "y", "h", "re", "W", "W*"}
SHOW = {"Tj", "TJ", "'", '"'}
STEP = 0.5  # gaps are counted in halves of the letter size
SPACE = 0.28  # between words in a line that lost something
TOO_SMALL = 0.002  # a move nobody can see, in thousandths of the letter size

Place = tuple  # (which form of the page, which text instruction in it), which letter in that


@dataclass
class Box:
    corners: tuple[float, float, float, float]
    label: str
    matrix: tuple


@dataclass
class PagePlan:
    """What goes from one page, how far the letters behind it move, and the boxes over the gaps."""

    labels: dict[Place, str] = field(default_factory=dict)
    shifts: dict[Place, float] = field(default_factory=dict)  # in the units of the text
    boxes: list[Box] = field(default_factory=list)
    shapes: dict[tuple, list] = field(default_factory=dict)  # painted paths that get other corners, or none

    def gone(self) -> dict[tuple, set[int]]:
        out: dict[tuple, set[int]] = defaultdict(set)
        for instruction, letter in self.labels:
            out[instruction].add(letter)
        return out


def forms_of(resources, path=(), seen=()) -> Iterator[tuple[tuple, pikepdf.Stream]]:
    """Every form and picture a page can draw, with the path of names that leads to it."""
    if resources is None:
        return
    for name, thing in dict(resources.get("/XObject", {})).items():
        if not isinstance(thing, pikepdf.Stream):
            continue
        here = (*path, name.lstrip("/"))
        yield here, thing
        if thing.get("/Subtype") == "/Form" and thing.objgen not in seen:
            yield from forms_of(thing.get("/Resources", resources), here, (*seen, thing.objgen))


def inverse(matrix) -> tuple:
    a, b, c, d, e, f = matrix
    det = a * d - b * c or 1e-9
    return d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det


# --- how wide the gaps are ----------------------------------------------------------------------------


def _units(row: list, labels: dict[Place, str]) -> Iterator[tuple[bool, list, list]]:
    """A line in pieces: every letter that stays, and every stretch that goes. Each comes with the spaces in front of it."""
    going: list = []
    spaces: list = []
    before: list = []
    for char in row:
        if char.place in labels:
            if going and labels[char.place] != labels[going[-1].place] and char.x0 - going[-1].x1 > 0.7 * char.em:
                yield True, going, before  # two columns
                going = []
            if not going:
                before, spaces = spaces, []
            going.append(char)
            continue
        if going:
            yield True, going, before
            going = []
        if char.get_text().isspace():
            spaces.append(char)
        else:
            yield False, [char], spaces
            spaces = []
    if going:
        yield True, going, before


@dataclass
class _Gap:
    chars: list
    start: float  # where it starts now

    def end(self, step: float, until: float | None = None) -> float:
        width = (max(c.x1 for c in self.chars) if until is None else until) - self.chars[0].x0
        return self.start + max(1, round(width / step)) * step

    def box(self, end: float, labels: dict[Place, str], matrix: tuple) -> Box:
        corners = (self.start, min(c.y0 for c in self.chars), end, max(c.y1 for c in self.chars))
        return Box(corners, " ".join(dict.fromkeys(filter(None, (labels[c.place] for c in self.chars)))), matrix)


def _plan_row(row: list, matrix: tuple, plan: PagePlan, aligned: bool) -> list[tuple[float, float]]:
    """Where everything in a line goes. Gives old and new places of the edges in it.

    A line that is centred, right-aligned or stretched to the margin shows how long it was before.
    So it starts on the nearest half letter size, and the spaces between its words get their usual width.
    """
    em = row[0].em or 1
    step = STEP * em
    has_spaces = any(c.get_text().isspace() for c in row)
    edges: list[tuple[float, float]] = []
    old_end = new_end = 0.0  # of the piece before
    gap: _Gap | None = None

    def close(end: float) -> None:
        plan.boxes.append(gap.box(end, plan.labels, matrix))
        edges.extend([(gap.chars[0].x0, gap.start), (old_end, end)])

    def move(char, shift: float) -> None:
        if shift:
            a, b = char.matrix[:2]
            plan.shifts[char.place] = shift / ((a * a + b * b) ** 0.5 or 1)

    for number, (goes, chars, spaces) in enumerate(_units(row, plan.labels)):
        start = chars[0].x0
        between = start - old_end
        most = 3 if len(spaces) == 1 else 1.2 if spaces or not has_spaces else 0  # more is a column, not a space
        if number == 0:
            new_start = start if aligned else round(start / step) * step
        elif 0.12 * em < between < most * em:
            new_end = gap.end(step) if gap else new_end
            new_start = new_end + SPACE * em
        elif gap:
            new_start = gap.end(step, start)
            new_end = min(new_start, gap.end(step)) if between > 0.12 * em else new_start
        else:
            new_start = new_end + between
        if gap:
            close(new_end)
            gap = None
        for space in spaces if number else ():
            move(space, new_end - old_end)
        if goes:
            gap = _Gap(chars, new_start)
        else:
            move(chars[0], new_start - start)
            new_end = new_start + chars[0].x1 - start
            edges += [(start, new_start), (chars[0].x1, new_end)]
        old_end = max(c.x1 for c in chars)
    if gap:
        close(gap.end(step))
    return edges


def share_forms(pdf: pikepdf.Pdf, reads: list[PageRead], plans: dict[int, PagePlan]) -> None:
    """A form can be drawn many times and on many pages. Whatever goes from one place goes from all of them."""
    where: dict[tuple, list[tuple[int, tuple]]] = defaultdict(list)
    for number in plans:
        for path, form in forms_of(pdf.pages[number].get("/Resources")):
            if form.get("/Subtype") == "/Form":
                where[form.objgen].append((number, path))
    for places in where.values():
        together = {}
        for number, path in places:
            together |= {(op, letter): label for ((at, op), letter), label in plans[number].labels.items() if at == path}
        for number, path in places:
            shown = {op for at, op in reads[number].shows if at == path}
            for (op, letter), label in together.items():
                if op in shown:
                    plans[number].labels.setdefault(((path, op), letter), label)


def _whole_rows(read: PageRead) -> Iterator[tuple[tuple, list]]:
    """The lines of a page. pdfminer cuts a line where the spaces in it are wide, so its parts are joined again."""
    rows = [(block.matrix, sorted((c for c in row if getattr(c, "place", None)), key=lambda c: c.x0)) for block in read.blocks for row in block.rows]
    held: tuple[tuple, list] | None = None
    for matrix, row in sorted(((m, r) for m, r in rows if r), key=lambda pair: (pair[0], -round(pair[1][0].matrix[5]), pair[1][0].x0)):
        if held is not None:
            last, first = held[1][-1], row[0]
            level = held[0] == matrix and abs(last.matrix[5] - first.matrix[5]) < 0.1 * first.em
            most = 3 if last.place[0] == first.place[0] else 1.2  # one instruction seldom writes two columns
            if level and -0.2 * first.em < first.x0 - last.x1 < most * first.em:
                held[1].extend(row)
                continue
            yield held
        held = matrix, row
    if held is not None:
        yield held


def plan_gaps(read: PageRead, plan: PagePlan) -> None:
    rows = [(matrix, row, min(c.x0 for c in row), max(c.x1 for c in row)) for matrix, row in _whole_rows(read)]
    ends: dict[tuple, set[int]] = defaultdict(set)  # where the lines that start at one place end
    for matrix, _, start, end in rows:
        ends[matrix, round(start)].add(round(end))
    for matrix, row, start, end in rows:
        if any(c.place in plan.labels for c in row):
            edges = _plan_row(row, matrix, plan, len(ends[matrix, round(start)] | {round(end)}) > 1)
            _plan_shapes(read, plan, row, matrix, edges)


def _across(box: tuple, matrix: tuple) -> tuple[float, float, float, float]:
    corners = [utils.apply_matrix_pt(matrix, (x, y)) for x in box[::2] for y in box[1::2]]
    return min(x for x, _ in corners), min(y for _, y in corners), max(x for x, _ in corners), max(y for _, y in corners)


def _plan_shapes(read: PageRead, plan: PagePlan, row: list, matrix: tuple, edges: list[tuple[float, float]]) -> None:
    """A line under a name, or a colour behind it, is as long as the name. It gets the new length."""
    em = row[0].em or 1
    room = min(c.x0 for c in row) - 0.6 * em, min(c.y0 for c in row) - 0.5 * em, max(c.x1 for c in row) + 0.6 * em, max(c.y1 for c in row) + 0.5 * em
    gone = [(c.x0, c.x1) for c in row if c.place in plan.labels]
    for key, shape in read.shapes.items():
        there = utils.mult_matrix(utils.mult_matrix(shape.matrix, inverse(read.matrix)), matrix)
        new = list(plan.shapes.get(key) or shape.parts)
        changed = False
        for at, part in enumerate(shape.parts):
            x0, y0, x1, y1 = _across(part, there)
            if room[0] <= x0 and room[1] <= y0 and x1 <= room[2] and y1 <= room[3] and any(a < x1 and x0 < b for a, b in gone):
                left, right = (min(edges, key=lambda e: abs(e[0] - x))[1] for x in (x0, x1))
                new[at] = _across((left, y0, max(left, right), y1), inverse(there))
                changed = True
        if changed:
            plan.shapes[key] = new if shape.plain else []


# --- writing the page again ----------------------------------------------------------------------------


class _Pen:
    """Where the page writes next: as it was, and as it will be.

    A position is only written once a letter stays there. So no step inside a removed name is kept.
    """

    def __init__(self) -> None:
        self.leading = 0.0
        self.kept: list[float] = []
        self.begin()

    def begin(self) -> None:
        self.matrix: list[float] | None = None
        self.step = [0.0, 0.0]
        self.offset = 0.0  # how far the start of the line has moved
        self.start_line()

    def start_line(self) -> None:
        self.old = self.new = 0.0
        self.open = True

    def move(self, x: float, y: float) -> None:
        self.step = [self.step[0] + x, self.step[1] + y]
        self.start_line()

    def place(self, matrix: list[float]) -> None:
        self.matrix, self.step = matrix, [0.0, 0.0]
        self.start_line()

    def settle(self, at: float) -> list:
        """Bring the start of the line to where the first letter stands that stays."""
        self.open = False
        self.new = at
        x, y = self.step
        if self.matrix is not None:
            a, b, c, d, e, f = self.matrix
            out = [([a, b, c, d, _short(e + (x + at) * a + y * c), _short(f + (x + at) * b + y * d)], "Tm")]
        else:
            x += at - self.offset
            out = [([_short(x), _short(y)], "Td")] if abs(x) > 1e-6 or abs(y) > 1e-6 else []
        self.matrix, self.step, self.offset = None, [0.0, 0.0], at
        return out


def _short(value: float) -> float:
    return round(value, 5) + 0.0


def _show(pen: _Pen, show: ShowText, gone: set[int], shifts: dict[int, float], codes: dict[int, bytes] | None) -> list:
    """One text instruction without the letters that go."""
    out: list = []
    pieces: list = []
    held = b""
    for index, glyph in enumerate(show.glyphs):
        pen.old += glyph.gap * show.unit
        if index not in gone:
            target = pen.old + shifts.get(index, 0.0)
            if pen.open:
                out += pen.settle(target)
            step = (target - pen.new) / show.unit
            if abs(step) > TOO_SMALL:
                if held:
                    pieces.append(pikepdf.String(held))
                    held = b""
                step = round(step, 3)
                pieces.append(-step)
                pen.new += step * show.unit
            held += glyph.data if codes is None else codes[glyph.code]
            pen.new += (glyph.width + glyph.after - glyph.word) * show.unit
        pen.old += (glyph.width + glyph.after) * show.unit
    pen.old += show.end * show.unit
    if held:
        pieces.append(pikepdf.String(held))
    if pieces:
        out.append(([pikepdf.Array(pieces)], "TJ"))
    return out


def rewrite(holder, shows: dict[int, ShowText], gone: dict[int, set[int]], shifts: dict[int, dict[int, float]], shapes: dict[int, list], codes: dict[int, dict[int, bytes]]) -> tuple[bytes, int]:
    """The instructions of a page or a form, without what goes and in the letters of the new fonts. Also counts the pictures in them."""
    out: list = []
    pen, count, drawn, painted = _Pen(), 0, 0, 0
    for instruction in pikepdf.parse_content_stream(holder):
        operator = str(instruction.operator)
        if operator == "INLINE IMAGE":
            drawn += 1
            continue
        operands = list(instruction.operands)
        if operator in {"BDC", "DP"} and len(operands) == 2 and isinstance(operands[1], pikepdf.Dictionary):
            operands[1] = pikepdf.Dictionary({k: v for k, v in operands[1].items() if k in {"/MCID"}})
        if operator in PAINT:
            corners, painted = shapes.get(painted), painted + 1
            if corners is not None:
                while out and out[-1][1] in PATH:
                    out.pop()
                if operator == "n":
                    continue  # it only cut out the place of the name
                out += [([_short(v) for v in (x0, y0, x1 - x0, y1 - y0)], "re") for x0, y0, x1, y1 in corners]
                operator = operator if corners else "n"
        elif operator == "BT":
            pen.begin()
        elif operator == "q":
            pen.kept.append(pen.leading)
        elif operator == "Q" and pen.kept:
            pen.leading = pen.kept.pop()
        elif operator == "TL":
            pen.leading = float(operands[0])
        elif operator == "Tw":
            continue  # wider spaces fill a line up to the margin, and _show writes each step itself
        elif operator in {"Td", "TD"}:
            x, y = map(float, operands)
            if operator == "TD":
                pen.leading = -y
            pen.move(x, y)
            continue
        elif operator == "Tm":
            pen.place([float(v) for v in operands])
            continue
        elif operator == "T*":
            pen.move(0, -pen.leading)
            continue
        elif operator in SHOW:
            if operator == '"':
                out.append(([operands[1]], "Tc"))
            if operator in {"'", '"'}:
                pen.move(0, -pen.leading)
            show = shows.get(count)
            if show is not None:  # text that no page draws was never read, so it goes
                out += _show(pen, show, gone.get(count, set()), shifts.get(count, {}), codes.get(show.font))
            count += 1
            continue
        out.append((operands, operator))
    return pikepdf.unparse_content_stream([(operands, pikepdf.Operator(operator)) for operands, operator in out]), drawn


def _in_one(shows: dict, plan: PagePlan, path: tuple) -> tuple[dict, dict, dict, dict]:
    """What concerns one stream of a page: its instructions, what goes from them, what moves in them and which shapes change."""
    gone: dict[int, set[int]] = defaultdict(set)
    shifts: dict[int, dict[int, float]] = defaultdict(dict)
    for (at, op), letter in plan.labels:
        if at == path:
            gone[op].add(letter)
    for ((at, op), letter), shift in plan.shifts.items():
        if at == path:
            shifts[op][letter] = shift
    return {op: show for (at, op), show in shows.items() if at == path}, gone, shifts, {op: new for (at, op), new in plan.shapes.items() if at == path}


def write_pages(pdf: pikepdf.Pdf, reads: list[PageRead], plans: dict[int, PagePlan], codes: dict[int, dict[int, bytes]]) -> int:
    """Write every page and form again. Gives how many pictures stood in the instructions themselves: they go."""
    forms: dict[tuple, tuple] = {}
    streams = []
    for number, plan in plans.items():
        page, shows = pdf.pages[number], reads[number].shows
        drawn = {path for path, _ in shows}
        for path, form in forms_of(page.get("/Resources")):
            if form.get("/Subtype") == "/Form" and (path in drawn or form.objgen not in forms):
                forms[form.objgen] = (form, number, path)
        streams.append((page, rewrite(page, *_in_one(shows, plan, ()), codes)))
    streams += [(form, rewrite(form, *_in_one(reads[number].shows, plans[number], path), codes)) for form, number, path in forms.values()]
    for holder, (data, _) in streams:
        if isinstance(holder, pikepdf.Stream):
            holder.write(data)
        else:
            holder.Contents = pdf.make_stream(data)
    return sum(count for _, (_, count) in streams)


def used_letters(reads: list[PageRead], plans: dict[int, PagePlan]) -> dict[int, dict[int, tuple[str, float]]]:
    """For each font, the letters that stay on some page: what they mean and how wide they are."""
    used: dict[int, dict[int, tuple[str, float]]] = defaultdict(dict)
    for number, plan in plans.items():
        gone = plan.gone()
        for key, show in reads[number].shows.items():
            if show.font is None:
                continue
            letters = used[show.font]
            for index, glyph in enumerate(show.glyphs):
                if index not in gone.get(key, ()):
                    letters.setdefault(glyph.code, (glyph.text, glyph.width))
    return dict(used)


def _text(char) -> str:
    """A letter without a meaning shows its code, and the code is new."""
    text = char.get_text()
    return "" if text.startswith("(cid:") else text


def same_except(before: PageRead, after: PageRead, plan: PagePlan) -> bool:
    """Every letter that should stay is still there, where it was planned to be, and nothing else is."""
    expected = []
    for char in before.chars:
        if char.place not in plan.labels:
            shift = plan.shifts.get(char.place, 0.0)
            expected.append((char.x0 + shift * char.matrix[0], char.y0 + shift * char.matrix[1], _text(char)))
    found = [(char.x0, char.y0, _text(char)) for char in after.chars]
    if len(expected) != len(found):
        return False
    if all(a[2] == b[2] and abs(a[0] - b[0]) <= 0.7 and abs(a[1] - b[1]) <= 0.7 for a, b in zip(expected, found)):
        return True

    def rounded(chars):
        return sorted((round(x), round(y), text) for x, y, text in chars)

    return rounded(expected) == rounded(found)
