"""Takes letters out of the instructions of a page.

The page gets no exact width of what is gone. A gap is as wide as the nearest half letter size,
and the rest of its line moves by that small difference.
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterator
from dataclasses import dataclass, field, replace
from math import ceil, floor
from statistics import median

import pikepdf
from pdfminer import utils

from .pdf_read import PageRead, ShowText

PAINT = {"S", "s", "f", "F", "f*", "B", "B*", "b", "b*", "n"}
PATH = {"m", "l", "c", "v", "y", "h", "re", "W", "W*"}
SHOW = {"Tj", "TJ", "'", '"'}
STEP = 0.5  # gaps are counted in halves of the letter size
WIDE = 0.6  # more than that can be a column, not a space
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
    frames: dict[tuple, tuple] = field(default_factory=dict)  # forms that get a wider frame

    def gone(self) -> dict[tuple, set[int]]:
        out: dict[tuple, set[int]] = defaultdict(set)
        for instruction, letter in self.labels:
            out[instruction].add(letter)
        return out


def _draws(holder) -> list[str]:
    """The names of the forms and pictures that a page or a form draws."""
    return list(dict.fromkeys(str(i.operands[0]) for i in pikepdf.parse_content_stream(holder, "Do") if len(i.operands)))


def forms_of(holder, resources=None, path=(), seen=()) -> Iterator[tuple[tuple, pikepdf.Stream]]:
    """Every form and picture a page draws, with the path of names that leads to it."""
    resources = holder.get("/Resources", resources)
    things = resources.get("/XObject") if resources is not None else None
    for name in _draws(holder) if things is not None else ():
        thing = things.get(name)
        if not isinstance(thing, pikepdf.Stream):
            continue
        here = (*path, name.lstrip("/"))
        yield here, thing
        if thing.get("/Subtype") == "/Form" and thing.objgen not in seen:
            yield from forms_of(thing, resources, here, (*seen, thing.objgen))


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
class _Row:
    chars: list
    matrix: tuple
    tracking: float  # the usual step between two letters, in letter sizes: more than nothing in S P A C E D titles
    has_spaces: bool  # some programs write no spaces, they only move

    @property
    def em(self) -> float:
        return self.chars[0].em or 1

    @property
    def start(self) -> float:
        return min((c.x0 for c in self.chars if not c.get_text().isspace()), default=self.chars[0].x0)

    @property
    def end(self) -> float:
        return max(c.x1 for c in self.chars)

    def is_space(self, width: float, spaces: int) -> bool:
        return (spaces > 0 or not self.has_spaces) and width > (0.12 + self.tracking) * self.em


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


def _plan_row(row: _Row, plan: PagePlan, aligned: bool) -> list[tuple[float, float]]:
    """Where everything in a line goes. Gives old and new places of the edges in it.

    A line that is centred, right-aligned or stretched to the margin shows how long it was before.
    So it starts on the nearest half letter size, and the spaces between its words get their usual width.
    """
    em, matrix = row.em, row.matrix
    step = STEP * em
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

    for number, (goes, chars, spaces) in enumerate(_units(row.chars, plan.labels)):
        start = chars[0].x0
        between = start - old_end
        if number == 0:
            new_start = start if aligned else round(start / step) * step
        elif row.is_space(between, len(spaces)):
            new_end = gap.end(step) if gap else new_end
            new_start = new_end + (SPACE + 2 * row.tracking) * em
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
        for path, form in forms_of(pdf.pages[number]):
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


class _Starts:
    """Where words start, to tell a column from a wide space: in a column many lines start at one place."""

    def __init__(self) -> None:
        self._lines: dict[tuple, set[int]] = defaultdict(set)

    def add(self, matrix: tuple, x: float, line: int) -> None:
        self._lines[matrix, round(x * 5)].add(line)

    def shared(self, matrix: tuple, x: float) -> bool:
        at = round(x * 5)
        return len(set().union(*(self._lines.get((matrix, near), ()) for near in (at - 1, at, at + 1)))) > 1


def _baselines(read: PageRead) -> Iterator[tuple[tuple, list]]:
    """Everything that stands on one line, from left to right. pdfminer cuts a line where the spaces in it are wide."""
    rows = [(block.matrix, [c for c in row if getattr(c, "place", None) and _is_level(c)]) for block in read.blocks for row in block.rows]
    held: tuple[tuple, list] | None = None
    for matrix, row in sorted(((m, r) for m, r in rows if r), key=lambda pair: (pair[0], -pair[1][0].matrix[5])):
        if held is not None and held[0] == matrix and abs(held[1][0].matrix[5] - row[0].matrix[5]) < 0.1 * row[0].em:
            held[1].extend(row)
            continue
        if held is not None:
            yield held
        held = matrix, row
    if held is not None:
        yield held


def _is_level(char) -> bool:
    """Letters on a slope are taken out, but nothing around them is set again and no box is drawn."""
    a, b = map(abs, char.matrix[:2])
    return min(a, b) <= 0.03 * max(a, b)


def _steps(chars: list) -> list[tuple[int, float, int]]:
    """For each visible letter behind another: where it is in the line, how far it stands off in letter sizes, and how many spaces are written between them."""
    steps, end, spaces = [], None, 0
    for at, char in enumerate(chars):
        if char.get_text().isspace():
            spaces += 1
            continue
        if end is not None:
            steps.append((at, (char.x0 - end) / (char.em or 1), spaces))
        end, spaces = max(char.x1, end or char.x1), 0
    return steps


def _rows(read: PageRead, labels: dict[Place, str], columns: bool = True) -> list[_Row]:
    """The lines of a page, cut between two columns. Without columns they are only cut where the space is very wide."""
    lines = [(matrix, sorted(chars, key=lambda c: c.x0)) for matrix, chars in _baselines(read)]
    starts = _Starts()
    measured = []
    for number, (matrix, chars) in enumerate(lines):
        steps = _steps(chars)
        has_spaces = any(spaces for _, _, spaces in steps)
        letters = [off for _, off, spaces in steps if not spaces]
        tracking = min(0.6, max(0.0, median(letters))) if letters else 0.0
        row = _Row(chars, matrix, tracking if tracking > 0.05 else 0.0, has_spaces)
        measured.append((row, steps))
        for at in [next((i for i, c in enumerate(chars) if not c.get_text().isspace()), 0), *(at for at, off, _ in steps if off > WIDE)]:
            starts.add(matrix, chars[at].x0, number)
    out = []
    for row, steps in measured:
        wide = [off for _, off, spaces in steps if row.is_space(off * row.em, spaces)]
        usual = median(wide) if wide else 0.0
        cuts = [0]
        for at, off, spaces in steps:
            before, char = row.chars[at - 1], row.chars[at]
            same_name = char.place in labels and labels[char.place] == labels.get(before.place)
            if off <= WIDE + 2 * row.tracking or (same_name and off <= 3):
                continue
            alone = len(wide) < 2 and char.place[0] != before.place[0]  # one instruction seldom writes two columns
            if off > 3 or not columns:
                cut = off > 3
            else:
                cut = off > 1.6 * usual or alone or spaces > 2 or (row.has_spaces and not spaces) or starts.shared(row.matrix, char.x0)
            if cut:
                cuts.append(at)
        out += [replace(row, chars=row.chars[a:b]) for a, b in zip(cuts, [*cuts[1:], None])]
    return out


def lines_in_pairs(read: PageRead) -> Iterator[tuple[str, list]]:
    """Each line with the one below it, and the letter behind each sign. Wide spaces can hide from pdfminer which words follow each other."""
    for columns in (True, False):
        yield from _in_pairs([(row, *_words(row)) for row in _rows(read, {}, columns)])


def _in_pairs(rows: list[tuple[_Row, str, list]]) -> Iterator[tuple[str, list]]:
    for number, (row, text, chars) in enumerate(rows):
        base = row.chars[0].matrix[5]
        for below, more, others in rows[number + 1 :]:
            down = base - below.chars[0].matrix[5]
            if below.matrix != row.matrix or down > 2.2 * row.em:
                break
            if down > 0.5 * row.em and below.start < row.end and row.start < below.end:
                yield f"{text} {more}", [*chars, None, *others]
                break


def _words(row: _Row) -> tuple[str, list]:
    text, chars, spaces = "", [], {at for at, off, written in _steps(row.chars) if row.is_space(off * row.em, written)}
    for at, char in enumerate(row.chars):
        if char.get_text().isspace():
            continue
        if at in spaces:
            text += " "
            chars.append(None)
        text += char.get_text()
        chars += [char] * len(char.get_text())
    return text, chars


def plan_gaps(read: PageRead, plan: PagePlan) -> None:
    rows = _rows(read, plan.labels)
    ends: dict[tuple, set[int]] = defaultdict(set)  # where the lines that start at one place end
    for row in rows:
        ends[row.matrix, round(row.start)].add(round(row.end))
    for row in rows:
        if any(c.place in plan.labels for c in row.chars):
            edges = _plan_row(row, plan, len(ends[row.matrix, round(row.start)] | {round(row.end)}) > 1)
            _plan_shapes(read, plan, row, edges)


def _across(box: tuple, matrix: tuple) -> tuple[float, float, float, float]:
    corners = [utils.apply_matrix_pt(matrix, (x, y)) for x in box[::2] for y in box[1::2]]
    return min(x for x, _ in corners), min(y for _, y in corners), max(x for x, _ in corners), max(y for _, y in corners)


def _plan_shapes(read: PageRead, plan: PagePlan, row: _Row, edges: list[tuple[float, float]]) -> None:
    """A line under a name, or a colour behind it, is as long as the name. It gets the new length."""
    em = row.em
    low, high = min(c.y0 for c in row.chars), max(c.y1 for c in row.chars)
    gone = [(c.x0, c.x1) for c in row.chars if c.place in plan.labels]
    page = inverse(read.matrix)

    def there(shape) -> tuple:
        return utils.mult_matrix(utils.mult_matrix(shape.matrix, page), row.matrix)

    def about_name(x0: float, x1: float, more: float) -> bool:
        return row.start - more * em <= x0 and x1 <= row.end + more * em and any(a < x1 and x0 < b for a, b in gone)

    def wider(x0: float, y0: float, x1: float, y1: float) -> tuple:
        step = STEP * em
        names = {plan.labels[c.place] for c in row.chars if c.place in plan.labels}
        return floor(x0 / step) * step - step, y0, ceil(x1 / step + 1 + len(names)) * step, y1

    for key, shape in read.shapes.items():
        way = there(shape)
        new = list(plan.shapes.get(key) or shape.parts)
        changed = False
        for at, part in enumerate(shape.parts):
            x0, y0, x1, y1 = _across(part, way)
            if shape.clip:
                # The line can be a little longer now.
                if y0 < (low + high) / 2 < y1 and y1 - y0 < high - low + 1.5 * em and about_name(x0, x1, 3):
                    new[at], changed = _across(wider(x0, y0, x1, y1), inverse(way)), True
                    continue
            fits = abs(x0 - row.start) < 0.6 * em and abs(x1 - row.end) < 0.6 * em
            if (shape.plain or shape.clip) and y0 < low and high < y1 and fits and about_name(x0, x1, 0.6):
                # A frame around several lines is as wide as the longest of them.
                new[at], changed = _across(wider(x0, y0, x1, y1), inverse(way)), True
            elif not shape.clip and low - 0.5 * em <= y0 and y1 <= high + 0.5 * em:
                (from_left, left), (from_right, right) = (min(edges, key=lambda e: abs(e[0] - x)) for x in (x0, x1))
                hugs = abs(from_left - x0) < 0.3 * em and abs(from_right - x1) < 0.3 * em  # it marks other words, and those can move too
                if not hugs and not about_name(x0, x1, 0.6):
                    continue
                new[at] = _across((left, y0, max(left, right), y1), inverse(way))
                changed = True
        if changed:
            plan.shapes[key] = new if shape.plain or shape.clip else []
    for path, shape in read.frames.items():
        way = there(shape)
        x0, y0, x1, y1 = _across(shape.parts[0], way)
        if y0 < high + 0.5 * em and low - 0.5 * em < y1 and about_name(x0, x1, 3):
            plan.frames[path] = _across(wider(x0, y0, x1, y1), inverse(way))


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
                clips = False
                while out and out[-1][1] in PATH:
                    clips |= out.pop()[1] in {"W", "W*"}
                out += [([_short(v) for v in (x0, y0, x1 - x0, y1 - y0)], "re") for x0, y0, x1, y1 in corners]
                operator = operator if corners else "n"
                if clips and corners:
                    out.append(([], "W"))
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
        drawn, changed = {path for path, _ in shows}, {path for path, _ in plan.shapes} | set(plan.frames)
        for path, form in forms_of(page):
            if form.get("/Subtype") != "/Form":
                continue
            # A form can be drawn in many places. The one that tells most about it counts.
            tells = (path in changed) + (path in drawn)
            if form.objgen not in forms or tells > forms[form.objgen][0]:
                forms[form.objgen] = (tells, form, number, path)
            if path in plan.frames:
                form.BBox = pikepdf.Array([round(v, 3) for v in plan.frames[path]])
        streams.append((page, rewrite(page, *_in_one(shows, plan, ()), codes)))
    streams += [(form, rewrite(form, *_in_one(reads[number].shows, plans[number], path), codes)) for _, form, number, path in forms.values()]
    pictures = {form.objgen for number in range(len(reads)) if number not in plans for _, form in forms_of(pdf.pages[number])}
    for form in pdf.objects:
        if isinstance(form, pikepdf.Stream) and form.get("/Subtype") == "/Form" and form.objgen not in forms and form.objgen not in pictures:
            streams.append((form, rewrite(form, {}, {}, {}, {}, codes)))  # nobody sees it, so its text goes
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
