"""The cells of a workbook, and working out its formulas.

Works out only what it is sure about. A formula with a function that is not in functions.py has no value here,
and neither has anything that builds on it. Excel works those out when it opens the file.
"""

from __future__ import annotations

from bisect import bisect_left, bisect_right
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field

from .formula import MAX_COLUMN, MAX_ROW, Call, Error, Name, Node, NotReadable, Place, Rows, Several, Sign, Sum, TablePart, Value, read

Cell = tuple[int, int, int]  # number of the sheet, row, column
MAX_LIST = 2_000_000  # cells that one formula may make a list of
MAX_FILL = 100_000  # and how many it may fill
_LONG = 5_000  # rows from which the empty end of a range is left out
MAX_STEPS = 20_000_000  # cells read for all formulas together


class Unknown(Exception):
    """Nothing here can work this out."""


class Problem(Exception):
    """The formula gives an error, like #DIV/0!"""

    def __init__(self, code: str) -> None:
        super().__init__(code)
        self.error = Error(code)


NA, DIV0, BAD_VALUE, BAD_REF, BAD_NAME, BAD_NUMBER = "#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!"


@dataclass(frozen=True)
class Formula:
    text: str
    # A formula that is shared by a row of cells is written for the first of them.
    moved: tuple[int, int] = (0, 0)
    # The cells an array formula fills, from its own cell on.
    fills: tuple[int, int, int, int] | None = None


@dataclass
class Table:
    name: str
    sheet: int
    area: tuple[int, int, int, int]
    columns: list[str]
    header: int = 1
    totals: int = 0


@dataclass
class Sheet:
    name: str
    values: dict[tuple[int, int], object] = field(default_factory=dict)  # typed in: numbers, texts, TRUE and FALSE
    formulas: dict[tuple[int, int], Formula] = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)


@dataclass(frozen=True)
class Area:
    """Cells on one sheet."""

    sheet: int
    row1: int
    column1: int
    row2: int
    column2: int

    @property
    def height(self) -> int:
        return self.row2 - self.row1 + 1

    @property
    def width(self) -> int:
        return self.column2 - self.column1 + 1


class Grid:
    """A list of rows that a formula made on the way."""

    def __init__(self, rows: list[list[object]]) -> None:
        self.rows = rows


@dataclass(frozen=True)
class At:
    """Which cell a formula stands in, and how far it was copied from the cell it was written for."""

    sheet: int
    row: int
    column: int
    moved: tuple[int, int] = (0, 0)


class Book:
    def __init__(self, sheets: list[Sheet], names: dict[tuple[int | None, str], str] | None = None, tables: list[Table] | None = None, starts_1904: bool = False) -> None:
        self.sheets = sheets
        self.names = {(sheet, name.casefold()): text for (sheet, name), text in (names or {}).items()}
        self.tables = {table.name.casefold(): table for table in tables or []}
        self.starts_1904 = starts_1904
        self.order: list[Cell] | None = None  # every formula after the ones it reads, once somebody asked
        self.by_name = {sheet.name.casefold(): i for i, sheet in enumerate(sheets)}
        # For each sheet and column, its rows with something in them.
        self._filled: list[dict[int, list[int]]] = []
        self._spilled: dict[Cell, Cell] = {}  # a cell that an array formula fills, and the cell of that formula
        for i, sheet in enumerate(sheets):
            columns: dict[int, set[int]] = {}
            for row, column in [*sheet.values, *sheet.formulas]:
                columns.setdefault(column, set()).add(row)
            for (row, column), formula in sheet.formulas.items():
                if formula.fills:
                    r1, c1, r2, c2 = formula.fills
                    if (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_FILL:
                        continue
                    for r in range(r1, r2 + 1):
                        for c in range(c1, c2 + 1):
                            if (r, c) != (row, column):
                                self._spilled[i, r, c] = (i, row, column)
                                columns.setdefault(c, set()).add(r)
            self._filled.append({column: sorted(rows) for column, rows in columns.items()})

    # --- finding cells ---------------------------------------------------------------------------------

    def used(self, sheet: int) -> tuple[int, int]:
        filled = self._filled[sheet]
        return max((rows[-1] for rows in filled.values()), default=0), max(filled, default=0)

    def cells(self, area: Area) -> Iterator[Cell]:
        """The cells of an area that hold something, row by row."""
        filled = self._filled[area.sheet]
        if area.width == 1:
            rows = filled.get(area.column1, [])
            for row in rows[bisect_left(rows, area.row1) : bisect_right(rows, area.row2)]:
                yield area.sheet, row, area.column1
            return
        found = []
        for column in range(area.column1, area.column2 + 1) if area.width < len(filled) else filled:
            if area.column1 <= column <= area.column2:
                rows = filled.get(column, [])
                found += [(row, column) for row in rows[bisect_left(rows, area.row1) : bisect_right(rows, area.row2)]]
        for row, column in sorted(found):
            yield area.sheet, row, column

    def trimmed(self, area: Area) -> Area:
        """A whole column has a million cells, and nearly all of them are empty."""
        if area.height < _LONG and area.column2 < MAX_COLUMN:
            return area
        rows, columns = self.used(area.sheet)
        return Area(area.sheet, area.row1, area.column1, max(area.row1, min(area.row2, rows)), max(area.column1, min(area.column2, columns)))

    def areas(self, place: Place, at: At) -> list[Area]:
        if place.sheet is None:
            sheets = [at.sheet]
        else:
            first = self.by_name.get(place.sheet.casefold())
            last = self.by_name.get(place.last_sheet.casefold()) if place.last_sheet else first
            if first is None or last is None:
                raise Problem(BAD_REF)
            sheets = list(range(min(first, last), max(first, last) + 1))
        down, right = at.moved
        r1, c1, r2, c2 = place.row1, place.column1, place.row2, place.column2
        if down or right:
            r1, r2 = (r if fixed else (r + down - 1) % MAX_ROW + 1 for r, fixed in ((r1, place.fixed[0]), (r2, place.fixed[2])))
            c1, c2 = (c if fixed else (c + right - 1) % MAX_COLUMN + 1 for c, fixed in ((c1, place.fixed[1]), (c2, place.fixed[3])))
            r1, r2, c1, c2 = min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)
        return [Area(sheet, r1, c1, r2, c2) for sheet in sheets]

    def table_area(self, part: TablePart, at: At) -> Area:
        """Sales[Amount], Sales[@Amount], Sales[[#Totals],[Amount]]"""
        if part.table is None:
            table = next((t for t in self.tables.values() if t.sheet == at.sheet and t.area[0] <= at.row <= t.area[2] and t.area[1] <= at.column <= t.area[3]), None)
        else:
            table = self.tables.get(part.table.casefold())
        if table is None:
            raise Problem(BAD_REF)
        special, first, last = table_words(part.part)
        r1, c1, r2, c2 = table.area
        body = r1 + table.header, r2 - table.totals
        rows = {"#data": body, "": body, "#all": (r1, r2), "#headers": (r1, r1), "#totals": (r2, r2), "#this row": (at.row, at.row), "#headers#data": (r1, body[1]), "#data#totals": (body[0], r2)}.get(special)
        if rows is None or (special == "#totals" and not table.totals) or (special == "#headers" and not table.header):
            raise Problem(BAD_REF)
        columns = [name.casefold() for name in table.columns]
        try:
            if first:
                c1, c2 = table.area[1] + columns.index(first.casefold()), table.area[1] + columns.index((last or first).casefold())
        except ValueError:
            raise Problem(BAD_REF) from None
        return Area(table.sheet, rows[0], c1, rows[1], c2)

    def named(self, name: Name, at: At) -> str | None:
        sheet = at.sheet if name.sheet is None else self.by_name.get(name.sheet.casefold())
        return self.names.get((sheet, name.name.casefold()), self.names.get((None, name.name.casefold())))


def table_words(part: str) -> tuple[str, str, str]:
    """'[[#This Row],[Amount]]' in pieces: the part of the table, the first column, the last column."""
    inside = part[1:-1].strip()
    if inside.startswith("@"):
        special, inside = "#this row", inside[1:].strip()
    else:
        special = ""
    words = []
    if "[" in inside.replace("'[", ""):
        at = 0
        while at < len(inside):
            if inside[at] == "[":
                end = at + 1
                while end < len(inside) and inside[end] != "]":
                    end += 2 if inside[end] == "'" else 1
                words.append(inside[at + 1 : end])
                at = end
            at += 1
    elif inside:
        words = [inside]
    columns = []
    for word in words:
        if word.startswith("#"):
            special += word.casefold()
        else:
            columns.append(plain_column(word))
    if len(columns) > 2:
        raise NotReadable("more columns than two ends")
    return special, columns[0] if columns else "", columns[1] if len(columns) > 1 else ""


def plain_column(word: str) -> str:
    """A ' in front of a sign says that the sign belongs to the name."""
    out, at = "", 0
    while at < len(word):
        if word[at] == "'" and at + 1 < len(word):
            at += 1
        out += word[at]
        at += 1
    return out


def table_column(name: str) -> str:
    return "".join("'" + c if c in "[]#'" else c for c in name)


# --- what a formula reads directly ---------------------------------------------------------------------


def places_in(node: Node | None) -> Iterator[Node]:
    if isinstance(node, Place | Name | TablePart):
        yield node
    for part in parts_of(node):
        yield from places_in(part)


def parts_of(node: Node | None) -> tuple:
    if isinstance(node, Call):
        return node.args
    if isinstance(node, Sum):
        return node.left, node.right
    if isinstance(node, Sign):
        return (node.inner,)
    if isinstance(node, Several):
        return node.places
    if isinstance(node, Rows):
        return tuple(cell for row in node.rows for cell in row)
    return ()


class Values:
    """What every cell of a book shows, worked out once and kept."""

    def __init__(self, book: Book, functions: dict[str, Callable], changed: dict[Cell, object] | None = None, texts: Callable[[str], str] | None = None) -> None:
        self.book = book
        self.functions = functions
        self.changed = changed or {}  # other numbers in the place of typed ones
        self.texts = texts  # what a text that is typed into a formula reads now
        self._done: dict[Cell, object] = {}
        self._spill: dict[Cell, Grid] = {}
        self._busy: set[Cell] = set()
        self.decisions: dict[Cell, list[object]] = {}  # which way each comparison went
        self.steps = 0

    # --- cells -----------------------------------------------------------------------------------------

    def run(self) -> None:
        """Works out every formula. A long chain is taken from its start, so that no formula waits for ten thousand others."""
        for cell in self.order():
            try:
                self.cell(cell)
            except (Unknown, Problem):
                pass

    def order(self) -> list[Cell]:
        """Every formula after the ones it reads."""
        if self.book.order is None:
            self.book.order = self._order()
        return self.book.order

    def _order(self) -> list[Cell]:
        formulas = {(i, row, column) for i, sheet in enumerate(self.book.sheets) for row, column in sheet.formulas}
        done: set[Cell] = set()
        out: list[Cell] = []
        for start in sorted(formulas):
            stack = [(start, None)]
            while stack:
                cell, rest = stack.pop()
                if rest is None:
                    if cell in done:
                        continue
                    done.add(cell)
                    rest = iter(self._reads(cell, formulas))
                for other in rest:
                    if other not in done:
                        stack += [(cell, rest), (other, None)]
                        break
                else:
                    out.append(cell)
        return out

    def _reads(self, cell: Cell, formulas: set[Cell]) -> list[Cell]:
        found = []
        for area in self.areas_read(cell):
            for other in self.book.cells(area):
                other = self.book._spilled.get(other, other)
                if other in formulas:
                    found.append(other)
        return found

    def areas_read(self, cell: Cell) -> list[Area]:
        formula = self.book.sheets[cell[0]].formulas[cell[1:]]
        out: list[Area] = []
        try:
            self._areas(read(formula.text), At(*cell, formula.moved), out, 0)
        except (NotReadable, RecursionError):
            pass
        return out

    def readers(self, cells: set[Cell]) -> set[Cell]:
        """These cells, and every formula that builds on one of them."""
        out, filled_by = set(cells), self.book._spilled
        for cell in self.order() if out else ():
            if cell not in out and any(other in out or filled_by.get(other) in out for area in self.areas_read(cell) for other in self.book.cells(area)):
                out.add(cell)
        return out

    def _areas(self, node: Node, at: At, out: list[Area], depth: int) -> None:
        for place in places_in(node):
            try:
                if isinstance(place, Place):
                    out += self.book.areas(place, at)
                elif isinstance(place, TablePart):
                    out.append(self.book.table_area(place, at))
                elif depth < 8 and (text := self.book.named(place, at)) is not None:
                    self._areas(read(text), At(at.sheet, at.row, at.column), out, depth + 1)
            except (Problem, NotReadable):
                pass

    def cell(self, cell: Cell) -> object:
        """What a cell shows: a number, a text, TRUE, FALSE, an Error, or None when it is empty."""
        if cell in self.changed:
            return self.changed[cell]
        sheet, row, column = cell
        held = self.book.sheets[sheet]
        if (row, column) not in held.formulas:
            owner = self.book._spilled.get(cell)
            if owner is None:
                return held.values.get((row, column))
            self.cell(owner)
            rows = self._spill[owner].rows if owner in self._spill else [[self._done[owner]]]
            return _pick(rows, row - owner[1], column - owner[2])
        if cell in self._done:
            value = self._done[cell]
            if value is Unknown:
                raise Unknown
            return value
        if cell in self._busy or len(self._busy) > 150:
            raise Unknown  # it reads itself, or through a very long chain
        self._busy.add(cell)
        try:
            value = self._work_out(cell, held.formulas[row, column])
        except Problem as problem:
            value = problem.error
        except (Unknown, NotReadable, RecursionError):
            value = Unknown
        except (OverflowError, ValueError, ArithmeticError):
            value = Error(BAD_NUMBER)
        finally:
            self._busy.discard(cell)
        self._done[cell] = value
        if value is Unknown:
            raise Unknown
        return value

    def known(self, cell: Cell) -> tuple[bool, object]:
        try:
            return True, self.cell(cell)
        except Unknown:
            return False, None

    def _work_out(self, cell: Cell, formula: Formula) -> object:
        at = At(*cell, formula.moved)
        value = self.value(read(formula.text), at)
        if isinstance(value, Area) and (value.height > 1 or value.width > 1):
            value = Grid(self.rows(value)) if formula.fills else self._crossing(value, at)
        if isinstance(value, list):
            raise Unknown
        if isinstance(value, Grid):
            if formula.fills:
                self._spill[cell] = value
            elif len(value.rows) > 1 or len(value.rows[0]) > 1:
                raise Unknown
            value = value.rows[0][0]
        value = self.single(value)
        return 0.0 if value is None else value

    def _crossing(self, area: Area, at: At) -> object:
        """=A:A in row 5 of an old workbook means A5."""
        if area.width == 1 and area.row1 <= at.row <= area.row2:
            return self.cell((area.sheet, at.row, area.column1))
        if area.height == 1 and area.column1 <= at.column <= area.column2:
            return self.cell((area.sheet, area.row1, at.column))
        raise Unknown

    # --- parts of a formula ----------------------------------------------------------------------------

    def value(self, node: Node | None, at: At) -> object:
        """A single value, an Area, a Grid, or a list of areas."""
        if node is None:
            return None
        if isinstance(node, Value):
            if isinstance(node.value, str) and self.texts:
                return self.texts(node.value)
            return node.value
        if isinstance(node, Place):
            areas = self.book.areas(node, at)
            return areas[0] if len(areas) == 1 else areas
        if isinstance(node, TablePart):
            return self.book.table_area(node, at)
        if isinstance(node, Name):
            text = self.book.named(node, at)
            if text is None:
                raise Unknown
            return self.value(read(text), At(at.sheet, at.row, at.column))
        if isinstance(node, Several):
            return [area for place in node.places for area in self.areas_of(place, at)]
        if isinstance(node, Rows):
            return Grid([[self.value(cell, at) for cell in row] for row in node.rows])
        if isinstance(node, Sign):
            inner = self.value(node.inner, at)
            return self.each(lambda v: -number(v) if node.sign == "-" else number(v) / 100, inner)
        if isinstance(node, Sum):
            return self._two_sides(node, at)
        if isinstance(node, Call):
            function = self.functions.get(node.name)
            if function is None:
                raise Unknown
            return function(self, at, node.args)
        raise Unknown

    def areas_of(self, node: Node | None, at: At) -> list[Area]:
        value = self.value(node, at)
        if isinstance(value, Area):
            return [value]
        if isinstance(value, list):
            return value
        raise Problem(BAD_VALUE)

    def _two_sides(self, node: Sum, at: At) -> object:
        left, right = self.value(node.left, at), self.value(node.right, at)
        if node.sign in {"=", "<", ">", "<=", ">=", "<>"}:
            out = self.each(lambda a, b: compare(node.sign, a, b), left, right)
            kept = self.decisions.setdefault((at.sheet, at.row, at.column), [])
            kept.append(out if not isinstance(out, Grid) else tuple(map(tuple, out.rows)))
            return out
        return self.each(_SIGNS[node.sign], left, right)

    def rows(self, value: object) -> list[list[object]]:
        """Any value as rows of single values."""
        if isinstance(value, Grid):
            return value.rows
        if isinstance(value, Area):
            area = self.book.trimmed(value)
            self._count(area.height * area.width)
            return [[self.cell((area.sheet, r, c)) for c in range(area.column1, area.column2 + 1)] for r in range(area.row1, area.row2 + 1)]
        if isinstance(value, list):
            raise Unknown
        return [[value]]

    def _count(self, cells: int) -> None:
        self.steps += cells
        if cells > MAX_LIST or self.steps > MAX_STEPS:
            raise Unknown

    def filled(self, value: object) -> Iterator[tuple[Cell | None, object]]:
        """Every value that is there, with its cell. Empty cells are left out."""
        for one in value if isinstance(value, list) else [value]:
            if isinstance(one, Area):
                count = 0
                for cell in self.book.cells(one):
                    count += 1
                    yield cell, self.cell(cell)
                self._count(count)
            elif isinstance(one, Grid):
                for row in one.rows:
                    for item in row:
                        yield None, item
            else:
                yield None, one

    def single(self, value: object) -> object:
        """One value. An area with one cell counts as its cell."""
        if isinstance(value, Area):
            if value.height > 1 or value.width > 1:
                raise Unknown
            return self.cell((value.sheet, value.row1, value.column1))
        if isinstance(value, Grid):
            if len(value.rows) == 1 and len(value.rows[0]) == 1:
                return value.rows[0][0]
            raise Unknown
        if isinstance(value, list):
            raise Unknown
        return value

    def each(self, change: Callable, *values: object) -> object:
        """change(a, b) for two single values, or for each pair when one side is a list."""
        if not any(isinstance(v, Grid) or (isinstance(v, Area) and (v.height > 1 or v.width > 1)) for v in values):
            return _raised(change, *(self.single(v) for v in values))
        lists = [self.rows(v) for v in values]
        height, width = max(len(rows) for rows in lists), max(len(rows[0]) for rows in lists)
        self._count(height * width)
        return Grid([[_kept(change, *(_pick(rows, r, c) for rows in lists)) for c in range(width)] for r in range(height)])


def _pick(rows: list[list[object]], row: int, column: int) -> object:
    """A list with one row or one column counts for all of them."""
    row, column = 0 if len(rows) == 1 else row, 0 if len(rows[0]) == 1 else column
    return rows[row][column] if row < len(rows) and column < len(rows[row]) else Error(NA)


def _raised(change: Callable, *values: object) -> object:
    for value in values:
        if isinstance(value, Error):
            raise Problem(value.code)
    return change(*values)


def _kept(change: Callable, *values: object) -> object:
    """In a list an error stays in its place."""
    try:
        return _raised(change, *values)
    except Problem as problem:
        return problem.error


# --- single values --------------------------------------------------------------------------------------


def number(value: object) -> float:
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, int | float):
        return float(value)
    if isinstance(value, Error):
        raise Problem(value.code)
    if isinstance(value, str):
        try:
            return float(value.strip().replace(",", "") if value.strip() else "x")
        except ValueError:
            raise Problem(BAD_VALUE) from None
    raise Unknown


def text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, Error):
        raise Problem(value.code)
    if isinstance(value, int | float):
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return f"{value:.15g}" if abs(value) >= 1e-4 else repr(value).upper()
    if isinstance(value, str):
        return value
    raise Unknown


def truth(value: object) -> bool:
    if isinstance(value, str):
        if value.upper() in {"TRUE", "FALSE"}:
            return value.upper() == "TRUE"
        raise Problem(BAD_VALUE)
    return number(value) != 0


def _rank(value: object) -> int:
    return 2 if isinstance(value, bool) else 1 if isinstance(value, str) else 0


def compare(sign: str, a: object, b: object) -> bool:
    if a is None:
        a = "" if isinstance(b, str) else False if isinstance(b, bool) else 0.0
    if b is None:
        b = "" if isinstance(a, str) else False if isinstance(a, bool) else 0.0
    left, right = ((_rank(v), v.casefold() if isinstance(v, str) else v if isinstance(v, bool) else round_15(v)) for v in (a, b))
    return {"=": left == right, "<>": left != right, "<": left < right, ">": left > right, "<=": left <= right, ">=": left >= right}[sign]


def round_15(value: float) -> float:
    """Excel compares 15 digits, so 0.1+0.2 is 0.3."""
    return float(f"{value:.15g}")


def _power(a: object, b: object) -> float:
    base, exponent = number(a), number(b)
    if base == 0 and exponent <= 0:
        raise Problem(BAD_NUMBER if exponent == 0 else DIV0)
    if base < 0 and exponent != int(exponent):
        raise Problem(BAD_NUMBER)
    return base**exponent


def divide(a: object, b: object) -> float:
    top, bottom = number(a), number(b)
    if bottom == 0:
        raise Problem(DIV0)
    return top / bottom


def _near_zero(result: float, *sides: float) -> float:
    """Excel shows 0 for 1.1-1-0.1, and so do rules that look for 0."""
    return 0.0 if result and abs(result) < 1e-15 * max(map(abs, sides)) else result


def _plus(a: object, b: object) -> float:
    x, y = number(a), number(b)
    return _near_zero(x + y, x, y)


def _minus(a: object, b: object) -> float:
    x, y = number(a), number(b)
    return _near_zero(x - y, x, y)


_SIGNS: dict[str, Callable] = {
    "+": _plus,
    "-": _minus,
    "*": lambda a, b: number(a) * number(b),
    "/": divide,
    "^": _power,
    "&": lambda a, b: text(a) + text(b),
}
