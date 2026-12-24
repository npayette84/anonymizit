"""What a pivot table shows, worked out from the lines of its source.

Each cell with a number becomes a formula over the cells it was made from, like SUM(Data!D2:D5,Data!D9). So it moves with
them, and gaps between two such cells can stay. A formula that does not give the number that was shown is never used:
then the table was built in a way that is not known here, or its source changed since.
"""

from __future__ import annotations

import datetime
import math
import re
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field

from .book import Area, text
from .formula import Error, address, quote_sheet
from .functions import FUNCTIONS

VALUES = -2  # stands for a field where the names of the data fields are listed
MOST_LINES = 200_000  # of a source
MOST_CELLS = 100_000  # of a pivot table
MOST_LEVELS = 60  # of fields in front of its lines, or above its columns
# For all pivot tables of a workbook together: pieces of columns in their formulas, lines that are looked at, and items in their lists.
MOST = {"places": 300_000, "steps": 10_000_000, "items": 400_000}

ELSEWHERE = "their data is not in a range or a table of this workbook"
KIND = "they are built in a way that is not known here"
STALE = "what they show does not follow from their data. Refresh them in Excel, save the file and run anonymizit again"
LARGE = "they are too large"
SOURCE = "a formula in their source cannot be worked out here"
UNSEEN = "a slicer or a filter that nobody sees chose what they show"
MOVED = "their lines would stand in another order after the next refresh, now that names and numbers changed"
ALIKE = "their items or names are not the same ones any more, now that names and numbers changed"

AGGREGATES = {"sum": "SUM", "count": "COUNTA", "average": "AVERAGE", "max": "MAX", "min": "MIN", "product": "PRODUCT", "countNums": "COUNT", "stdDev": "STDEV", "stdDevp": "STDEVP", "var": "VAR", "varp": "VARP"}
# A line of subtotals can have a function of its own. There the format has other names for them.
SUBTOTALS = {"sum": "SUM", "countA": "COUNTA", "avg": "AVERAGE", "max": "MAX", "min": "MIN", "product": "PRODUCT", "count": "COUNT", "stdDev": "STDEV", "stdDevP": "STDEVP", "var": "VAR", "varP": "VARP"}
SHARES = {"percentOfTotal", "percentOfRow", "percentOfCol"}
_WORD = re.compile(r"\s*(?:'(?P<quoted>(?:[^']|'')+)'|(?P<word>[^\W\d]\w*)(?P<call>\s*\()?|(?P<sign><=|>=|<>|[-+*/^=<>%(),]|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?))\s*")
_MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()


class NotKnown(Exception):
    """This table cannot be kept. The message says why, and goes into the report."""


class Budget:
    """A file cannot make this run for hours."""

    def __init__(self) -> None:
        self._spent = dict.fromkeys(MOST, 0)

    def spend(self, what: str, amount: int) -> None:
        self._spent[what] += amount
        if self._spent[what] > MOST[what]:
            raise NotKnown(LARGE)


def is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def key_of(value: object, dates: bool = False) -> tuple:
    """Two cells with the same key are one item. Excel does not look at capitals."""
    if value is None:
        return ("blank",)
    if isinstance(value, bool):
        return "truth", value
    if isinstance(value, str):
        return "text", value.casefold()
    if isinstance(value, Error):
        return "error", value.code
    return "number", round(value * 86_400) if dates else float(f"{value:.15g}")


# --- the source ------------------------------------------------------------------------------------------


@dataclass
class Grouping:
    """Items that stand for several values: months, or 0 to 99, or a few customers that somebody put together."""

    by: str  # list, range, years, quarters, months or days
    captions: list[str]
    members: list[int] = field(default_factory=list)  # for a list: the group of each item of the field below
    start: float = 0.0
    end: float = 0.0
    step: float = 1.0
    automatic: tuple[bool, bool] = (True, True)  # start and end come from the data
    _years: dict[str, int] | None = field(default=None, init=False)

    def place(self, value: object, starts_1904: bool) -> int:
        """Which group a value belongs to. The first and the last stand for what is outside."""
        last = len(self.captions) - 1
        if not is_number(value):
            if value is None:
                return 0
            raise NotKnown(KIND)
        if value < self.start:
            return 0
        if self.by == "range":
            if value > self.end:
                return last
            return min(int((value - self.start) // self.step) + 1, last - 1)
        day = day_of(value, starts_1904)
        if self.by == "years":
            if self._years is None:
                self._years = {caption: i for i, caption in enumerate(self.captions)}
            if str(day.year) not in self._years:
                raise NotKnown(STALE)
            return self._years[str(day.year)]
        return {"months": day.month, "quarters": (day.month + 2) // 3, "days": (datetime.date(2000, day.month, day.day) - datetime.date(2000, 1, 1)).days + 1}[self.by]

    def usual(self, number: int, starts_1904: bool) -> str:
        """What Excel itself calls a group. For those that nobody sees, because their old name could say something."""
        last = len(self.captions) - 1
        if number in {0, last}:
            edge = self.start if number == 0 else self.end
            shown = _plain(edge) if self.by == "range" else "{0.month}/{0.day}/{0.year}".format(day_of(edge, starts_1904))
            return ("<" if number == 0 else ">") + shown
        if self.by == "range":
            low = self.start + (number - 1) * self.step
            return f"{_plain(low)}-{_plain(low + self.step - (1 if self.step == int(self.step) and self.start == int(self.start) else 0))}"
        if self.by == "years":
            return self.captions[number] if re.fullmatch(r"\d{4}", self.captions[number]) else str(number)
        if self.by == "days":
            day = datetime.date(2000, 1, 1) + datetime.timedelta(days=number - 1)
            return f"{day.day}-{_MONTHS[day.month - 1]}"
        return _MONTHS[number - 1] if self.by == "months" else f"Qtr{number}"


def day_of(value: float, starts_1904: bool) -> datetime.datetime:
    start = datetime.datetime(1904, 1, 1) if starts_1904 else datetime.datetime(1899, 12, 30)
    try:
        return start + datetime.timedelta(seconds=round(value * 86_400))
    except OverflowError:
        raise NotKnown(KIND) from None


def _plain(value: float) -> str:
    return f"{value:.15g}"


@dataclass
class Field:
    name: str
    column: int | None = None  # of the sheet, for a field that is a column of the source
    items: list[object] = field(default_factory=list)  # the values in it, each once
    dates: bool = False
    base: int | None = None  # the field whose items are put together here
    parent: int | None = None  # the field with the largest groups of this one
    group: Grouping | None = None
    formula: str | None = None  # a calculated field


class Cache:
    """The source of one or more pivot tables, and which item each of its lines has in each field."""

    def __init__(self, fields: list[Field], area: Area, last: int, read: Callable[[int, int], object], starts_1904: bool, budget: Budget) -> None:
        self.fields, self.area, self.starts_1904, self.budget = fields, area, starts_1904, budget
        last = max(area.row1, min(area.row2, last))
        # A source of whole columns goes on below the last line. All those empty lines are one.
        self.lines = range(area.row1 + 1, last + 1 + (area.row2 > last))
        if len(self.lines) > MOST_LINES:
            raise NotKnown(LARGE)
        self.read = read
        self._places: dict[tuple[int, bool], list[int]] = {}
        self._first: dict[int, dict[int, int]] = {}
        self._words: dict[int, list[tuple[str, int | None]]] = {}
        self._names: dict[str, int] | None = None

    def words(self, field: int) -> list[tuple[str, int | None]]:
        """The formula of a calculated field in pieces. It is asked for with every cell, and read once."""
        if self._names is None:
            self.budget.spend("steps", len(self.fields))
            self._names = {one.name.casefold(): i for i, one in enumerate(self.fields)}
        if field not in self._words:
            self._words[field] = formula_words(self.fields[field].formula, self.fields, self._names)
        return self._words[field]

    def value(self, line: int, field: int) -> object:
        column = self.fields[field].column
        if column is None:
            raise NotKnown(KIND)
        return self.read(line, column)

    def items(self, field: int) -> list:
        group = self.fields[field].group
        return group.captions if group else self.fields[field].items

    def places(self, field: int, grouped: bool = True) -> list[int]:
        """For each line, which item of the field it has. grouped=False asks for the value, also where the field shows groups."""
        if (field, grouped) not in self._places:
            self.budget.spend("steps", len(self.lines))
            self._places[field, grouped] = self._look_up(field, grouped)
        return self._places[field, grouped]

    def _look_up(self, number: int, grouped: bool) -> list[int]:
        one = self.fields[number]
        if one.group and grouped:
            base = number if one.base is None else one.base
            if one.group.by == "list":
                if self.fields[base].base is not None:
                    raise NotKnown(KIND)  # groups of groups
                return [one.group.members[place] for place in self.places(base, False)]
            return [one.group.place(self.value(line, base), self.starts_1904) for line in self.lines]
        known = {key_of(item, one.dates): place for place, item in enumerate(one.items)}
        try:
            return [known[key_of(self.value(line, number), one.dates)] for line in self.lines]
        except KeyError:
            raise NotKnown(STALE) from None

    def first(self, field: int, item: int) -> int | None:
        """A line that has this item."""
        if field not in self._first:
            self._first[field] = dict(reversed(list(zip(self.places(field), self.lines))))
        return self._first[field].get(item)


# --- the table ----------------------------------------------------------------------------------------------


@dataclass(frozen=True)
class Line:
    """A row or a column of the table, and which lines of the source it stands for."""

    kind: str  # data, default, a function, grand or blank
    items: tuple[tuple[int, int], ...]  # field and item, from the outer field to the inner one
    data: int = 0  # which data field

    @property
    def key(self) -> tuple[int, ...]:
        return tuple(item for field, item in self.items if field != VALUES) if self.kind != "grand" else ()


@dataclass(frozen=True)
class Data:
    name: str
    field: int
    function: str
    share: str | None = None


@dataclass(frozen=True)
class Shown:
    """What a cell shows: a formula with \\0 in the place of the sheet, and words around it for the name of a subtotal."""

    formula: str
    before: str = ""
    after: str = ""

    def written(self, sheet: str, clean: Callable[[str], str] = str) -> str:
        words = ['"' + clean(part).replace('"', '""') + '"' if part else "" for part in (self.before, self.after)]
        return "&".join(part for part in (words[0], self.formula.replace("\0", quote_sheet(sheet)), words[1]) if part)


@dataclass(eq=False)
class Table:
    cache: Cache
    sheet: int
    top: int
    left: int
    row_start: int  # lines of heads above the numbers
    column_start: int  # columns of labels in front of them
    row_fields: list[int]
    column_fields: list[int]
    rows: list[Line]
    columns: list[Line]
    data: list[Data]
    names: dict[int, str] = field(default_factory=dict)  # fields that somebody gave another name here
    captions: dict[tuple[int, int], str] = field(default_factory=dict)  # and items
    hidden: dict[int, set[int]] = field(default_factory=dict)
    closed: set[tuple[int, int]] = field(default_factory=set)  # items whose lines below are folded away
    order: dict[int, list[int]] = field(default_factory=dict)  # the items of each field from first to last
    sorts: dict[int, tuple[str, int]] = field(default_factory=dict)  # up or down, and by the name (0) or by a data field (1 and more)
    pages: dict[int, int | None] = field(default_factory=dict)  # filters above the table, and the one item that is chosen
    page_area: tuple[int, int, int, int] = (0, 0, -1, -1)
    missing: str = ""  # what stands in an empty cell

    @property
    def bottom(self) -> int:
        return self.top + self.row_start + len(self.rows) - 1

    @property
    def right(self) -> int:
        return self.left + self.column_start + len(self.columns) - 1

    def holds(self, row: int, column: int) -> bool:
        r1, c1, r2, c2 = self.page_area
        return (self.top <= row <= self.bottom and self.left <= column <= self.right) or (r1 <= row <= r2 and c1 <= column <= c2)

    def on_axis(self) -> list[int]:
        """The fields whose items are shown or chosen from."""
        return list(dict.fromkeys([f for f in [*self.row_fields, *self.column_fields] if f != VALUES] + list(self.pages)))

    # --- which lines of the source a cell stands for ----------------------------------------------------------

    def _lines_by_key(self) -> dict[tuple, list[int]]:
        cache = self.cache
        axes = [[f for f in fields if f != VALUES] for fields in (self.row_fields, self.column_fields)]
        depths = [sorted({len(line.key) for line in lines} | {0}) for lines in (self.rows, self.columns)]
        cache.budget.spend("steps", len(cache.lines) * (len(depths[0]) * len(depths[1]) + len(self.hidden) + len(self.pages) + 1))
        places = [[cache.places(f) for f in fields] for fields in axes]
        kept = [(cache.places(f), hidden) for f, hidden in self.hidden.items() if hidden]
        chosen = [(cache.places(f), item) for f, item in self.pages.items() if item is not None]
        wanted = [{line.key for line in lines} | {()} for lines in (self.rows, self.columns)]
        out: dict[tuple, list[int]] = {}
        for i, line in enumerate(cache.lines):
            if any(items[i] in hidden for items, hidden in kept) or any(items[i] != item for items, item in chosen):
                continue
            if any(self._deepest(fields, items, i) not in some for fields, items, some in zip(axes, places, wanted)):
                raise NotKnown(STALE)  # a refresh would add a line
            keys = [[key for depth in found if (key := tuple(items[i] for items in columns[:depth])) in some] for columns, found, some in zip(places, depths, wanted)]
            for row in keys[0]:
                for column in keys[1]:
                    out.setdefault((row, column), []).append(line)
        return out

    def _deepest(self, fields: list[int], places: list[list[int]], line: int) -> tuple[int, ...]:
        """The innermost row, or column, that has to show this line of the source."""
        key: tuple[int, ...] = ()
        for f, items in zip(fields, places):
            key += (items[line],)
            if (f, items[line]) in self.closed:
                break
        return key

    def _columns_of(self, data: Data) -> list[int]:
        """The columns of the source that a data field reads."""
        one = self.cache.fields[data.field]
        if one.formula is None:
            if one.column is None:
                raise NotKnown(KIND)
            return [one.column]
        return [self.cache.fields[f].column for f in sorted({f for _, f in self.cache.words(data.field) if f is not None})]

    def _worked_out(self, data: Data, lines: list[int], kind: str) -> str:
        """The formula for these lines of the source."""
        runs = _runs(lines)
        one = self.cache.fields[data.field]

        def places(column: int) -> str:
            self.cache.budget.spend("places", len(runs))
            return ",".join(f"\0{address(a, column)}" + (f":{address(b, column)}" if b > a else "") for a, b in runs)

        if one.formula is None:
            return f"{SUBTOTALS.get(kind) or AGGREGATES[data.function]}({places(one.column)})"
        words = self.cache.words(data.field)
        self.cache.budget.spend("steps", len(words))
        # A calculated field works with the sums of the other fields, whatever its own function is.
        return "(" + "".join(word if f is None else f"SUM({places(self.cache.fields[f].column)})" for word, f in words) + ")"

    def cells(self, shown: Callable[[int, int], object]) -> dict[tuple[int, int], Shown]:
        """What each cell with a number should show. The saved numbers are only asked for what an empty cell looks like."""
        by_key = self._lines_by_key()
        read = {data: self._columns_of(data) for data in self.data}
        self.cache.budget.spend("steps", len(self.cache.lines) * sum(1 + len(columns) for columns in read.values()))
        filled = {data: {line for line in self.cache.lines if any(self.cache.read(line, column) is not None for column in columns)} for data, columns in read.items()}
        out = self._labels(shown)
        grid = [(self.top + self.row_start + i, row) for i, row in enumerate(self.rows)], [(self.left + self.column_start + i, column) for i, column in enumerate(self.columns)]
        nothing = [{at for at, line in lines if line.kind == "blank" or (line.kind == "data" and len(line.items) < len(fields))} for lines, fields in zip(grid, (self.row_fields, self.column_fields))]
        nothing[0] = {row for row in nothing[0] if all(shown(row, column) is None for column, _ in grid[1])}
        nothing[1] = {column for column in nothing[1] if all(shown(row, column) is None for row, _ in grid[0])}
        for r, row in grid[0]:
            for c, column in grid[1]:
                if r in nothing[0] or c in nothing[1]:
                    continue
                data = self.data[row.data or column.data]
                kind = row.kind if row.kind in SUBTOTALS else column.kind
                lines = by_key.get((row.key, column.key), [])
                if any(line in filled[data] for line in lines):
                    out[r, c] = Shown(self._share(data, lines, by_key, row, column, kind))
                elif (value := shown(r, c)) == 0 and is_number(value):
                    out[r, c] = Shown("0")
                elif value is not None and not isinstance(value, Error) and value != self.missing:
                    raise NotKnown(STALE)
        return out

    def _share(self, data: Data, lines: list[int], by_key: dict, row: Line, column: Line, kind: str) -> str:
        part = self._worked_out(data, lines, kind)
        if data.share is None:
            return part
        whole = by_key[() if data.share != "percentOfRow" else row.key, () if data.share != "percentOfCol" else column.key]
        return f"{part}/{self._worked_out(data, whole, kind)}"

    # --- labels that are numbers ---------------------------------------------------------------------------------

    def _labels(self, shown: Callable[[int, int], object]) -> dict[tuple[int, int], Shown]:
        """An account or a price in front of a line is the one of the source, so it has to read like it. Words are cleaned like any other cell."""
        out: dict[tuple[int, int], Shown] = {}
        spots = [((row, column), None) for row in range(self.top, self.top + self.row_start) for column in range(self.left, self.left + self.column_start)]
        spots += [((self.top + self.row_start + i, column), line) for i, line in enumerate(self.rows) for column in range(self.left, self.left + self.column_start)]
        spots += [((row, self.left + self.column_start + i), line) for i, line in enumerate(self.columns) for row in range(self.top, self.top + self.row_start)]
        r1, c1, r2, c2 = self.page_area
        chosen = Line("page", tuple((f, item) for f, item in self.pages.items() if item is not None))
        spots += [((row, column), chosen) for row in range(r1, r2 + 1) for column in range(c1, c2 + 1)]
        for place, line in spots:
            value = shown(*place)
            found = self._label(value, line) if line and value is not None else None
            if found:
                out[place] = found
            elif is_number(value) and line is not chosen:
                raise NotKnown(STALE)
        return out

    def _label(self, value: object, line: Line) -> Shown | None:
        for field_, item in reversed(line.items):
            if field_ == VALUES or self.cache.fields[field_].group or (field_, item) in self.captions:
                continue
            what = self.cache.fields[field_].items[item]
            source = self.cache.first(field_, item)
            if source is None or not (is_number(what) or isinstance(what, str) and what):
                continue
            formula = f"\0{address(source, self.cache.fields[field_].column)}"
            if is_number(value):
                if is_number(what) and key_of(value) == key_of(what):
                    return Shown(formula)
            elif line.kind not in {"data", "page"} and isinstance(value, str):
                name = text(what)  # "5100 Total" and "Zentrix Total"
                if value.startswith(name):
                    return Shown(formula, after=value[len(name) :])
                if value.endswith(name):
                    return Shown(formula, before=value[: -len(name)])
        return None

    # --- GETPIVOTDATA ------------------------------------------------------------------------------------------------

    def find(self, data: object, wanted: list[tuple[object, object]]) -> tuple[int, int] | None:
        """The cell that GETPIVOTDATA("Sales",A3,"Region","East") reads. None when the table does not show it."""
        named = [i for i, one in enumerate(self.data) if isinstance(data, str) and data.casefold().strip() in {one.name.casefold().strip(), *self._called(one.field)}]
        if not named:
            raise NotKnown(STALE)
        items: dict[int, int] = {}
        for name, value in wanted:
            fields = [f for f in self.on_axis() if isinstance(name, str) and name.casefold().strip() in self._called(f)]
            if len(fields) != 1:
                raise NotKnown(STALE)
            self.cache.budget.spend("steps", len(self.cache.items(fields[0])))
            places = [i for i, item in enumerate(self.cache.items(fields[0])) if self._reads(fields[0], i, item, value)]
            if len(places) != 1:
                return None
            if self.pages.get(fields[0]) != places[0]:
                items[fields[0]] = places[0]
        return self.cell_of(named[0], frozenset(items.items()))

    def cell_of(self, data: int, items: frozenset) -> tuple[int, int] | None:
        """The cell with the total of these items."""
        return self._by_items().get((data, items))

    def _called(self, number: int) -> set[str]:
        return {self.cache.fields[number].name.casefold().strip(), self.names.get(number, self.cache.fields[number].name).casefold().strip()}

    def _reads(self, number: int, place: int, item: object, value: object) -> bool:
        shown = self.captions.get((number, place), item)
        if key_of(value, self.cache.fields[number].dates) in {key_of(item, self.cache.fields[number].dates), key_of(shown)}:
            return True
        return isinstance(item, str) and is_number(value) and item == text(value)  # the year 2024 of a list of years

    def _by_items(self) -> dict[tuple[int, frozenset], tuple[int, int]]:
        if not hasattr(self, "_found"):
            self._found: dict[tuple[int, frozenset], tuple[int, int]] = {}
            for i, row in enumerate(self.rows):
                for j, column in enumerate(self.columns):
                    if "blank" in {row.kind, column.kind}:
                        continue
                    items = frozenset((f, item) for line in (row, column) if line.kind != "grand" for f, item in line.items if f != VALUES)
                    place = self.top + self.row_start + i, self.left + self.column_start + j
                    self._found.setdefault((row.data or column.data, items), place)
                    if row.kind != "data" or column.kind != "data":  # the line with the sum, not the empty one with the name
                        self._found[row.data or column.data, items] = place
        return self._found


def _runs(lines: Iterable[int]) -> list[tuple[int, int]]:
    out: list[list[int]] = []
    for line in lines:
        if out and out[-1][1] == line - 1:
            out[-1][1] = line
        else:
            out.append([line, line])
    return [(a, b) for a, b in out]


def formula_words(formula: str, fields: list[Field], names: dict[str, int]) -> list[tuple[str, int | None]]:
    """The formula of a calculated field in pieces, each with the number of the field that it names."""
    out: list[tuple[str, int | None]] = []
    at, formula = 0, formula.strip().removeprefix("=")
    while at < len(formula):
        m = _WORD.match(formula, at)
        if m is None or len(out) > 200:
            raise NotKnown(KIND)
        at = m.end()
        if m["sign"]:
            out.append((m["sign"], None))
        elif m["call"]:
            if m["word"].upper() not in FUNCTIONS:
                raise NotKnown(KIND)
            out.append((m["word"].upper() + "(", None))
        else:
            name = (m["quoted"] or m["word"]).replace("''", "'")
            found = names.get(name.casefold())
            if found is None or fields[found].column is None:
                raise NotKnown(KIND)
            out.append((name, found))
    return out


# --- tables that do not say which line stands for what ---------------------------------------------------------------


def lines_from_labels(labels: list[list[object]], fields: list[int], table: Table) -> list[Line]:
    """LibreOffice does not write down what each line of the table is, so it is read off the labels in front of it.

    labels holds the label of each level for every line. Whether it was read right shows when the numbers are worked out.
    """
    cache = table.cache
    levels = [f for f in fields if f != VALUES]
    names = {one.name.casefold(): i for i, one in enumerate(table.data)}
    width = max(map(len, labels), default=0)
    in_one = width == 1 < len(levels)  # all levels below each other in one column
    if in_one:
        levels += [VALUES] if any(isinstance(line[0], str) and line[0].casefold() in names for line in labels) else []
    elif len(table.data) > 1 and width == len(levels) + 1:
        level = next((k for k in range(width) if any(isinstance(line[k], str) and line[k].casefold() in names for line in labels)), None)
        if level is None:
            raise NotKnown(KIND)
        levels.insert(level, VALUES)
    elif width != len(levels):
        raise NotKnown(KIND)
    known = {}
    for f in levels:
        if f != VALUES:
            one = cache.fields[f]
            known[f] = {key_of(item, one.dates): i for i, item in enumerate(cache.items(f))} | {key_of(caption): i for (g, i), caption in table.captions.items() if g == f}
            known[f] |= {("text", "(empty)"): known[f][key_of(None)], ("text", "(blank)"): known[f][key_of(None)]} if key_of(None) in known[f] else {}
    def place(k: int, label: object) -> int | None:
        f = levels[k]
        return names.get(str(label).casefold()) if f == VALUES else known[f].get(key_of(label, cache.fields[f].dates))

    out: list[Line] = []
    now: list[tuple[int, int]] = []
    if in_one:
        for (label,) in labels:
            level = next((k for k in range(min(len(now), len(levels) - 1), -1, -1) if place(k, label) is not None), None)
            if level is None:
                kind, now, data = _total(label, [], table)
            else:
                kind, now = "data", [*now[:level], (levels[level], place(level, label))]
                data = next((item for f, item in now if f == VALUES), 0)
            out.append(Line(kind, tuple(now), data))
        return out
    for line in labels:
        kind, data = "data", 0
        for k, label in enumerate(line):
            if label is None:
                continue
            f = levels[k]
            found = place(k, label)
            if found is None and k < len(now) and k and f != VALUES:
                raise NotKnown(KIND)
            if found is None:
                kind, now, data = _total(label, now[: k + 1], table)
                break
            now = [*now[:k], (f, found)]
        else:
            if len(now) < len(levels):
                raise NotKnown(KIND)
            data = next((item for f, item in now if f == VALUES), 0)
        out.append(Line(kind, tuple(now), data))
    return out


def _total(label: object, above: list[tuple[int, int]], table: Table) -> tuple[str, list[tuple[int, int]], int]:
    """"Zentrix Result" is the sum of the lines above it, and "Total Result" that of all."""
    words = str(label).casefold()
    data = next((i for i, one in enumerate(table.data) if len(table.data) > 1 and words.endswith(one.name.casefold())), 0)
    if above and above[-1][0] != VALUES:
        f, item = above[-1]
        name = table.captions.get((f, item), table.cache.items(f)[item])
        if words.startswith(("(empty)" if name is None else text(name)).casefold() + " "):
            return "default", above, data
    return "grand", [], data


def finite(value: str) -> float:
    number = float(value)
    if not math.isfinite(number):
        raise NotKnown(KIND)
    return number
