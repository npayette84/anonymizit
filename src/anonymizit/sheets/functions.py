"""The workbook functions that are worked out here. One that is missing has no result here, never a wrong one."""

from __future__ import annotations

import calendar
import datetime
import math
import re
from bisect import bisect_right
from collections.abc import Callable, Iterator
from functools import lru_cache

from .book import BAD_NUMBER, BAD_REF, BAD_VALUE, DIV0, NA, Area, At, Cell, Grid, Problem, Unknown, Values, compare, divide, number, round_15, text, truth
from .formula import MAX_COLUMN, MAX_ROW, Error, Node, NotReadable, Value, read
from .words import DAY

FUNCTIONS: dict[str, Callable] = {}


def named(*names: str) -> Callable:
    def keep(function: Callable) -> Callable:
        for name in names:
            FUNCTIONS[name] = function
        return function

    return keep


# --- reading arguments ----------------------------------------------------------------------------------


def one(v: Values, at: At, node: Node | None) -> object:
    value = v.single(v.value(node, at))
    if isinstance(value, Error):
        raise Problem(value.code)
    return value


def numbers(v: Values, at: At, args: tuple) -> Iterator[float]:
    """Numbers for SUM and the like: a text or TRUE counts when it is typed into the formula, and not when it stands in a cell."""
    for node in args:
        value = v.value(node, at)
        typed = not isinstance(value, Area | Grid | list)
        for _, item in v.filled(value):
            if isinstance(item, Error):
                raise Problem(item.code)
            if typed:
                yield number(item)
            elif isinstance(item, int | float) and not isinstance(item, bool):
                yield float(item)


def _simple(function: Callable, least: int, most: int | None = None) -> Callable:
    """A function of single values. With a list in the place of one it gives a list."""

    def run(v: Values, at: At, args: tuple) -> object:
        if not least <= len(args) <= (most or least):
            raise Unknown
        return v.each(function, *(v.value(a, at) for a in args))

    return run


# --- sums ------------------------------------------------------------------------------------------------


def _average(values: list[float]) -> float:
    if not values:
        raise Problem(DIV0)
    return math.fsum(values) / len(values)


def _middle(values: list[float]) -> float:
    if not values:
        raise Problem(BAD_NUMBER)
    values, half = sorted(values), len(values) // 2
    return values[half] if len(values) % 2 else (values[half - 1] + values[half]) / 2


def _spread(values: list[float], sample: bool) -> float:
    if len(values) <= sample:
        raise Problem(DIV0)
    mean = math.fsum(values) / len(values)
    return math.fsum((x - mean) ** 2 for x in values) / (len(values) - sample)


_LISTS: dict[str, Callable[[list[float]], float]] = {
    "SUM": math.fsum,
    "AVERAGE": _average,
    "MIN": lambda x: min(x, default=0.0),
    "MAX": lambda x: max(x, default=0.0),
    "PRODUCT": lambda x: math.prod(x) if x else 0.0,
    "MEDIAN": _middle,
    "SUMSQ": lambda x: math.fsum(i * i for i in x),
    "VAR": lambda x: _spread(x, True),
    "VARP": lambda x: _spread(x, False),
    "STDEV": lambda x: math.sqrt(_spread(x, True)),
    "STDEVP": lambda x: math.sqrt(_spread(x, False)),
}
for _name, _function in _LISTS.items():
    FUNCTIONS[_name] = lambda v, at, args, f=_function: f(list(numbers(v, at, args)))
for _new, _old in (("VAR.S", "VAR"), ("VAR.P", "VARP"), ("STDEV.S", "STDEV"), ("STDEV.P", "STDEVP")):
    FUNCTIONS[_new] = FUNCTIONS[_old]


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


@named("COUNT")
def _count(v: Values, at: At, args: tuple) -> float:
    return float(sum(_is_number(item) for node in args for _, item in v.filled(v.value(node, at))))


@named("COUNTA")
def _count_all(v: Values, at: At, args: tuple) -> float:
    return float(sum(item is not None for node in args for _, item in v.filled(v.value(node, at))))


@named("COUNTBLANK")
def _count_blank(v: Values, at: At, args: tuple) -> float:
    area = v.areas_of(args[0], at)[0]
    return float(area.height * area.width - sum(item not in (None, "") for _, item in v.filled(area)))


# The numbers that SUBTOTAL and AGGREGATE use for a function.
SUBTOTALS = {1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV", 8: "STDEVP", 9: "SUM", 10: "VAR", 11: "VARP"}


def subtotal_cells(v: Values, at: At, node: Node) -> list[Cell]:
    """The cells of a SUBTOTAL. Other subtotals inside are left out, so nothing counts twice."""
    out = []
    for area in v.areas_of(node, at):
        sheet = v.book.sheets[area.sheet]
        for cell in v.book.cells(area):
            formula = sheet.formulas.get(cell[1:])
            if formula is None or not re.search(r"\b(?:SUBTOTAL|AGGREGATE)\(", formula.text, re.I):
                out.append(cell)
    return out


@named("SUBTOTAL")
def _subtotal(v: Values, at: At, args: tuple) -> float:
    code = int(number(one(v, at, args[0])))
    name = SUBTOTALS.get(code % 100)
    cells = [cell for node in args[1:] for cell in subtotal_cells(v, at, node)]
    # Rows that a filter hides count differently from rows a person hid, and the file does not always say which it was.
    if name is None or any(cell[1] in v.book.sheets[cell[0]].hidden_rows for cell in cells):
        raise Unknown
    values = [v.cell(cell) for cell in cells]
    for value in values:
        if isinstance(value, Error):
            raise Problem(value.code)
    if name == "COUNTA":
        return float(sum(value is not None for value in values))
    values = [float(value) for value in values if _is_number(value)]
    return float(len(values)) if name == "COUNT" else _LISTS[name](values)


@named("SUMPRODUCT")
def _sum_product(v: Values, at: At, args: tuple) -> float:
    lists = [v.rows(v.value(node, at)) for node in args]
    if len({(len(rows), len(rows[0])) for rows in lists}) != 1:
        raise Problem(BAD_VALUE)
    total = []
    for rows in zip(*lists):
        for items in zip(*rows):
            for item in items:
                if isinstance(item, Error):
                    raise Problem(item.code)
            total.append(math.prod(float(item) if _is_number(item) else 0.0 for item in items))
    return math.fsum(total)


# --- sums with conditions ----------------------------------------------------------------------------------


def _between_stars(pattern: str) -> list[str]:
    """The pieces of "North*Bay?" as regular expressions. ~* is a star and not a wildcard."""
    out, at = [""], 0
    while at < len(pattern):
        char = pattern[at]
        if char == "~" and at + 1 < len(pattern):
            at += 1
            out[-1] += re.escape(pattern[at])
        elif char == "*":
            out.append("")
        else:
            out[-1] += "." if char == "?" else re.escape(char)
        at += 1
    return out


@lru_cache(maxsize=10_000)
def wildcard(pattern: str) -> re.Pattern:
    """Each piece takes the first place where it fits, and never tries another. So "*a*a*a*b" takes no longer than any other text."""
    first, *rest = _between_stars(pattern)
    if rest:
        first += "".join(f"(?>.*?{piece})" for piece in rest[:-1] if piece) + ".*" + rest[-1]
    return re.compile(first, re.I | re.S)


def _place(pattern: str, text: str, start: int) -> int | None:
    """Where "a*b" stands in a text. When the rest does not follow the first "a", it follows no later one either."""
    first = at = None
    for piece in _between_stars(pattern):
        m = re.compile(piece, re.I | re.S).search(text, start if at is None else at)
        if not m:
            return None
        first, at = m.start() if first is None else first, m.end()
    return first


_LONGEST_CONDITION = 255  # Excel takes no longer one


def condition(wanted: object) -> Callable[[object], bool]:
    """">100", "<>Rent", "North*" or a plain value, as SUMIF understands it."""
    sign = "="
    if isinstance(wanted, str):
        m = re.match(r"<=|>=|<>|[=<>]", wanted)
        if m:
            sign, wanted = m.group(), wanted[m.end() :]
        try:
            wanted = float(wanted.replace(",", ""))
        except ValueError:
            if DAY.fullmatch(wanted.strip()) or (re.search(r"\d", wanted) and re.fullmatch(r"[\d\s./:,%$€£-]+", wanted)):
                raise Unknown from None  # Excel reads a day, a percentage or an amount here, in the way of its own country
    if wanted is None:
        wanted = 0.0
    if isinstance(wanted, str):
        if sign in {"=", "<>"}:
            if not wanted:
                return lambda value: (value is None) == (sign == "=")
            if len(wanted) > _LONGEST_CONDITION:
                raise Unknown
            shape = wildcard(wanted)
            return lambda value: (isinstance(value, str) and bool(shape.fullmatch(value))) == (sign == "=")
        return lambda value: isinstance(value, str) and compare(sign, value, wanted)

    def fits(value: object) -> bool:
        if isinstance(value, str) and sign == "=":
            try:
                return float(value) == wanted
            except ValueError:
                return False
        if isinstance(value, bool) != isinstance(wanted, bool) or not isinstance(value, int | float):
            return sign == "<>"
        return compare(sign, value, wanted)

    return fits


def _same_shape(area: Area, like: Area) -> Area:
    return Area(area.sheet, area.row1, area.column1, min(MAX_ROW, area.row1 + like.height - 1), min(MAX_COLUMN, area.column1 + like.width - 1))


def _fitting(v: Values, at: At, pairs: list[tuple[Node, Node]]) -> tuple[Area, list[tuple[int, int]]]:
    """How far from the corner of its area each cell stands that fits all conditions."""
    first, places = None, None
    for node, wanted in pairs:
        area = v.areas_of(node, at)[0]
        fits = condition(one(v, at, wanted))
        if first is None:
            first = area
        elif (area.height, area.width) != (first.height, first.width):
            raise Problem(BAD_VALUE)
        if fits(None):  # empty cells fit too, so all of them are looked at
            small = v.book.trimmed(area)
            v._count(small.height * small.width)
            found = {(r - area.row1, c - area.column1) for r in range(small.row1, small.row2 + 1) for c in range(small.column1, small.column2 + 1) if fits(v.cell((area.sheet, r, c)))}
        else:
            found = {(cell[1] - area.row1, cell[2] - area.column1) for cell, value in v.filled(area) if fits(value)}
        places = found if places is None else places & found
    kept = sorted(places or ())
    # What fits is a decision, like the way an IF goes.
    v.decisions.setdefault((at.sheet, at.row, at.column), []).append(hash(tuple(kept)))
    return first, kept


def picked_cells(v: Values, at: At, target: Node, pairs: list[tuple[Node, Node]], stretch: bool = False) -> list[Cell]:
    first, places = _fitting(v, at, pairs)
    area = v.areas_of(target, at)[0]
    if stretch:
        area = _same_shape(area, first)
    elif (area.height, area.width) != (first.height, first.width):
        raise Problem(BAD_VALUE)
    return [(area.sheet, area.row1 + r, area.column1 + c) for r, c in places]


def _values_of(v: Values, cells: list[Cell]) -> list[float]:
    out = []
    for cell in cells:
        value = v.cell(cell)
        if isinstance(value, Error):
            raise Problem(value.code)
        if _is_number(value):
            out.append(float(value))
    return out


def _pairs(args: tuple) -> list[tuple[Node, Node]]:
    if len(args) % 2:
        raise Unknown
    return list(zip(args[::2], args[1::2]))


def cells_of_condition_sum(v: Values, at: At, name: str, args: tuple) -> list[Cell]:
    if name in {"SUMIF", "AVERAGEIF"}:
        return picked_cells(v, at, args[2] if len(args) > 2 and args[2] else args[0], [(args[0], args[1])], stretch=True)
    return picked_cells(v, at, args[0], _pairs(args[1:]))


for _name, _list in (("SUMIF", "SUM"), ("SUMIFS", "SUM"), ("AVERAGEIF", "AVERAGE"), ("AVERAGEIFS", "AVERAGE"), ("MAXIFS", "MAX"), ("MINIFS", "MIN")):
    FUNCTIONS[_name] = lambda v, at, args, n=_name, f=_LISTS[_list]: f(_values_of(v, cells_of_condition_sum(v, at, n, args)))


@named("COUNTIF", "COUNTIFS")
def _count_if(v: Values, at: At, args: tuple) -> float:
    return float(len(_fitting(v, at, _pairs(args))[1]))


# --- choices --------------------------------------------------------------------------------------------------


def branch(v: Values, at: At, name: str, args: tuple) -> Node | None | Value:
    """The part of an IF that counts now."""
    kept = v.decisions.setdefault((at.sheet, at.row, at.column), [])
    if name == "IF":
        yes = truth(one(v, at, args[0]))
        kept.append(yes)
        if yes:
            return args[1] if len(args) > 1 else Value(True)
        return args[2] if len(args) > 2 else Value(False)
    if name == "IFS":
        for i, (test, result) in enumerate(_pairs(args)):
            if truth(one(v, at, test)):
                kept.append(i)
                return result
        raise Problem(NA)
    if name == "CHOOSE":
        i = int(number(one(v, at, args[0])))
        kept.append(i)
        if not 1 <= i < len(args):
            raise Problem(BAD_VALUE)
        return args[i]
    if name == "SWITCH":
        wanted, rest = one(v, at, args[0]), args[1:]
        for i in range(0, len(rest) - 1, 2):
            if compare("=", one(v, at, rest[i]), wanted):
                kept.append(i)
                return rest[i + 1]
        if len(rest) % 2:
            kept.append(-1)
            return rest[-1]
        raise Problem(NA)
    if name in {"IFERROR", "IFNA"}:
        try:
            value = v.value(args[0], at)
            if isinstance(value, Area) and value.height == value.width == 1:
                value = v.single(value)
            if isinstance(value, Area | Grid):
                if any(isinstance(item, Error) for row in v.rows(value) for item in row):
                    raise Unknown
            if isinstance(value, Error):
                raise Problem(value.code)
        except Problem as problem:
            if name == "IFERROR" or problem.error.code == NA:
                kept.append(False)
                return args[1] if len(args) > 1 else None
            raise
        kept.append(True)
        return args[0]
    raise Unknown


@named("IF")
def _if(v: Values, at: At, args: tuple) -> object:
    test = v.value(args[0], at)
    if isinstance(test, Grid) or (isinstance(test, Area) and (test.height > 1 or test.width > 1)):
        yes = v.value(args[1], at) if len(args) > 1 else True
        no = v.value(args[2], at) if len(args) > 2 else False
        return v.each(lambda t, a, b: a if truth(t) else b, test, yes, no)
    return v.value(branch(v, at, "IF", args), at)


for _name in ("IFS", "CHOOSE", "SWITCH", "IFERROR", "IFNA"):
    FUNCTIONS[_name] = lambda v, at, args, n=_name: v.value(branch(v, at, n, args), at)


def _truths(v: Values, at: At, args: tuple) -> list[bool]:
    out = []
    for node in args:
        value = v.value(node, at)
        typed = not isinstance(value, Area | Grid | list)
        for _, item in v.filled(value):
            if isinstance(item, Error):
                raise Problem(item.code)
            if typed or not isinstance(item, str | None):
                out.append(truth(item))
    if not out:
        raise Problem(BAD_VALUE)
    return out


FUNCTIONS["AND"] = lambda v, at, args: all(_truths(v, at, args))
FUNCTIONS["OR"] = lambda v, at, args: any(_truths(v, at, args))
FUNCTIONS["XOR"] = lambda v, at, args: sum(_truths(v, at, args)) % 2 == 1
FUNCTIONS["NOT"] = _simple(lambda a: not truth(a), 1)
FUNCTIONS["TRUE"] = lambda v, at, args: True
FUNCTIONS["FALSE"] = lambda v, at, args: False


def _is(test: Callable[[object], bool]) -> Callable:
    def run(v: Values, at: At, args: tuple) -> bool:
        try:
            value = v.single(v.value(args[0], at))
        except Problem as problem:
            value = problem.error
        return test(value)

    return run


FUNCTIONS["ISBLANK"] = _is(lambda x: x is None)
FUNCTIONS["ISNUMBER"] = _is(_is_number)
FUNCTIONS["ISTEXT"] = _is(lambda x: isinstance(x, str))
FUNCTIONS["ISNONTEXT"] = _is(lambda x: not isinstance(x, str))
FUNCTIONS["ISLOGICAL"] = _is(lambda x: isinstance(x, bool))
FUNCTIONS["ISERROR"] = _is(lambda x: isinstance(x, Error))
FUNCTIONS["ISNA"] = _is(lambda x: isinstance(x, Error) and x.code == NA)
FUNCTIONS["ISERR"] = _is(lambda x: isinstance(x, Error) and x.code != NA)


@named("NA")
def _na(v: Values, at: At, args: tuple) -> object:
    raise Problem(NA)


# --- looking things up -----------------------------------------------------------------------------------------


def _find(items: list[object], wanted: object, how: int, wildcards: bool = True) -> int | None:
    """The number of the first item that fits. how: 0 the same, 1 the largest that is not larger, -1 the smallest that is not smaller."""
    if how == 0:
        shape = wildcard(wanted) if wildcards and isinstance(wanted, str) and re.search(r"[*?~]", wanted) else None
        for i, item in enumerate(items):
            if item is None or isinstance(item, Error):
                continue
            if shape.fullmatch(item) if shape and isinstance(item, str) else _alike(item, wanted) and compare("=", item, wanted):
                return i
        return None
    same = [(i, item) for i, item in enumerate(items) if _alike(item, wanted)]
    if any(compare(">" if how == 1 else "<", a[1], b[1]) for a, b in zip(same, same[1:])):
        raise Unknown  # not in order: Excel then finds whatever its search happens to meet
    best = None
    for i, item in same:
        if compare("<=" if how == 1 else ">=", item, wanted):
            best = i
    return best


def _alike(a: object, b: object) -> bool:
    kinds = [2 if isinstance(x, bool) else 1 if isinstance(x, str) else 0 if isinstance(x, int | float) else None for x in (a, 0.0 if b is None else b)]
    return kinds[0] == kinds[1] and kinds[0] is not None


def _line(v: Values, value: object) -> list[object]:
    rows = v.rows(value)
    if len(rows) == 1:
        return rows[0]
    if len(rows[0]) != 1:
        raise Problem(NA)
    return [row[0] for row in rows]


def _note(v: Values, at: At, found: object) -> None:
    v.decisions.setdefault((at.sheet, at.row, at.column), []).append(found)


def _part(value: object, row: int, column: int) -> object:
    """One cell of an area, still as a place, so that its number can be followed."""
    if isinstance(value, Area):
        return Area(value.sheet, value.row1 + row, value.column1 + column, value.row1 + row, value.column1 + column)
    return value.rows[row][column] if isinstance(value, Grid) else value


def _table_lookup(upright: bool) -> Callable:
    def run(v: Values, at: At, args: tuple) -> object:
        wanted, table = one(v, at, args[0]), v.value(args[1], at)
        if not isinstance(table, Area | Grid):
            raise Problem(NA)
        if isinstance(table, Area):
            table = v.book.trimmed(table)
        height, width = (table.height, table.width) if isinstance(table, Area) else (len(table.rows), len(table.rows[0]))
        column = int(number(one(v, at, args[2]))) - 1
        nearest = truth(one(v, at, args[3])) if len(args) > 3 else True
        if column < 0:
            raise Problem(BAD_VALUE)
        if column >= (width if upright else height):
            raise Problem(BAD_REF)
        if isinstance(table, Area):
            keys = Area(table.sheet, table.row1, table.column1, table.row2, table.column1) if upright else Area(table.sheet, table.row1, table.column1, table.row1, table.column2)
            items = _line(v, keys)
        else:
            items = [row[0] for row in table.rows] if upright else table.rows[0]
        found = _find(items, wanted, 1 if nearest else 0)
        _note(v, at, found)
        if found is None:
            raise Problem(NA)
        return _part(table, *((found, column) if upright else (column, found)))

    return run


FUNCTIONS["VLOOKUP"], FUNCTIONS["HLOOKUP"] = _table_lookup(True), _table_lookup(False)


def _trimmed(v: Values, value: object) -> object:
    return v.book.trimmed(value) if isinstance(value, Area) else value


@named("MATCH")
def _match(v: Values, at: At, args: tuple) -> float:
    wanted = one(v, at, args[0])
    how = int(number(one(v, at, args[2]))) if len(args) > 2 else 1
    found = _find(_line(v, _trimmed(v, v.value(args[1], at))), wanted, max(-1, min(1, how)))
    _note(v, at, found)
    if found is None:
        raise Problem(NA)
    return float(found + 1)


@named("XMATCH")
def _x_match(v: Values, at: At, args: tuple) -> float:
    found = _x_find(v, at, args[0], args[1], args[2] if len(args) > 2 else None, args[3] if len(args) > 3 else None)
    if found is None:
        raise Problem(NA)
    return float(found + 1)


def _x_find(v: Values, at: At, wanted: Node, keys: Node, how: Node | None, direction: Node | None) -> int | None:
    mode = int(number(one(v, at, how))) if how else 0
    if direction and number(one(v, at, direction)) != 1:
        raise Unknown
    items, value = _line(v, _trimmed(v, v.value(keys, at))), one(v, at, wanted)
    found = _find(items, value, 0, wildcards=mode == 2)
    if found is None and mode in {-1, 1}:
        near = [(item, i) for i, item in enumerate(items) if _alike(item, value) and compare("<" if mode == -1 else ">", item, value)]
        if near:
            best = near[0]
            for item in near[1:]:
                if compare(">" if mode == -1 else "<", item[0], best[0]):
                    best = item
            found = best[1]
    _note(v, at, found)
    return found


@named("XLOOKUP")
def _x_lookup(v: Values, at: At, args: tuple) -> object:
    found = _x_find(v, at, args[0], args[1], args[4] if len(args) > 4 else None, args[5] if len(args) > 5 else None)
    if found is None:
        if len(args) > 3 and args[3]:
            return v.value(args[3], at)
        raise Problem(NA)
    result, keys = v.value(args[2], at), v.value(args[1], at)
    if not isinstance(result, Area) or not isinstance(keys, Area):
        raise Unknown
    if keys.width == 1:
        return Area(result.sheet, result.row1 + found, result.column1, result.row1 + found, result.column2)
    return Area(result.sheet, result.row1, result.column1 + found, result.row2, result.column1 + found)


@named("LOOKUP")
def _lookup(v: Values, at: At, args: tuple) -> object:
    if len(args) != 3:
        raise Unknown
    found = _find(_line(v, _trimmed(v, v.value(args[1], at))), one(v, at, args[0]), 1)
    _note(v, at, found)
    if found is None:
        raise Problem(NA)
    result = v.value(args[2], at)
    upright = result.width == 1 if isinstance(result, Area) else len(result.rows[0]) == 1
    return _part(result, *((found, 0) if upright else (0, found)))


@named("INDEX")
def _index(v: Values, at: At, args: tuple) -> object:
    table = v.value(args[0], at)
    if not isinstance(table, Area | Grid):
        raise Unknown
    height, width = (table.height, table.width) if isinstance(table, Area) else (len(table.rows), len(table.rows[0]))
    row = int(number(one(v, at, args[1]))) if len(args) > 1 else 0
    column = int(number(one(v, at, args[2]))) if len(args) > 2 else None
    if column is None:
        row, column = (1, row) if height == 1 else (row, 1 if width == 1 else 0)
    if not (0 <= row <= height and 0 <= column <= width):
        raise Problem(BAD_REF)
    if row and column:
        return _part(table, row - 1, column - 1)
    if not isinstance(table, Area):
        raise Unknown
    return Area(
        table.sheet,
        table.row1 + max(row - 1, 0), table.column1 + max(column - 1, 0),
        table.row1 + row - 1 if row else table.row2, table.column1 + column - 1 if column else table.column2,
    )


@named("OFFSET")
def _offset(v: Values, at: At, args: tuple) -> Area:
    start = v.areas_of(args[0], at)[0]
    down, right = (int(number(one(v, at, node))) for node in args[1:3])
    height = int(number(one(v, at, args[3]))) if len(args) > 3 and args[3] else start.height
    width = int(number(one(v, at, args[4]))) if len(args) > 4 and args[4] else start.width
    row, column = start.row1 + down, start.column1 + right
    if height < 1 or width < 1:
        raise Unknown
    if row < 1 or column < 1 or row + height - 1 > MAX_ROW or column + width - 1 > MAX_COLUMN:
        raise Problem(BAD_REF)
    return Area(start.sheet, row, column, row + height - 1, column + width - 1)


@named("INDIRECT")
def _indirect(v: Values, at: At, args: tuple) -> object:
    if len(args) > 1 and args[1] and not truth(one(v, at, args[1])):
        raise Unknown
    try:
        node = read(text(one(v, at, args[0])))
    except NotReadable:
        raise Problem(BAD_REF) from None
    value = v.value(node, At(at.sheet, at.row, at.column))
    if not isinstance(value, Area):
        raise Problem(BAD_REF)
    return value


@named(":")
def _between(v: Values, at: At, args: tuple) -> Area:
    a, b = (v.areas_of(node, at)[0] for node in args)
    if a.sheet != b.sheet:
        raise Problem(BAD_REF)
    return Area(a.sheet, min(a.row1, b.row1), min(a.column1, b.column1), max(a.row2, b.row2), max(a.column2, b.column2))


@named("ROW")
def _row(v: Values, at: At, args: tuple) -> object:
    area = v.areas_of(args[0], at)[0] if args else Area(at.sheet, at.row, at.column, at.row, at.column)
    if area.height == 1:
        return float(area.row1)
    v._count(area.height)
    return Grid([[float(r)] for r in range(area.row1, area.row2 + 1)])


@named("COLUMN")
def _column(v: Values, at: At, args: tuple) -> object:
    area = v.areas_of(args[0], at)[0] if args else Area(at.sheet, at.row, at.column, at.row, at.column)
    if area.width == 1:
        return float(area.column1)
    return Grid([[float(c) for c in range(area.column1, area.column2 + 1)]])


FUNCTIONS["ROWS"] = lambda v, at, args: float(len(v.rows(x)) if not isinstance(x := v.value(args[0], at), Area) else x.height)
FUNCTIONS["COLUMNS"] = lambda v, at, args: float(len(v.rows(x)[0]) if not isinstance(x := v.value(args[0], at), Area) else x.width)


@named("SINGLE")
def _single(v: Values, at: At, args: tuple) -> object:
    value = v.value(args[0], at)
    return v._crossing(value, at) if isinstance(value, Area) and (value.height > 1 or value.width > 1) else value


# --- numbers ---------------------------------------------------------------------------------------------------


def _places(value: float, places: float) -> tuple[float, float]:
    if abs(places) > 20:
        raise Unknown
    return value, 10.0 ** int(places)


def _round(a: object, b: object = 0) -> float:
    value, power = _places(number(a), number(b))
    scaled = round_15(abs(value) * power)
    return math.copysign(math.floor(scaled + 0.5) / power, value) if value else 0.0


def _round_up(a: object, b: object = 0) -> float:
    value, power = _places(number(a), number(b))
    return math.copysign(math.ceil(round_15(abs(value) * power)) / power, value) if value else 0.0


def _round_down(a: object, b: object = 0) -> float:
    value, power = _places(number(a), number(b))
    return math.copysign(math.floor(round_15(abs(value) * power)) / power, value) if value else 0.0


def _mod(a: object, b: object) -> float:
    x, y = number(a), number(b)
    if y == 0:
        raise Problem(DIV0)
    return x - y * math.floor(x / y)


def _above_zero(function: Callable[[float], float], zero: bool = False) -> Callable[[object], float]:
    def run(a: object) -> float:
        value = number(a)
        if value < 0 or (value == 0 and not zero):
            raise Problem(BAD_NUMBER)
        return function(value)

    return run


def _to_step(up: bool | None) -> Callable[[object, object], float]:
    def run(a: object, b: object) -> float:
        value, step = number(a), number(b)
        if step == 0:
            if up is False:
                raise Problem(DIV0)
            return 0.0
        if value * step < 0:
            raise Unknown
        times = round_15(value / step)
        return step * (math.floor(times + 0.5) if up is None else math.ceil(times) if up else math.floor(times))

    return run


for _name, _function, _least, _most in (
    ("ABS", lambda a: abs(number(a)), 1, 1),
    ("SIGN", lambda a: float((number(a) > 0) - (number(a) < 0)), 1, 1),
    ("INT", lambda a: float(math.floor(round_15(number(a)))), 1, 1),
    ("TRUNC", _round_down, 1, 2),
    ("ROUND", _round, 2, 2),
    ("ROUNDUP", _round_up, 2, 2),
    ("ROUNDDOWN", _round_down, 2, 2),
    ("MOD", _mod, 2, 2),
    ("QUOTIENT", lambda a, b: float(math.trunc(divide(a, b))), 2, 2),
    ("SQRT", _above_zero(math.sqrt, zero=True), 1, 1),
    ("EXP", lambda a: math.exp(number(a)), 1, 1),
    ("LN", _above_zero(math.log), 1, 1),
    ("LOG10", _above_zero(math.log10), 1, 1),
    ("CEILING", _to_step(True), 2, 2),
    ("FLOOR", _to_step(False), 2, 2),
    ("MROUND", _to_step(None), 2, 2),
    ("N", lambda a: number(a) if not isinstance(a, str) else 0.0, 1, 1),
):
    FUNCTIONS[_name] = _simple(_function, _least, _most)


@named("POWER")
def _power(v: Values, at: At, args: tuple) -> object:
    from .book import _SIGNS

    return v.each(_SIGNS["^"], *(v.value(a, at) for a in args))


@named("PI")
def _pi(v: Values, at: At, args: tuple) -> float:
    return math.pi


def _nth(largest: bool) -> Callable:
    def run(v: Values, at: At, args: tuple) -> float:
        values = sorted(numbers(v, at, args[:1]), reverse=largest)
        n = int(number(one(v, at, args[1])))
        if not 1 <= n <= len(values):
            raise Problem(BAD_NUMBER)
        return values[n - 1]

    return run


FUNCTIONS["LARGE"], FUNCTIONS["SMALL"] = _nth(True), _nth(False)


@named("RANK", "RANK.EQ")
def _rank(v: Values, at: At, args: tuple) -> float:
    value = number(one(v, at, args[0]))
    values = sorted(numbers(v, at, args[1:2]))
    if value not in values:
        raise Problem(NA)
    upward = len(args) > 2 and number(one(v, at, args[2])) != 0
    return float(values.index(value) + 1 if upward else len(values) - bisect_right(values, value) + 1)


# --- texts ------------------------------------------------------------------------------------------------------


def _count_of(value: object) -> int:
    n = int(number(value))
    if n < 0:
        raise Problem(BAD_VALUE)
    return n


def _find_text(needle: object, hay: object, start: object = 1) -> float:
    at = text(hay).find(text(needle), int(number(start)) - 1)
    if at < 0:
        raise Problem(BAD_VALUE)
    return at + 1.0


def _search_text(needle: object, hay: object, start: object = 1) -> float:
    if len(text(needle)) > _LONGEST_CONDITION:
        raise Problem(BAD_VALUE)
    at = _place(text(needle), text(hay), int(number(start)) - 1)
    if at is None:
        raise Problem(BAD_VALUE)
    return at + 1.0


def _substitute(a: object, old: object, new: object, which: object = None) -> str:
    whole, old, new = text(a), text(old), text(new)
    if not old:
        return whole
    if which is None:
        return whole.replace(old, new)
    parts, n = whole.split(old), int(number(which))
    return whole if n < 1 or n >= len(parts) else old.join(parts[:n]) + new + old.join(parts[n:])


def _value(a: object) -> float:
    if not isinstance(a, str):
        return number(a)
    clean = re.sub(r"[\s$€£\u00a0]", "", a)
    try:
        return float(clean[:-1].replace(",", "")) / 100 if clean.endswith("%") else float(clean.replace(",", ""))
    except ValueError:
        raise Unknown from None  # it can still be a date


def _repeat(a: object, b: object) -> str:
    if (n := _count_of(b)) * len(text(a)) > 32_767:
        raise Problem(BAD_VALUE)
    return text(a) * n


for _name, _function, _least, _most in (
    ("LEFT", lambda a, n=1: text(a)[: _count_of(n)], 1, 2),
    ("RIGHT", lambda a, n=1: text(a)[max(0, len(text(a)) - _count_of(n)) :], 1, 2),
    ("MID", lambda a, s, n: text(a)[max(0, int(number(s)) - 1) :][: _count_of(n)], 3, 3),
    ("LEN", lambda a: float(len(text(a))), 1, 1),
    ("UPPER", lambda a: text(a).upper(), 1, 1),
    ("LOWER", lambda a: text(a).lower(), 1, 1),
    ("TRIM", lambda a: re.sub(r" +", " ", text(a)).strip(" "), 1, 1),
    ("CLEAN", lambda a: re.sub(r"[\x00-\x1f]", "", text(a)), 1, 1),
    ("EXACT", lambda a, b: text(a) == text(b), 2, 2),
    ("FIND", _find_text, 2, 3),
    ("SEARCH", _search_text, 2, 3),
    ("SUBSTITUTE", _substitute, 3, 4),
    ("REPLACE", lambda a, s, n, new: text(a)[: int(number(s)) - 1] + text(new) + text(a)[int(number(s)) - 1 + _count_of(n) :], 4, 4),
    ("REPT", _repeat, 2, 2),
    ("T", lambda a: a if isinstance(a, str) else "", 1, 1),
    ("VALUE", _value, 1, 1),
):
    FUNCTIONS[_name] = _simple(_function, _least, _most)


@named("CONCATENATE", "CONCAT")
def _join(v: Values, at: At, args: tuple) -> str:
    out = []
    for node in args:
        for _, item in v.filled(v.value(node, at)):
            out.append(text(item))
    return "".join(out)


@named("TEXTJOIN")
def _text_join(v: Values, at: At, args: tuple) -> str:
    between, skip = text(one(v, at, args[0])), truth(one(v, at, args[1]))
    items = [text(item) for node in args[2:] for row in v.rows(v.value(node, at)) for item in row]
    return between.join(item for item in items if item or not skip)


_NUMBER_SHAPE = re.compile(r"(?P<before>[^#0?.,%]*)(?P<whole>(?:[#0?],?)+)(?:\.(?P<part>0+))?(?P<percent>%?)(?P<after>[^#0?.,%]*)")


def _text_shape(value: object, shape: object) -> str:
    """TEXT() for plain numbers. Dates need the names of months in the language of the program."""
    if isinstance(value, str):
        return value
    shape = text(shape)
    if not shape or ";" in shape or "[" in shape:
        raise Unknown
    m = _NUMBER_SHAPE.fullmatch(shape)
    if not m or re.search(r"[A-Za-z@*_\\/]", re.sub(r"\"[^\"]*\"", "", m["before"] + m["after"])) or "?" in m["whole"]:
        raise Unknown
    amount = number(value) * (100 if m["percent"] else 1)
    places = len(m["part"] or "")
    amount = _round(amount, places)
    out = f"{abs(amount):{',' if ',' in m['whole'] else ''}.{places}f}"
    least = m["whole"].count("0")
    whole, _, part = out.partition(".")
    if len(whole.replace(",", "")) < least and "," in m["whole"]:
        raise Unknown
    if whole == "0" and not least:
        whole = ""
    out = whole.zfill(least) + (f".{part}" if part else "")
    return ("-" if amount < 0 else "") + m["before"].replace('"', "") + out + m["percent"] + m["after"].replace('"', "")


FUNCTIONS["TEXT"] = _simple(_text_shape, 2)


# --- dates ----------------------------------------------------------------------------------------------------------


def _from_day(v: Values, day: float) -> datetime.date:
    if v.book.starts_1904:
        return datetime.date(1904, 1, 1) + datetime.timedelta(int(day))
    if day < 61:  # Excel believes in February 29, 1900
        raise Unknown
    return datetime.date(1899, 12, 30) + datetime.timedelta(int(day))


def _to_day(v: Values, day: datetime.date) -> float:
    number_ = (day - (datetime.date(1904, 1, 1) if v.book.starts_1904 else datetime.date(1899, 12, 30))).days
    if number_ < 61 and not v.book.starts_1904:
        raise Unknown
    return float(number_)


def _date(v: Values, at: At, args: tuple) -> float:
    year, month, day = (int(number(one(v, at, node))) for node in args)
    year += 1900 if 0 <= year < 1900 else 0
    year, month = year + (month - 1) // 12, (month - 1) % 12 + 1
    if not 1900 <= year < 9999:
        raise Problem(BAD_NUMBER)
    return _to_day(v, datetime.date(year, month, 1) + datetime.timedelta(day - 1))


FUNCTIONS["DATE"] = _date


def _months_later(v: Values, day: object, months: object, last: bool) -> float:
    start = _from_day(v, number(day))
    count = start.year * 12 + start.month - 1 + int(number(months))
    year, month = divmod(count, 12)
    if not 1900 <= year < 9999:
        raise Problem(BAD_NUMBER)
    end = calendar.monthrange(year, month + 1)[1]
    return _to_day(v, datetime.date(year, month + 1, end if last else min(start.day, end)))


def _on_date(function: Callable, least: int, most: int | None = None) -> Callable:
    def run(v: Values, at: At, args: tuple) -> object:
        return _simple(lambda *values: function(v, *values), least, most)(v, at, args)

    return run


FUNCTIONS["YEAR"] = _on_date(lambda v, a: float(_from_day(v, number(a)).year), 1)
FUNCTIONS["MONTH"] = _on_date(lambda v, a: float(_from_day(v, number(a)).month), 1)
FUNCTIONS["DAY"] = _on_date(lambda v, a: float(_from_day(v, number(a)).day), 1)
FUNCTIONS["EDATE"] = _on_date(lambda v, a, n: _months_later(v, a, n, last=False), 2)
FUNCTIONS["EOMONTH"] = _on_date(lambda v, a, n: _months_later(v, a, n, last=True), 2)
FUNCTIONS["DAYS"] = _simple(lambda a, b: number(a) - number(b), 2)


# --- loans ------------------------------------------------------------------------------------------------------------


def _loan(v: Values, at: At, args: tuple) -> list[float]:
    values = [number(one(v, at, node)) for node in args]
    return values + [0.0] * (5 - len(values))


@named("PMT")
def _payment(v: Values, at: At, args: tuple) -> float:
    rate, count, now, later, early = _loan(v, at, args)
    if count == 0:
        raise Problem(BAD_NUMBER)
    if rate == 0:
        return -(now + later) / count
    grown = (1 + rate) ** count
    return -(now * grown + later) * rate / ((1 + rate * bool(early)) * (grown - 1))


@named("FV")
def _future(v: Values, at: At, args: tuple) -> float:
    rate, count, payment, now, early = _loan(v, at, args)
    if rate == 0:
        return -(now + payment * count)
    grown = (1 + rate) ** count
    return -(now * grown + payment * (1 + rate * bool(early)) * (grown - 1) / rate)


@named("PV")
def _present(v: Values, at: At, args: tuple) -> float:
    rate, count, payment, later, early = _loan(v, at, args)
    if rate == 0:
        return -(later + payment * count)
    grown = (1 + rate) ** count
    return -(later + payment * (1 + rate * bool(early)) * (grown - 1) / rate) / grown


@named("NPV")
def _net_present(v: Values, at: At, args: tuple) -> float:
    rate = number(one(v, at, args[0]))
    if rate == -1:
        raise Problem(DIV0)
    return math.fsum(value / (1 + rate) ** (i + 1) for i, value in enumerate(numbers(v, at, args[1:])))
