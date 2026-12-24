"""Finds typed numbers that somebody worked out by hand: totals, differences, products and percentages.

A total that is typed says as much as one with a formula. If it moved on its own, a reader could compare it with its
parts and find out by how much they moved. So such a number is treated like the formula it was made with.
"""

from __future__ import annotations

import math
import re
from collections import defaultdict
from collections.abc import Callable, Iterable, Iterator
from itertools import permutations

from . import words
from .book import Book, Cell, Values
from .formula import address

_REACH = 14  # how far back a line looks for its parts
_WORKED_OUT = re.compile(r"\b(?:totals?|subtotal|sum|net|profits?|sous total|benefices?|somme)\b")
_TYPED_PLACES = 8  # somebody types 0.077, and only a program writes 0.0771457776
_SHARES = {"ratio", "change", "share"}
_NOWHERE = (-1, 0, 0)  # stands in front of the parts of a sum, where a total would stand
_LONGEST_BLOCK = 5_000
_NOTHING = (0, 1, -1)  # 1 times something says nothing, and neither does 0
_PAIRS = 6  # of these, two at a time
_MOST_CELLS = 20_000


Found = tuple[tuple, str, tuple[Cell, ...]]  # the rule, the formula, and the cells in it


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _places(value: float) -> int:
    text = f"{value:.10f}".rstrip("0")
    return len(text) - text.index(".") - 1


def _says_much(value: float) -> bool:
    """That 2 is 24 less 22 can be chance. That 21,187.85 is 5% of 423,757 cannot."""
    return abs(value) >= 100 or value != int(value)


def _digits(value: float) -> int:
    return len(f"{abs(value):.10f}".replace(".", "").strip("0"))


def _leftover(exact: float, value: float, places: int) -> str:
    """Half a dollar went the other way when somebody rounded it."""
    rounded = math.copysign(math.floor(abs(exact) * 10**places + 0.5) / 10**places, exact)
    gap = round(value - rounded, places)
    return f"{gap:+.{max(places, 0)}f}" if gap else ""


def _equal(a: float, b: float) -> bool:
    return abs(a - b) <= max(0.0051, 1e-9 * abs(a)) if abs(a) >= 1 else math.isclose(a, b, abs_tol=1e-9)


def _same_ratio(a: float, b: float, places: int) -> bool:
    return round(a, places) == round(b, places) if places <= _TYPED_PLACES else math.isclose(a, b, rel_tol=1e-8)


def _rounded(text: str, places: int) -> str:
    return f"ROUND({text},{places})" if places <= _TYPED_PLACES else text


class _Block(list[int]):
    """Rows that stand together, and what they add up to so far."""

    total = 0.0

    def add(self, row: int, value: float) -> None:
        self.append(row)
        self.total += value


class Inferred:
    """formulas holds, for each typed number that follows from others, the formula it could have had."""

    def __init__(self, book: Book, values: Values, typed: Iterable[Cell], ratios: Iterable[Cell], labels: words.Labels, fixed: set[Cell]) -> None:
        self._labels, self._values = labels, values
        self._numbers: dict[Cell, float] = {}
        for i, sheet in enumerate(book.sheets):
            for place in [*sheet.values, *sheet.formulas]:
                known, value = values.known((i, *place))
                if known and _is_number(value) and (i, *place) not in fixed:
                    self._numbers[(i, *place)] = float(value)
        self.formulas: dict[Cell, str] = {}
        self._parts: dict[Cell, tuple[Cell, ...]] = {}
        self._first: dict[tuple[Callable, Cell], Cell] = {}  # where the block of a cell starts
        self._blocks: dict[tuple[Callable, Cell], list[tuple[str, tuple[Cell, ...], float]]] = {}
        self._texts = {(i, *place) for i, sheet in enumerate(book.sheets) for place, value in sheet.values.items() if isinstance(value, str) and value.strip()}
        typed, ratios = sorted(typed)[:_MOST_CELLS], sorted(ratios)[:_MOST_CELLS]
        for turn in (_across, _down):  # a column that follows from its row, then a line that follows from the lines above it
            self._lines(typed, turn, 1, self._amounts)
            self._lines(ratios, turn, 1, self._ratios)
        self._balances(typed)
        self._totals(typed, 1)
        self._totals(typed, -1)  # a total can stand above its parts
        for turn in (_across, _down):  # and a result can stand in front of what it comes from
            self._lines(ratios, turn, -1, self._ratios)
            self._lines(typed, turn, -1, self._amounts)

    def _add(self, cell: Cell, text: str, parts: tuple[Cell, ...]) -> bool:
        """Not when one of the parts already follows from this cell."""
        waiting, seen = list(parts), set()
        while waiting:
            part = waiting.pop()
            if part == cell:
                return False
            if part not in seen:
                seen.add(part)
                waiting += self._comes_from(part)
        self.formulas[cell], self._parts[cell] = text, parts
        return True

    def _comes_from(self, cell: Cell) -> tuple[Cell, ...]:
        if cell not in self._parts:
            real = cell[0] >= 0 and cell[1:] in self._values.book.sheets[cell[0]].formulas
            self._parts[cell] = tuple(other for area in self._values.areas_read(cell) for other in self._values.book.cells(area)) if real else ()
        return self._parts[cell]

    def _lines(self, cells: list[Cell], turn: Callable, way: int, rules: Callable) -> None:
        """Cells of one column that all follow in the same way from the cells beside them. Once can be chance."""
        lines: dict[tuple, list[Cell]] = defaultdict(list)
        for cell in cells:
            if cell not in self.formulas:
                lines[turn(cell, 0)[0]].append(cell)
        for line in lines.values():
            found: dict[tuple, list[tuple[Cell, str, tuple[Cell, ...]]]] = defaultdict(list)
            for cell in line:
                near = [(back, turn(cell, back * way)[1]) for back in range(1, _REACH)]
                near = [(back, other, self._numbers[other]) for back, other in near if other in self._numbers]
                for rule, text, parts in rules(cell, near, turn):
                    found[rule].append((cell, text, parts))
            for rule, hits in sorted(found.items(), key=lambda item: (-len(item[1]), item[0])):
                hits = [hit for hit in hits if hit[0] not in self.formulas]
                if not hits:
                    continue
                named = self._is_named(hits[0][0], rule[0])
                same = (rule[0] in _SHARES or rule[-1] == 100) and len({tuple(self._numbers.get(part) for part in hit[2]) for hit in hits}) < 2
                if same and not named and _digits(self._numbers[hits[0][0]]) < 4:
                    continue  # six people with 8 hours, 20 days and a rate of 40 are one chance, and not six
                clear = [hit[0] for hit in hits if _says_much(self._numbers[hit[0]])]
                telling = [hit[0] for hit in hits if self._numbers[hit[0]]]
                part = len(hits) / max(1, sum(c not in self.formulas for c in line))
                sums = rule[0] == "sum" and rule[1] > 2  # four quarters that add up to the year are no chance
                sure = (len(telling if sums else clear) >= 2 and part >= 0.6) or (len(telling) >= 4 and part >= 0.9)
                if sure or (telling and named):
                    for hit in hits:
                        self._add(*hit)

    def _is_named(self, cell: Cell, rule: str) -> bool:
        """One hit is enough when the words beside it say the same. But 8 hours at 80 dollars and a rate of 0.1 can be chance."""
        texts = self._labels.above(cell), self._labels.left(cell)
        if rule in _SHARES:
            digits = _digits(self._numbers[cell])
            return any((digits >= 3 and "%" in text) or (digits >= 2 and words.says(words.GAP, text)) for text in texts)
        return any(words.says(words.GAP, text) or words.says(_WORKED_OUT, text) and rule != "times" for text in texts)

    def _amounts(self, cell: Cell, near: list, turn: Callable) -> Iterator[Found]:
        value = self._numbers[cell]
        side_by_side = all(b[0] - a[0] == 1 for a, b in zip(near, near[1:]))
        a_gap = len(near) == 2 and any(words.says(words.GAP, self._labels.above(other)) for _, other, _ in near)  # then that one is worked out, and not this one
        if value and len(near) >= 2 and side_by_side and not a_gap:
            parts = tuple(other for _, other, _ in near)
            left = self._rest(cell, math.fsum(n for _, _, n in near), len(near))
            if left is not None:
                yield ("sum", len(near)), "+".join(map(_at, parts)) + left, parts
        for (back, one, a), (other_back, other, b) in permutations(near[:_PAIRS], 2):
            if _equal(a - b, value) and (value or a):
                yield ("minus", back, other_back), f"{_at(one)}-{_at(other)}", (one, other)
            if back < other_back and abs(value) >= 1 and a not in _NOTHING and b not in _NOTHING:
                yield from self._product(value, (back, one, a), (other_back, other, b))
        if 0 < abs(value) <= 100 and any("%" in text or words.says(words.RATE, text) for text in (self._labels.above(cell), self._labels.left(cell))):
            yield from self._ratios(cell, near, turn, 100)

    @staticmethod
    def _product(value: float, one: tuple, other: tuple) -> Iterator[Found]:
        """A price times a quantity, or 5% of something, with the 5 typed as 5 or as 0.05."""
        coarse = [-2] if abs(value) >= 10_000 and value % 100 == 0 else []  # rounded to hundreds, when nothing finer fits
        for places, by in ((places, by) for places in (_places(value), *coarse) for by in (1, 100)):
            exact = one[2] * other[2] / by
            near = abs(value) >= 100 and abs(exact - value) <= 0.51 * 10**-places
            if near or _equal(exact, value):
                places = places if near else max(2, places)
                text = f"ROUND({_at(one[1])}*{_at(other[1])}{'/100' if by > 1 else ''},{places}){_leftover(exact, value, places)}"
                yield ("times", one[0], other[0], by), text, (one[1], other[1])
                return

    def _ratios(self, cell: Cell, near: list, turn: Callable, by: int = 1) -> Iterator[Found]:
        value = self._numbers[cell]
        if not value:
            return
        places = max(2 if by == 1 else 0, _places(value))
        front = "100*" if by > 1 else ""
        for (back, one, a), (other_back, other, b) in permutations(near[:_PAIRS], 2):
            if abs(b) < 1:
                continue
            if _same_ratio(by * a / b, value, places):
                yield ("ratio", back, other_back, by), _rounded(f"{front}{_at(one)}/{_at(other)}", places), (one, other)
            if _same_ratio(by * (a / b - 1), value, places):
                yield ("change", back, other_back, by), _rounded(f"{front}({_at(one)}/{_at(other)}-1)", places), (one, other)
        for back, one, a in near[:_PAIRS]:
            for number, (text, parts, whole) in enumerate(self._wholes(turn, one)):
                if whole and abs(whole) >= 1 and one != parts[0] and _same_ratio(by * a / whole, value, places):
                    yield ("share", back, number, by), _rounded(f"{front}{_at(one)}/{text}", places), (one, *parts)

    def _wholes(self, turn: Callable, one: Cell) -> list[tuple[str, tuple[Cell, ...], float]]:
        """What the numbers around this one can be shares of: the total among them, or their sum where nobody wrote a total."""
        turn = _down if turn is _across else _across  # a share looks to the side, and its total stands above or below
        first = one
        while (turn, first) not in self._first and turn(first, 1)[1] in self._numbers:
            first = turn(first, 1)[1]
        first = self._first.get((turn, first), first)
        self._first[turn, one] = first
        if (turn, first) not in self._blocks:
            block = [first]
            while (following := turn(block[-1], -1)[1]) in self._numbers and len(block) < _LONGEST_BLOCK:
                block.append(following)
            largest = max(block, key=lambda cell: abs(self._numbers[cell]))
            self._blocks[turn, first] = []
            if len(block) > 2:
                self._blocks[turn, first] = [(_at(largest), (largest,), self._numbers[largest])]
                if abs(2 * self._numbers[largest]) < abs(math.fsum(self._numbers[cell] for cell in block)) * 0.98:  # it is no total
                    whole = math.fsum(self._numbers[cell] for cell in block)
                    self._blocks[turn, first].append((f"SUM({_at(block[0])}:{_at(block[-1])})", (_NOWHERE, *block), whole))
        return self._blocks[turn, first]

    def _balances(self, cells: list[Cell]) -> None:
        """What was in the bank before, plus what came in, less what went out."""
        columns: dict[tuple[int, int], list[Cell]] = defaultdict(list)
        for cell in cells:
            if cell not in self.formulas:
                columns[cell[0], cell[2]].append(cell)
        for (_, column), line in columns.items():
            found: dict[tuple, list[tuple[Cell, str, tuple[Cell, ...]]]] = defaultdict(list)
            for cell in line:
                before = (cell[0], cell[1] - 1, column)
                if before not in self._numbers:
                    continue
                change = self._numbers[cell] - self._numbers[before]
                for at in range(max(1, column - _PAIRS), column + _PAIRS + 1):
                    other = (cell[0], cell[1], at)
                    amount = self._numbers.get(other, 0.0)
                    if at != column and amount and abs(amount) >= 1 and _equal(abs(amount), abs(change)):
                        sign = "+" if amount * change > 0 else "-"
                        found[at, sign].append((cell, f"{_at(before)}{sign}{_at(other)}", (before, other)))
            taken: set[Cell] = set()
            for _, hits in sorted(found.items(), key=lambda item: (-len(item[1]), item[0]))[:2]:  # money in, and money out
                taken |= {hit[0] for hit in hits} if len(hits) >= 2 else set()
            if len(taken) >= 3 and len(taken) >= 0.6 * (len(line) - 1):
                for hits in found.values():
                    for hit in hits:
                        if hit[0] in taken and hit[0] not in self.formulas:
                            self._add(*hit)

    def _totals(self, cells: list[Cell], way: int) -> None:
        """A number that is the sum of those before it, back to the last total or the last text. way=-1 starts from the bottom."""
        columns: dict[tuple[int, int], list[int]] = defaultdict(list)
        for number, row, column in [*self._numbers, *self._texts]:
            columns[number, column].append(row)
        wanted = set(cells)
        for (number, column), rows in columns.items():
            block, subtotals = _Block(), _Block()
            for row in sorted(rows, reverse=way < 0):
                cell = (number, row, column)
                if cell in self._texts or (block and abs(row - block[-1]) > 3):
                    block, subtotals = _Block(), _Block()
                if cell in self._texts:
                    continue
                if self._is_total(cell):
                    block = _Block()
                    subtotals.add(row, self._numbers[cell])
                    continue
                if cell in wanted and cell not in self.formulas and self._numbers[cell]:
                    parts = next((rows for rows in (block, subtotals) if len(rows) >= 2 and self._is_sum(cell, rows)), None)
                    if parts:
                        subtotals = _Block() if parts is subtotals else subtotals
                        subtotals.add(row, self._numbers[cell])
                        block = _Block()
                        continue
                block.add(row, self._numbers[cell])

    def _is_total(self, cell: Cell) -> bool:
        """Two or more cells of its own column are behind it. A balance reads one."""
        if cell in self._parts:
            return sum(part[2] == cell[2] and part[0] == cell[0] for part in self._parts[cell]) > 1
        if cell[1:] not in self._values.book.sheets[cell[0]].formulas:
            return False
        return sum(area.height for area in self._values.areas_read(cell) if area.sheet == cell[0] and area.column1 <= cell[2] <= area.column2) > 1

    def _is_sum(self, cell: Cell, rows: _Block) -> bool:
        if self._rest(cell, rows.total, len(rows)) is None:
            return False
        parts = tuple((cell[0], row, cell[2]) for row in sorted(rows))
        left = self._rest(cell, math.fsum(self._numbers[part] for part in parts), len(parts))
        if left is None:
            return False
        whole = parts[-1][1] - parts[0][1] == len(parts) - 1
        text = f"SUM({_at(parts[0])}:{_at(parts[-1])})" if whole else f"SUM({','.join(map(_at, parts[:250]))})"
        return self._add(cell, text + left, parts)

    def _rest(self, cell: Cell, total: float, count: int) -> str | None:
        """What a typed total is off by, as a text to add. A total of rounded numbers is often one or two off. None when it is no total."""
        value = self._numbers[cell]
        if _equal(total, value):
            return ""
        close = abs(total - value) <= 0.51 * 10 ** -_places(value) * count
        nearly = count > 2 and abs(value) >= 100 and abs(total - value) <= 0.02 * abs(value)
        if (close and count > 2 and abs(value) >= 100) or (nearly and any(words.says(_WORKED_OUT, text) for text in (self._labels.above(cell), self._labels.left(cell)))):
            return f"{value - total:+.{max(2, _places(value))}f}"
        return None


def _at(cell: Cell) -> str:
    return address(cell[1], cell[2])


def _across(cell: Cell, back: int) -> tuple[tuple, Cell]:
    """Which column the cell is in, and the cell some places to the left."""
    return (cell[0], cell[2]), (cell[0], cell[1], cell[2] - back)


def _down(cell: Cell, back: int) -> tuple[tuple, Cell]:
    return (cell[0], cell[1]), (cell[0], cell[1] - back, cell[2])
