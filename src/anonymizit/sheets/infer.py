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
_NOTHING = (0, 1, -1)
_PAIRS = 6  # of these, two at a time
_MOST_CELLS = 20_000


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _places(value: float) -> int:
    text = f"{value:.10f}".rstrip("0")
    return len(text) - text.index(".") - 1


def _says_much(value: float) -> bool:
    """That 2 is 24 less 22 can be chance. That 21,187.85 is 5% of 423,757 cannot."""
    return abs(value) >= 100 or value != int(value)


def _leftover(exact: float, value: float, places: int) -> str:
    """Half a dollar went the other way when somebody rounded it."""
    rounded = math.copysign(math.floor(abs(exact) * 10**places + 0.5) / 10**places, exact)
    gap = round(value - rounded, places)
    return f"{gap:+.{places}f}" if gap else ""


def _equal(a: float, b: float) -> bool:
    return abs(a - b) <= max(0.0051, 1e-9 * abs(a)) if abs(a) >= 1 else math.isclose(a, b, abs_tol=1e-9)


def _same_ratio(a: float, b: float, places: int) -> bool:
    return round(a, places) == round(b, places) if places <= _TYPED_PLACES else math.isclose(a, b, rel_tol=1e-8)


def _rounded(text: str, places: int) -> str:
    return f"ROUND({text},{places})" if places <= _TYPED_PLACES else text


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
        self._totals_of = {turn: self._largest(turn) for turn in (_across, _down)}
        typed, ratios = sorted(typed)[:_MOST_CELLS], sorted(ratios)[:_MOST_CELLS]
        for turn in (_across, _down):  # a column that follows from its row, then a line that follows from the lines above it
            self._lines(typed, turn, 1, self._amounts)
            self._lines(ratios, turn, 1, self._ratios)
        self._totals(typed, 1)
        self._totals(typed, -1)  # a total can stand above its parts
        for turn in (_across, _down):  # and a result can stand in front of what it comes from
            self._lines(ratios, turn, -1, self._ratios)
            self._lines(typed, turn, -1, self._amounts)

    def _largest(self, turn: Callable) -> dict[tuple, Cell]:
        """For each column, or each line, its largest number. That is the total, when it has one."""
        lines: dict[tuple, list[Cell]] = defaultdict(list)
        for cell in self._numbers:
            lines[turn(cell, 0)[0]].append(cell)
        return {line: max(cells, key=lambda cell: abs(self._numbers[cell])) for line, cells in lines.items() if len(cells) > 2}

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
            real = cell[1:] in self._values.book.sheets[cell[0]].formulas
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
                clear = [hit[0] for hit in hits if _says_much(self._numbers[hit[0]])]
                telling = [hit[0] for hit in hits if self._numbers[hit[0]]]
                part = len(hits) / max(1, sum(c not in self.formulas for c in line))
                sure = (len(clear) >= 2 and part >= 0.6) or (len(telling) >= 4 and part >= 0.9)
                if sure or (telling and self._is_named(telling[0], rule[0])):
                    for hit in hits:
                        self._add(*hit)

    def _is_named(self, cell: Cell, rule: str) -> bool:
        texts = self._labels.above(cell), self._labels.left(cell)
        return any(words.says(words.GAP, text) or words.says(_WORKED_OUT, text) and rule != "times" or rule in {"ratio", "change", "share"} and ("%" in text or words.says(words.RATE, text)) for text in texts)

    def _amounts(self, cell: Cell, near: list, turn: Callable) -> Iterator[tuple[tuple, str, tuple[Cell, ...]]]:
        value = self._numbers[cell]
        side_by_side = all(b[0] - a[0] == 1 for a, b in zip(near, near[1:]))
        a_gap = len(near) == 2 and any(words.says(words.GAP, self._labels.above(other)) for _, other, _ in near)  # then that one is worked out, and not this one
        if value and len(near) >= 2 and side_by_side and not a_gap and _equal(sum(n for _, _, n in near), value):
            parts = tuple(other for _, other, _ in near)
            yield ("sum", len(near)), "+".join(map(_at, parts)), parts
        for (back, one, a), (other_back, other, b) in permutations(near[:_PAIRS], 2):
            if _equal(a - b, value) and (value or a):
                yield ("minus", back, other_back), f"{_at(one)}-{_at(other)}", (one, other)
            # 1 times something says nothing, and neither does 0.
            if back < other_back and abs(value) >= 1 and a not in _NOTHING and b not in _NOTHING:
                places = _places(value)
                if abs(value) >= 100 and abs(a * b - value) <= 0.51 * 10**-places:  # rounded to dollars
                    yield ("times", back, other_back), f"ROUND({_at(one)}*{_at(other)},{places}){_leftover(a * b, value, places)}", (one, other)
                elif _equal(a * b, value):
                    yield ("times", back, other_back), f"ROUND({_at(one)}*{_at(other)},{max(2, places)})", (one, other)

    def _ratios(self, cell: Cell, near: list, turn: Callable) -> Iterator[tuple[tuple, str, tuple[Cell, ...]]]:
        value = self._numbers[cell]
        if not value:
            return
        places = max(2, _places(value))
        for (back, one, a), (other_back, other, b) in permutations(near[:_PAIRS], 2):
            if abs(b) < 1:
                continue
            if _same_ratio(a / b, value, places):
                yield ("ratio", back, other_back), _rounded(f"{_at(one)}/{_at(other)}", places), (one, other)
            if _same_ratio(a / b - 1, value, places):
                yield ("change", back, other_back), _rounded(f"{_at(one)}/{_at(other)}-1", places), (one, other)
        for back, one, a in near[:_PAIRS]:
            total = self._totals_of[turn].get(turn(one, 0)[0])
            if total and total != one and abs(self._numbers[total]) >= 1 and _same_ratio(a / self._numbers[total], value, places):
                yield ("share", back), _rounded(f"{_at(one)}/{_at(total)}", places), (one, total)

    def _totals(self, cells: list[Cell], way: int) -> None:
        """A number that is the sum of those before it, back to the last total or the last text. way=-1 starts from the bottom."""
        columns: dict[tuple[int, int], list[int]] = defaultdict(list)
        for number, row, column in self._numbers:
            columns[number, column].append(row)
        wanted = set(cells)
        for (number, column), rows in columns.items():
            block: list[int] = []
            subtotals: list[int] = []
            for row in sorted(rows, reverse=way < 0):
                if block and abs(row - block[-1]) > 3:
                    block, subtotals = [], []
                cell = (number, row, column)
                if cell in wanted and cell not in self.formulas and self._numbers[cell]:
                    parts = next((rows for rows in (block, subtotals) if len(rows) >= 2 and self._is_sum(cell, rows)), None)
                    if parts:
                        subtotals = [*([] if parts is subtotals else subtotals), row]
                        block = []
                        continue
                block.append(row)

    def _is_sum(self, cell: Cell, rows: list[int]) -> bool:
        parts = tuple((cell[0], row, cell[2]) for row in sorted(rows))
        if not _equal(math.fsum(self._numbers[part] for part in parts), self._numbers[cell]):
            return False
        whole = parts[-1][1] - parts[0][1] == len(parts) - 1
        text = f"SUM({_at(parts[0])}:{_at(parts[-1])})" if whole else f"SUM({','.join(map(_at, parts[:250]))})"
        return self._add(cell, text, parts)


def _at(cell: Cell) -> str:
    return address(cell[1], cell[2])


def _across(cell: Cell, back: int) -> tuple[tuple, Cell]:
    """Which column the cell is in, and the cell some places to the left."""
    return (cell[0], cell[2]), (cell[0], cell[1], cell[2] - back)


def _down(cell: Cell, back: int) -> tuple[tuple, Cell]:
    return (cell[0], cell[1]), (cell[0], cell[1] - back, cell[2])
