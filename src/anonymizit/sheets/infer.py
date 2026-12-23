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
_PAIRS = 6  # of these, two at a time
_MOST_CELLS = 20_000


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _places(value: float) -> int:
    text = f"{value:.10f}".rstrip("0")
    return len(text) - text.index(".") - 1


def _equal(a: float, b: float) -> bool:
    return abs(a - b) <= max(0.0051, 1e-9 * abs(a)) if abs(a) >= 1 else math.isclose(a, b, abs_tol=1e-9)


def _same_ratio(a: float, b: float, places: int) -> bool:
    return round(a, places) == round(b, places) if places <= _TYPED_PLACES else math.isclose(a, b, rel_tol=1e-8)


def _rounded(text: str, places: int) -> str:
    return f"ROUND({text},{places})" if places <= _TYPED_PLACES else text


class Inferred:
    """formulas holds, for each typed number that follows from others, the formula it could have had."""

    def __init__(self, book: Book, values: Values, typed: Iterable[Cell], ratios: Iterable[Cell], labels: words.Labels, fixed: set[Cell]) -> None:
        self._labels = labels
        self._numbers: dict[Cell, float] = {}
        for i, sheet in enumerate(book.sheets):
            for place in [*sheet.values, *sheet.formulas]:
                known, value = values.known((i, *place))
                if known and _is_number(value) and (i, *place) not in fixed:
                    self._numbers[(i, *place)] = float(value)
        self.formulas: dict[Cell, str] = {}
        typed, ratios = sorted(typed)[:_MOST_CELLS], sorted(ratios)[:_MOST_CELLS]
        for turn in (_across, _down):  # a column that follows from its row, then a line that follows from the lines above it
            self._lines(typed, turn, self._amounts)
            self._lines(ratios, turn, self._ratios)
        self._totals(typed)

    def _lines(self, cells: list[Cell], turn: Callable, rules: Callable) -> None:
        """Cells of one column that all follow in the same way from the cells beside them. Once can be chance."""
        lines: dict[tuple, list[Cell]] = defaultdict(list)
        for cell in cells:
            if cell not in self.formulas:
                lines[turn(cell, 0)[0]].append(cell)
        for line in lines.values():
            found: dict[tuple, list[tuple[Cell, str]]] = defaultdict(list)
            for cell in line:
                near = [(back, turn(cell, back)[1]) for back in range(1, _REACH)]
                near = [(back, other, self._numbers[other]) for back, other in near if other in self._numbers]
                for rule, text in rules(cell, near):
                    found[rule].append((cell, text))
            for rule, hits in sorted(found.items(), key=lambda item: (-len(item[1]), item[0])):
                hits = [(cell, text) for cell, text in hits if cell not in self.formulas]
                telling = [cell for cell, _ in hits if self._numbers[cell]]
                sure = len(telling) >= 2 and len(hits) >= 0.6 * len([c for c in line if c not in self.formulas])
                if sure or (telling and self._is_named(telling[0], rule[0])):
                    self.formulas.update(hits)

    def _is_named(self, cell: Cell, rule: str) -> bool:
        texts = self._labels.above(cell), self._labels.left(cell)
        return any(words.says(words.GAP, text) or words.says(_WORKED_OUT, text) and rule != "times" or rule in {"ratio", "change"} and "%" in text for text in texts)

    def _amounts(self, cell: Cell, near: list) -> Iterator[tuple[tuple, str]]:
        value = self._numbers[cell]
        if len(near) >= 2 and _equal(sum(n for _, _, n in near), value) and value and all(b[0] - a[0] == 1 for a, b in zip(near, near[1:])):
            yield ("sum", len(near)), "+".join(_at(other) for _, other, _ in near)
        for (back, one, a), (other_back, other, b) in permutations(near[:_PAIRS], 2):
            if _equal(a - b, value) and (value or a):
                yield ("minus", back, other_back), f"{_at(one)}-{_at(other)}"
            if back < other_back and abs(value) >= 1 and abs(a) > 1 and abs(b) > 1 and _equal(a * b, value):
                yield ("times", back, other_back), f"ROUND({_at(one)}*{_at(other)},{max(2, _places(value))})"

    def _ratios(self, cell: Cell, near: list) -> Iterator[tuple[tuple, str]]:
        value = self._numbers[cell]
        if not value:
            return
        places = max(2, _places(value))
        for (back, one, a), (other_back, other, b) in permutations(near[:_PAIRS], 2):
            if not b or abs(b) < 1:
                continue
            if _same_ratio(a / b, value, places):
                yield ("ratio", back, other_back), _rounded(f"{_at(one)}/{_at(other)}", places)
            if _same_ratio(a / b - 1, value, places):
                yield ("change", back, other_back), _rounded(f"{_at(one)}/{_at(other)}-1", places)

    def _totals(self, cells: list[Cell]) -> None:
        """A number that is the sum of those above it, back to the last total or the last text."""
        columns: dict[tuple[int, int], list[int]] = defaultdict(list)
        for number, row, column in self._numbers:
            columns[number, column].append(row)
        wanted = set(cells)
        for (number, column), rows in columns.items():
            block: list[int] = []
            subtotals: list[int] = []
            for row in sorted(rows):
                if block and row - block[-1] > 3:
                    block, subtotals = [], []
                cell = (number, row, column)
                value = self._numbers[cell]
                if cell in wanted and cell not in self.formulas and value:
                    for parts in (block, subtotals):
                        if len(parts) >= 2 and _equal(math.fsum(self._numbers[number, r, column] for r in parts), value):
                            whole = parts[-1] - parts[0] == len(parts) - 1
                            texts = [_at((number, r, column)) for r in parts]
                            self.formulas[cell] = f"SUM({texts[0]}:{texts[-1]})" if whole else f"SUM({','.join(texts[:250])})"
                            subtotals = [r for r in subtotals if parts is block] + [row]
                            block = []
                            break
                    else:
                        block.append(row)
                else:
                    block.append(row)


def _at(cell: Cell) -> str:
    return address(cell[1], cell[2])


def _across(cell: Cell, back: int) -> tuple[tuple, Cell]:
    """Which column the cell is in, and the cell some places to the left."""
    return (cell[0], cell[2]), (cell[0], cell[1], cell[2] - back)


def _down(cell: Cell, back: int) -> tuple[tuple, Cell]:
    return (cell[0], cell[1]), (cell[0], cell[1] - back, cell[2])
