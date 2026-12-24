"""Follows typed numbers through the formulas: by how much does a cell move when one of them moves?

Only for formulas where that is one fixed factor, like sums, differences and a price times a quantity.
"""

from __future__ import annotations

import heapq
import re
from collections.abc import Iterable

from .book import Area, At, Cell, Grid, Problem, Unknown, Values, number
from .formula import Call, Name, Node, NotReadable, Place, Several, Sign, Sum, TablePart, Value, read
from .functions import branch, cells_of_condition_sum, one, subtotal_cells

Terms = dict[Cell, float]  # the factor of each cell that is read
MAX_TERMS = 20_000_000

_FOUND_CELL = {"VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "INDEX", "OFFSET", "INDIRECT", "SINGLE"}
_CHOICE = {"IF", "IFS", "CHOOSE", "SWITCH", "IFERROR", "IFNA"}
_ROUND = {"ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC", "MROUND", "CEILING", "FLOOR"}
# Each of these is a sum over the arguments named here, when the others stay.
_LOANS = {"PMT": (2, 3), "FV": (2, 3), "PV": (2, 3), "NPV": None}
_FAR = re.compile(r"\b(?:OFFSET|INDIRECT)\(", re.I)

STILL, STEADY, OTHER = "still", "steady", "other"  # does not move, moves by fixed factors, moves in another way


class NotSteady(Exception):
    """No fixed factor says how this part moves."""


class Follow:
    def __init__(self, values: Values, moving: Iterable[Cell]) -> None:
        self.values = values
        self.book = values.book
        self.moving = set(moving)
        self.order = values.order()
        self.state: dict[Cell, str] = {}
        self.terms: dict[Cell, Terms] = {}
        self._place = {cell: i for i, cell in enumerate(self.order)}
        self._work = 0
        for cell in self.order:
            self.state[cell] = self._judge(cell)

    # --- one formula --------------------------------------------------------------------------------------

    def is_still(self, cell: Cell) -> bool:
        cell = self.book._spilled.get(cell, cell)
        return cell not in self.moving and self.state.get(cell, STILL) == STILL

    def _judge(self, cell: Cell) -> str:
        formula = self.book.sheets[cell[0]].formulas[cell[1:]]
        if not _FAR.search(formula.text) and all(self.is_still(other) for area in self.values.areas_read(cell) for other in self.book.cells(area)):
            return STILL
        if formula.fills:
            return OTHER
        try:
            terms = self.of(read(formula.text), At(*cell, formula.moved))
        except (NotSteady, Unknown, Problem, NotReadable, RecursionError, ArithmeticError, ValueError):
            return OTHER
        terms = {other: factor for other, factor in terms.items() if factor and not self.is_still(other)}
        if any(self.state.get(other) == OTHER for other in terms):
            return OTHER
        self.terms[cell] = terms
        self._work += len(terms)
        return STEADY if terms else STILL

    def moves(self, terms: Terms) -> bool:
        return any(factor and not self.is_still(cell) for cell, factor in terms.items())

    def of(self, node: Node | None, at: At) -> Terms:
        """The factors of the cells that this part of a formula reads."""
        if node is None or isinstance(node, Value):
            return {}
        if isinstance(node, Place | Name | TablePart):
            if isinstance(node, Name):
                text = self.book.named(node, at)
                if text is None:
                    raise Unknown
                return self.of(read(text), At(at.sheet, at.row, at.column))
            return self._cell_of(self.values.value(node, at), at)
        if isinstance(node, Sign):
            return _times(self.of(node.inner, at), -1.0 if node.sign == "-" else 0.01)
        if isinstance(node, Sum):
            return self._two_sides(node, at)
        if isinstance(node, Call):
            return self._call(node, at)
        raise NotSteady

    def _cell_of(self, value: object, at: At) -> Terms:
        if isinstance(value, Area):
            if value.height == value.width == 1:
                return {(value.sheet, value.row1, value.column1): 1.0}
            if value.width == 1 and value.row1 <= at.row <= value.row2:
                return {(value.sheet, at.row, value.column1): 1.0}
            if value.height == 1 and value.column1 <= at.column <= value.column2:
                return {(value.sheet, value.row1, at.column): 1.0}
        elif not isinstance(value, Grid | list):
            return {}
        raise NotSteady

    def _two_sides(self, node: Sum, at: At) -> Terms:
        if node.sign not in "+-*/":
            if self.is_still_part(node, at):
                return {}
            raise NotSteady
        left, right = self.of(node.left, at), self.of(node.right, at)
        if node.sign in "+-":
            return _plus(left, right, 1.0 if node.sign == "+" else -1.0)
        if not self.moves(right):
            factor = number(one(self.values, at, node.right))
            return _times(left, factor if node.sign == "*" else 1 / factor)
        if node.sign == "*" and not self.moves(left):
            return _times(right, number(one(self.values, at, node.left)))
        raise NotSteady

    def is_still_part(self, node: Node | None, at: At) -> bool:
        areas: list[Area] = []
        if node is not None:
            self.values._areas(node, at, areas, 0)
        return all(self.is_still(cell) for area in areas for cell in self.book.cells(area))

    # --- functions ----------------------------------------------------------------------------------------

    def _call(self, node: Call, at: At) -> Terms:
        name, args = node.name, node.args
        if name in _CHOICE:
            return self.of(branch(self.values, at, name, args), at)
        if name in _FOUND_CELL:
            value = self.values.value(node, at)
            return self._cell_of(value, at)
        if name == "SUM":
            return self._sum(args, at)
        if name == "SUBTOTAL" and int(number(one(self.values, at, args[0]))) % 100 == 9:
            self.values.value(node, at)  # stops when a filter hides rows
            return _count([cell for arg in args[1:] for cell in subtotal_cells(self.values, at, arg)])
        if name in {"SUMIF", "SUMIFS"}:
            return _count(cells_of_condition_sum(self.values, at, name, args))
        if name in {"AVERAGE", "AVERAGEIF", "AVERAGEIFS"}:
            cells = self._sum(args, at) if name == "AVERAGE" else _count(cells_of_condition_sum(self.values, at, name, args))
            filled = {cell: factor for cell, factor in cells.items() if self._is_number(cell)}
            return _times(filled, 1 / len(filled)) if filled else {}
        if name in {"MAX", "MIN"}:
            return self._largest(args, at, 1 if name == "MAX" else -1)
        if name == "ABS" and args:
            return _times(self.of(args[0], at), -1.0 if number(one(self.values, at, args[0])) < 0 else 1.0)
        if (name in _ROUND or name == "N") and args:
            if len(args) > 1 and not self.is_still_part(args[1], at):
                raise NotSteady
            return self.of(args[0], at)
        if name in {"COUNT", "COUNTA"}:
            return {}  # another number is still one number
        if name == "SUMPRODUCT":
            return self._products(args, at)
        if name in _LOANS:
            return self._loan(name, args, at)
        if self.is_still_part(node, at) and not _FAR.search(name + "("):
            return {}
        raise NotSteady

    def _is_number(self, cell: Cell) -> bool:
        value = self.values.cell(cell)
        return isinstance(value, int | float) and not isinstance(value, bool)

    def _sum(self, args: tuple, at: At) -> Terms:
        out: Terms = {}
        for arg in args:
            if isinstance(arg, Place | Name | TablePart | Several) or (isinstance(arg, Call) and arg.name in {*_FOUND_CELL, ":"}):
                value = self.values.value(arg, at)
                if isinstance(value, Area | list):
                    for area in [value] if isinstance(value, Area) else value:
                        for cell in self.book.cells(area):
                            out[cell] = out.get(cell, 0.0) + 1.0
                    continue
            value = self.values.value(arg, at)
            if isinstance(value, Grid):
                for r, row in enumerate(value.rows):
                    for c in range(len(row)):
                        out = _plus(out, self._element(arg, at, r, c), 1.0)
            else:
                out = _plus(out, self.of(arg, at), 1.0)
        return out

    def _largest(self, args: tuple, at: At, sign: int) -> Terms:
        best, terms = None, {}
        for arg in args:
            value = self.values.value(arg, at)
            if isinstance(value, Area | list):
                choices = [(item, {cell: 1.0}) for cell, item in self.values.filled(value) if isinstance(item, int | float) and not isinstance(item, bool)]
            elif isinstance(value, Grid):
                raise NotSteady
            else:
                choices = [(number(value), self.of(arg, at))]
            for item, found in choices:
                if best is None or item * sign > best * sign:
                    best, terms = item, found
        return terms

    def _loan(self, name: str, args: tuple, at: At) -> Terms:
        kept = _LOANS[name] or range(1, len(args))
        if any(not self.is_still_part(arg, at) for i, arg in enumerate(args) if i not in kept):
            raise NotSteady
        out: Terms = {}
        for i in kept:
            if i < len(args) and args[i] is not None:
                if isinstance(self.values.value(args[i], at), Area) and not self._single(args[i], at):
                    raise NotSteady
                alone = tuple(Value(float(k == i)) if k in kept else arg for k, arg in enumerate(args))
                out = _plus(out, self.of(args[i], at), number(self.values.functions[name](self.values, at, alone)))
        return out

    def _single(self, node: Node, at: At) -> bool:
        value = self.values.value(node, at)
        return not isinstance(value, Area) or value.height == value.width == 1

    # --- lists --------------------------------------------------------------------------------------------

    def _products(self, args: tuple, at: At) -> Terms:
        rows = self.values.rows(self.values.value(args[0], at))
        out: Terms = {}
        for r in range(len(rows)):
            for c in range(len(rows[0])):
                moving, factor = None, 1.0
                for arg in args:
                    terms = self._element(arg, at, r, c)
                    if self.moves(terms):
                        if moving is not None:
                            raise NotSteady
                        moving = terms
                    else:
                        item = self._item(arg, at, r, c)
                        factor *= float(item) if isinstance(item, int | float) and not isinstance(item, bool) else 0.0
                if moving and factor:
                    out = _plus(out, moving, factor)
        return out

    def _item(self, node: Node, at: At, row: int, column: int) -> object:
        rows = self._rows(node, at)
        row, column = 0 if len(rows) == 1 else row, 0 if len(rows[0]) == 1 else column
        return rows[row][column]

    def _rows(self, node: Node, at: At) -> list[list[object]]:
        key = (node, at)
        if getattr(self, "_last", (None,))[0] is not at:
            self._last = (at, {})
        kept = self._last[1]
        if key not in kept:
            kept[key] = self.values.rows(self.values.value(node, at))
        return kept[key]

    def _element(self, node: Node, at: At, row: int, column: int) -> Terms:
        """The factors for one place of a list, as in SUMPRODUCT((A1:A9="x")*B1:B9)."""
        if isinstance(node, Value):
            return {}
        if isinstance(node, Place | TablePart):
            value = self.values.value(node, at)
            if not isinstance(value, Area):
                raise NotSteady
            r, c = 0 if value.height == 1 else row, 0 if value.width == 1 else column
            return {(value.sheet, value.row1 + r, value.column1 + c): 1.0}
        if isinstance(node, Sign):
            return _times(self._element(node.inner, at, row, column), -1.0 if node.sign == "-" else 0.01)
        if isinstance(node, Sum) and node.sign in "+-*/":
            left, right = self._element(node.left, at, row, column), self._element(node.right, at, row, column)
            if node.sign in "+-":
                return _plus(left, right, 1.0 if node.sign == "+" else -1.0)
            if not self.moves(right):
                factor = number(self._item(node.right, at, row, column))
                return _times(left, factor if node.sign == "*" else 1 / factor)
            if node.sign == "*" and not self.moves(left):
                return _times(right, number(self._item(node.left, at, row, column)))
            raise NotSteady
        if isinstance(node, Sum):
            return {}  # a comparison is a decision: it stays, or the check at the end says that it did not
        if self.is_still_part(node, at):
            return {}
        raise NotSteady

    # --- all the way to the typed numbers --------------------------------------------------------------------

    def inputs(self, terms: Terms) -> Terms:
        """The same factors, for the typed numbers behind the formulas. Taken from the last formula to the first, so each is opened once."""
        out: Terms = {}
        waiting: Terms = {}
        queue: list[int] = []
        for cell, factor in terms.items():
            self._put(cell, factor, waiting, queue, out)
        while queue:
            cell = self.order[-heapq.heappop(queue)]
            factor = waiting.pop(cell)
            if not factor:
                continue
            if self.state[cell] == OTHER:
                raise NotSteady
            step = self.terms.get(cell, {})
            self._work += len(step)
            if self._work > MAX_TERMS:
                raise NotSteady
            for other, by in step.items():
                self._put(other, factor * by, waiting, queue, out)
        largest = max(map(abs, out.values()), default=0.0)
        return {cell: factor for cell, factor in out.items() if abs(factor) > largest * 1e-12}

    def _put(self, cell: Cell, factor: float, waiting: Terms, queue: list[int], out: Terms) -> None:
        cell = self.book._spilled.get(cell, cell)
        if cell in self.moving:
            out[cell] = out.get(cell, 0.0) + factor
        elif cell in self._place and self.state[cell] != STILL:
            if cell not in waiting:
                heapq.heappush(queue, -self._place[cell])
            waiting[cell] = waiting.get(cell, 0.0) + factor


def _times(terms: Terms, factor: float) -> Terms:
    return {cell: by * factor for cell, by in terms.items()}


def _plus(a: Terms, b: Terms, sign: float) -> Terms:
    out = dict(a)
    for cell, factor in b.items():
        out[cell] = out.get(cell, 0.0) + sign * factor
    return out


def _count(cells: list[Cell]) -> Terms:
    out: Terms = {}
    for cell in cells:
        out[cell] = out.get(cell, 0.0) + 1.0
    return out


__all__ = ["Follow", "NotSteady", "OTHER", "STEADY", "STILL"]
