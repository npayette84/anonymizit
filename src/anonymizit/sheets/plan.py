"""Decides which typed numbers move and by how much.

Every number moves by adding something to it, never by multiplying. So a gap between two numbers that move together stays exact to the cent.
Kept in this order: the gaps that the workbook works out, no real number left in, the way its rules decide, the gaps nobody worked out.
"""

from __future__ import annotations

import math
import random
import statistics
from collections import Counter, defaultdict
from collections.abc import Iterator
from dataclasses import dataclass, field
from decimal import Decimal
from fractions import Fraction

from . import words
from .book import Book, Cell, Formula, Problem, Sheet, Unknown, Values, number
from .book import At as Position
from .follow import STEADY, STILL, Follow, NotSteady
from .formula import Call, Node, NotReadable, Place, Several, Sign, Sum, Value, read
from .functions import FUNCTIONS, branch, one
from .infer import Inferred
from .shifts import Shifts

SURE, LIKELY, RESULT = "sure", "likely", "result"
_COMPARE = {"<", ">", "<=", ">=", "=", "<>"}
_MOST_TRIES, _WORK = 40, 25_000_000
_MOST_RESULTS = 300
_WIDE = 12  # columns between two that are compared
_FEW = 12  # offers beside each other, and not a long list
_MANY = 20_000  # cells behind one gap
_ERRORS = (NotSteady, Unknown, Problem, NotReadable, ArithmeticError, ValueError, RecursionError)
# The arguments that say which cell to take, or how many. A number typed for one of them is a choice, not an amount.
_CHOOSES = {
    "CHOOSE": (0,), "INDEX": (1, 2), "VLOOKUP": (0, 2), "HLOOKUP": (0, 2), "XLOOKUP": (0,), "MATCH": (0,), "XMATCH": (0,), "LOOKUP": (0,), "OFFSET": (1, 2, 3, 4), "SWITCH": (0,), "ROUND": (1,), "ROUNDUP": (1,), "ROUNDDOWN": (1,),
    "EDATE": (1,), "EOMONTH": (1,), "DATE": (0, 1, 2), "LEFT": (1,), "RIGHT": (1,), "MID": (1, 2), "SUMIF": (1,), "COUNTIF": (1,), "AVERAGEIF": (1,), "SUMIFS": (2, 4, 6, 8, 10), "COUNTIFS": (1, 3, 5, 7, 9), "AVERAGEIFS": (2, 4, 6, 8),
    "MAXIFS": (2, 4, 6), "MINIFS": (2, 4, 6), "LARGE": (1,), "SMALL": (1,), "PMT": (1,), "PV": (1,), "FV": (1,),
}
QUANTITIES = "quantities, prices and rates that amounts are multiplied by"


@dataclass(frozen=True)
class Gap:
    """One or more parts less one or more others, somewhere in the formula of a cell."""

    cell: Cell
    at: Position
    left: tuple[Node, ...]
    right: tuple[Node, ...]
    kind: str
    rule: bool = False  # a comparison like B2>C2, which shows no gap itself

    @property
    def moves(self) -> bool:
        """Not when one side is typed into the formula, like the 1 of 1-B2/C2."""
        return not _is_typed(self.left) and not _is_typed(self.right)

    def amount(self, values: Values) -> float | None:
        try:
            return sum(self._side(values, self.left)) - sum(self._side(values, self.right))
        except _ERRORS:
            return None

    def _side(self, values: Values, side: tuple[Node, ...]) -> list[float]:
        return [number(one(values, self.at, node)) for node in side]


@dataclass
class Plan:
    new: dict[Cell, Decimal] = field(default_factory=dict)  # the numbers that change
    gaps: list[Gap] = field(default_factory=list)
    kept_real: list[Cell] = field(default_factory=list)  # a gap leaves them no room
    beside_zero: list[Cell] = field(default_factory=list)  # and here the gap to an empty or 0 cell is the number
    given_away: list[Cell] = field(default_factory=list)  # gaps that are the same share of every amount
    same_results: list[Cell] = field(default_factory=list)  # results that could not move, whatever the numbers do
    left_alone: dict[str, list[Cell]] = field(default_factory=lambda: defaultdict(list))
    before: Values | None = None
    after: Values | None = None


def is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


# --- which numbers ---------------------------------------------------------------------------------------


def _sequence(book: Book, cell: Cell) -> bool:
    """1, 2, 3 down a column or along a row."""
    values = book.sheets[cell[0]].values
    value = values[cell[1:]]
    for down, right in ((1, 0), (0, 1)):
        run = [values.get((cell[1] + down * i, cell[2] + right * i)) for i in range(-2, 3)]
        if any(all(is_number(run[j]) and run[j] == value + j - 2 for j in range(k, k + 3)) for k in range(3)):
            return True
    return False


def is_code(cell: Cell, value: float, shape: str, labels: words.Labels) -> bool:
    """A number that names something, like an invoice number."""
    if value != int(value) or value < 0 or shape in {"date", "percent", "money"}:
        return False
    head = labels.heading(cell) or labels.left(cell)
    return (shape in {"plain", "text"} and words.is_code(head)) or any(words.names_a_person(text, value, shape) for text in (head, labels.beside(cell)))


def why_left(book: Book, cell: Cell, shape: str, labels: words.Labels) -> str | None:
    """Why this number has to stay as it is, if it has to."""
    value = book.sheets[cell[0]].values[cell[1:]]
    if shape == "date":
        return "dates"
    if shape == "percent":
        return "percentages and rates"
    whole = value == int(value)
    if shape in {"plain", "text"}:
        if is_code(cell, value, shape, labels):
            return "codes"
        if whole and 1900 <= value <= 2100 and (cell[1] <= 3 or cell[2] <= 2 or words.says(words.YEAR, labels.heading(cell)) or _sequence(book, cell)):
            return "years"
        if whole and 0 <= value < 100_000 and _sequence(book, cell) and (cell[2] == 1 or words.says(words.INDEX, labels.heading(cell)) or not labels.above(cell)):
            return "line numbers"
    heading, line = labels.above(cell), labels.left(cell)
    if abs(value) <= 1 and value and not whole and shape != "money" and any(words.says(words.RATE, text) or "%" in text for text in (heading, line)):
        return "percentages and rates"
    return None


def direct_parts(node: Node) -> tuple[Node | None, ...]:
    if isinstance(node, Call):
        return node.args
    if isinstance(node, Sum):
        return node.left, node.right
    if isinstance(node, Sign):
        return (node.inner,)
    return node.places if isinstance(node, Several) else ()


def tree_nodes(node: Node | None) -> Iterator[Node]:
    if node is not None:
        yield node
        for part in direct_parts(node):
            yield from tree_nodes(part)


class Planner:
    def __init__(self, book: Book, shapes: dict[Cell, str], everything: bool, seed: bytes) -> None:
        self.shapes, self.everything = shapes, everything
        self.random = random.Random(seed)
        self.labels = words.Labels(book)
        self.plan = Plan()
        self._movable: dict[Cell, bool] = {}
        self._shared: set[Cell] | None = None
        self._looked_at: list[Cell] | None = None
        self._steps: dict[Cell, Fraction] = {}
        self._scales: dict[tuple[Cell, int], tuple[float, Fraction]] = {}
        self._turn = -1
        self._pairs: list[tuple[Cell, Cell]] = []  # neighbours that move apart
        self.typed: dict[Cell, float] = {}
        ratios = []
        for i, sheet in enumerate(book.sheets):
            for place, value in sheet.values.items():
                cell = (i, *place)
                if not is_number(value):
                    continue
                why = why_left(book, cell, shapes.get(cell, "plain"), self.labels)
                if why:
                    self.plan.left_alone[why].append(cell)
                    if why == "percentages and rates":
                        ratios.append(cell)
                else:
                    self.typed[cell] = float(value)
        self.inferred: dict[Cell, str] = {}
        self.book = self._with_typed_results(book, ratios)
        self.trees: dict[Cell, tuple[Node, Position]] = {}
        for i, sheet in enumerate(self.book.sheets):
            for place, formula in sheet.formulas.items():
                try:
                    self.trees[(i, *place)] = read(formula.text), Position(i, *place, formula.moved)
                except (NotReadable, RecursionError):
                    pass
        self._leave_choices()
        self.decisions = {cell: list(kept) for cell, kept in self.before.decisions.items()}

    def _with_typed_results(self, book: Book, ratios: list[Cell]) -> Book:
        """Totals and differences that are typed get the formula they follow from, for the planning only."""
        self.before = Values(book, FUNCTIONS)
        self.before.run()
        fixed = {cell for why, cells in self.plan.left_alone.items() if why != "percentages and rates" for cell in cells}
        formulas = Inferred(book, self.before, self.typed, ratios, self.labels, fixed).formulas
        for _ in range(3):
            if not formulas:
                return book
            sheets = []
            for i, sheet in enumerate(book.sheets):
                mine = {cell[1:]: Formula(text) for cell, text in formulas.items() if cell[0] == i}
                sheets.append(Sheet(sheet.name, {p: v for p, v in sheet.values.items() if p not in mine}, {**sheet.formulas, **mine}, sheet.hidden_rows))
            new = Book(sheets, book.names, list(book.tables.values()), book.starts_1904)
            values = Values(new, FUNCTIONS)
            values.run()
            # Two that follow from each other have no value now. Such a pair is left as it was typed.
            wrong = [cell for cell in formulas if not values.known(cell)[0] or not _close(values.known(cell)[1], book.sheets[cell[0]].values[cell[1:]])]
            if not wrong:
                self.before, self.inferred = values, formulas
                for cell in formulas:
                    self.typed.pop(cell, None)
                self.plan.left_alone["percentages and rates"] = [cell for cell in self.plan.left_alone["percentages and rates"] if cell not in formulas]
                return new
            formulas = {cell: text for cell, text in formulas.items() if cell not in wrong}
        return book

    def _leave_choices(self) -> None:
        """The scenario that is chosen, the number of a month, how many digits to round to."""
        found: set[Cell] = set()
        for node, at in self.trees.values():
            for part in tree_nodes(node):
                places: list[Node | None] = []
                if isinstance(part, Call):
                    places = [part.args[i] for i in _CHOOSES.get(part.name, ()) if i < len(part.args)]
                elif isinstance(part, Sum) and part.sign in {"=", "<>"}:
                    places = [part.left, part.right]
                for place in places:
                    if isinstance(place, Place):
                        for area in self.book.areas(place, at) if place.sheet is None or place.sheet.casefold() in self.book.by_name else []:
                            found |= {cell for cell in self.book.cells(area) if area.height * area.width == 1 and cell in self.typed}
        for cell in sorted(found):
            value = self.typed[cell]
            if value == int(value) and abs(value) < 1000 and self.shapes.get(cell, "plain") in {"plain", "text"}:
                self.plan.left_alone["choices that formulas go by"].append(cell)
                del self.typed[cell]

    def make(self, move: bool = True, others: dict[Cell, object] | None = None) -> Plan:
        """With move=False nothing moves, because the numbers may stay. others holds cells that change for another reason, like invoice numbers."""
        plan = self.plan
        self._others = others or {}
        for cell in self._others:
            self.typed.pop(cell, None)
        plan.before = self.before
        if not move:
            self.typed = {}
        self.follow = self._without_factors()
        plan.gaps = [gap for cell in sorted(self.trees) for gap in self._gaps(cell)]
        self._leave_other_side_of_quantities(plan.gaps)
        shifts = self._solve(plan.gaps)
        self._whole = self._whole_steps(shifts)
        if self.typed:
            self._choose(shifts)
        plan.after = self._work_out(plan.new)
        if self.typed:
            self._repair(shifts)
        if move:
            plan.beside_zero = self._beside_zero()
            plan.same_results = self._same_results()
            plan.given_away = self._given_away()
        for cell in self.inferred if move else ():
            known, value = plan.after.known(cell)
            if known and is_number(value) and not _close(value, self.before.cell(cell)):
                plan.new[cell] = Decimal(repr(round(value, 10)))
        return plan

    # --- a price moves, a quantity stays ----------------------------------------------------------------------

    def _without_factors(self) -> Follow:
        """Where two typed numbers are multiplied, only one of them may move. Otherwise no gap could stay."""
        follow = Follow(self.before, self.typed)
        self._products: Counter = Counter()
        self._partners: dict[Cell, set[Cell]] = defaultdict(set)
        self._may_move: dict[Cell, bool] = {}
        for node, at in self.trees.values():
            for part in tree_nodes(node):
                if isinstance(part, Sum) and part.sign == "*":
                    single = [next(iter(cells)) if len(cells) == 1 else None for cells in (self._sources(side, at, follow) or set() for side in (part.left, part.right))]
                    self._products.update(cell for cell in single if cell)
                    if all(single):
                        self._partners[single[0]].add(single[1])
                        self._partners[single[1]].add(single[0])
        for _ in range(4):
            factors: set[Cell] = set()
            for node, at in self.trees.values():
                for part in tree_nodes(node):
                    factors |= self._factor(part, at, follow)
            factors &= set(self.typed)
            if not factors:
                break
            for cell in sorted(factors):
                self.plan.left_alone[QUANTITIES].append(cell)
                del self.typed[cell]
            follow = Follow(self.before, self.typed)
        return follow

    def _shared_price_moves(self, price: Cell) -> bool:
        """One answer for all products with this price. With two answers nothing would move in one of them, and its result would be the real one."""
        if price not in self._may_move:
            self._may_move[price] = all(self._is_quantity({cell}) for cell in self._partners[price]) and price not in self._on_both_sides()
        return self._may_move[price]

    def _on_both_sides(self) -> set[Cell]:
        """The typed numbers that a gap has on its two sides. All of them, when a sheet is too large to say."""
        if self._shared is None:
            self._shared, looked_at = set(), 0
            for gap in (gap for cell in sorted(self.trees) for gap in self._gaps(cell) if gap.kind != RESULT and not gap.rule):
                left, right = (self._reads(side, gap.at, _MANY) for side in (gap.left, gap.right))
                looked_at += len(left) + len(right)
                if max(len(left), len(right)) >= _MANY or looked_at > 50 * _MANY:
                    self._shared = set(self.typed)
                    break
                self._shared |= left & right
        return self._shared

    def _leave_other_side_of_quantities(self, gaps: list[Gap]) -> None:
        """Planned heads stay, because salaries are multiplied by them. Then the actual heads beside them stay too."""
        kept = set(self.plan.left_alone.get(QUANTITIES, ()))
        for _ in range(4):
            more: set[Cell] = set()
            for gap in gaps if kept else ():
                if gap.kind == RESULT or gap.rule or not gap.moves:
                    continue
                sides = [set().union(*(self._sources(node, gap.at, self.follow) or set() for node in side)) for side in (gap.left, gap.right)]
                for cells, other in (sides, sides[::-1]):
                    if cells and not other and not self._speaks_of_money(cells) and self._reads(gap.right if cells is sides[0] else gap.left, gap.at) & kept:
                        more |= cells
            more &= set(self.typed)
            if not more:
                return
            for cell in sorted(more):
                self.plan.left_alone[QUANTITIES].append(cell)
                del self.typed[cell]
            kept |= more
            self.follow = Follow(self.before, self.typed)

    def _speaks_of_money(self, cells: set[Cell]) -> bool:
        few = sorted(cells)[:50]
        return any(self.typed.get(cell, 0.5) % 1 for cell in few) or sum(self._about(cell)[1] for cell in few) * 2 > len(few)

    def _reads(self, side: tuple[Node, ...], at: Position, most: int = 2000) -> set[Cell]:
        """The typed numbers behind one side, those that stay included."""
        areas: list = []
        for node in side:
            self.before._areas(node, at, areas, 0)
        found: set[Cell] = set()
        waiting = [cell for area in areas for cell in self.book.cells(area)]
        while waiting and len(found) < most:
            cell = waiting.pop()
            if cell not in found:
                found.add(cell)
                if cell[1:] in self.book.sheets[cell[0]].formulas:
                    waiting += [other for area in self.before.areas_read(cell) for other in self.book.cells(area)]
        return found

    def _factor(self, node: Node, at: Position, follow: Follow) -> set[Cell]:
        if isinstance(node, Sum) and node.sign in "*/^":
            sides = [node.left, node.right]
        elif isinstance(node, Call) and node.name in {"SUMPRODUCT", "PRODUCT"}:
            sides = [arg for arg in node.args if arg is not None]
        elif isinstance(node, Call) and node.name in {"PMT", "PV", "FV", "NPV"}:
            return set().union(*(self._sources(arg, at, follow) or set() for arg in node.args[: 1 if node.name == "NPV" else 2]))
        else:
            return set()
        found = [(side, self._sources(side, at, follow)) for side in sides]
        found = [(side, cells) for side, cells in found if cells or cells is None]
        if len(found) < 2:
            return self._sources(node.right, at, follow) or set() if isinstance(node, Sum) and node.sign == "^" else set()
        clear = [cells for _, cells in found if cells is not None]
        if isinstance(node, Sum) and node.sign in "/^":
            above, below = found[0][1], found[1][1]
            # 1,200 / 12 months. A share of a total is no such thing: there both sides are amounts.
            return below if below and (node.sign == "^" or (self._is_quantity(below) and (above is None or self._moneylike(above) > self._moneylike(below)))) else set()
        if len(clear) < len(found):
            return set().union(*(cells for cells in clear if self._is_quantity(cells)))
        moving = max(clear, key=self._moneylike)
        # One price for what was ordered and for what came: the gap between the two can only stay when the price does.
        used = [max(self._products[cell] for cell in cells) if len(cells) == 1 else 0 for cells in clear]
        if len(clear) == 2 and len(clear[0]) == len(clear[1]) == 1 and max(used) > 1 and min(used) < max(used):
            shared, other = clear[used.index(max(used))], clear[used.index(min(used))]
            moving = shared if self._shared_price_moves(next(iter(shared))) else other
        return set().union(*(cells for cells in clear if cells is not moving)) - moving

    def _sources(self, node: Node | None, at: Position, follow: Follow) -> set[Cell] | None:
        """The typed numbers behind one side. None when that side moves in a way that nobody can say."""
        try:
            value = self.before.value(node, at)
            cells = [cell for cell, _ in self.before.filled(value) if cell] if not isinstance(node, Sum | Sign) else []
            terms = dict.fromkeys(cells, 1.0) or follow.of(node, at)
            return set(follow.inputs(terms))
        except (NotSteady, Unknown, Problem, NotReadable, ArithmeticError, ValueError, RecursionError):
            areas: list = []
            self.before._areas(node, at, areas, 0)
            return None if any(not follow.is_still(cell) for area in areas for cell in self.book.cells(area)) else set()

    def _about(self, cell: Cell) -> tuple[bool, bool]:
        """Whether the words near a number speak of a quantity, and of money."""
        texts = [self.labels.above(cell), self.labels.heading(cell)]
        if not any(words.says(words.QUANTITY, t) or words.says(words.MONEY, t) for t in texts):
            texts = [self.labels.left(cell)]
        money = self.shapes.get(cell) == "money" or any(words.says(words.MONEY, t) for t in texts)
        return any(words.says(words.QUANTITY, t) for t in texts), money

    def _is_quantity(self, cells: set[Cell]) -> bool:
        few = sorted(cells)[:50]
        return sum(quantity and not money for quantity, money in map(self._about, few)) * 2 > len(few)

    def _moneylike(self, cells: set[Cell]) -> tuple:
        few = sorted(cells)[:50]
        about = [self._about(cell) for cell in few]
        score = sum(money - quantity for quantity, money in about) / len(few)
        return score, statistics.median(abs(self.typed.get(cell, 0.0)) for cell in few), few

    # --- which gaps -----------------------------------------------------------------------------------------

    def _live(self, node: Node | None, at: Position) -> Iterator[Node]:
        """The parts of a formula that count now. In =IF(C2="","",B2-C2) there is no gap while C2 is empty."""
        if node is None:
            return
        if isinstance(node, Call) and node.name in {"IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH"}:
            try:
                kept = self.before.decisions.get((at.sheet, at.row, at.column), [])[:]
                taken = branch(self.before, at, node.name, node.args)
                self.before.decisions[at.sheet, at.row, at.column] = kept
            except _ERRORS:
                taken = None
            yield from self._live(node.args[0] if node.args else None, at)
            if taken is not None and taken is not node.args[0]:
                yield from self._live(taken, at)
            return
        yield node
        for part in direct_parts(node):
            yield from self._live(part, at)

    def _gaps(self, cell: Cell) -> Iterator[Gap]:
        node, at = self.trees[cell]
        inside: set[int] = set()  # parts of a longer chain, like B2-C2 in B2-C2-D2
        within: set[int] = set()  # parts of a product: the cost less the rest value, in (D5-E5)/F5
        for part in self._live(node, at):
            if isinstance(part, Sum) and part.sign in "*/^":
                within |= {id(inner) for inner in tree_nodes(part)}
            if isinstance(part, Sum) and part.sign in _COMPARE:
                yield Gap(cell, at, (part.left,), (part.right,), LIKELY, rule=True)
            elif id(part) not in inside and (isinstance(part, Sum) and part.sign in "+-" or isinstance(part, Call) and part.name == "SUM"):
                plus, minus, chain = _signed(part)
                inside |= set(map(id, chain))
                if plus and minus:
                    kind = self._kind(cell, at, plus, minus)
                    yield Gap(cell, at, tuple(plus), tuple(minus), RESULT if kind == LIKELY and id(part) in within else kind)

    def _kind(self, cell: Cell, at: Position, plus: list[Node], minus: list[Node]) -> str:
        """Budget less actual is a gap. Sales less costs is a result: it says how much somebody earns."""
        if self.everything:
            return SURE
        head, line = self.labels.above(cell), self.labels.left(cell)
        if any(words.says(words.GAP, text) for text in (head, line)):
            return SURE
        sides = [side for side in (*plus, *minus) if isinstance(side, Place)]
        if len(plus) + len(minus) > 2 or self._goes_on(cell, sides):
            return RESULT
        same_row = len(sides) == 2 and all(side.row1 + at.moved[0] * (not side.fixed[0]) == cell[1] for side in sides)
        same_column = len(sides) == 2 and all(side.column1 + at.moved[1] * (not side.fixed[1]) == cell[2] for side in sides)
        texts = [head] if same_row else [line] if same_column else [head, line]
        return RESULT if any(words.says(words.RESULT, text) for text in texts) else LIKELY

    def _goes_on(self, cell: Cell, sides: list[Place]) -> bool:
        """A balance that is carried from line to line: =D2-C3 in D3."""
        formula = self.book.sheets[cell[0]].formulas[cell[1:]]
        for side in sides:
            if side.sheet is None and side.row1 == side.row2 and side.column1 == side.column2:
                row = side.row1 if side.fixed[0] else side.row1 + formula.moved[0]
                column = side.column1 if side.fixed[1] else side.column1 + formula.moved[1]
                if (row, column) in {(cell[1] - 1, cell[2]), (cell[1], cell[2] - 1)} and self._alike(cell, (cell[0], row, column)):
                    return True
        return False

    def _alike(self, a: Cell, b: Cell) -> bool:
        """The same formula, copied one cell further."""
        if a not in self.trees or b not in self.trees:
            return False

        def shape(cell: Cell) -> list:
            node, at = self.trees[cell]
            out = []
            for part in tree_nodes(node):
                if isinstance(part, Place):
                    out.append((part.sheet, part.row1 + at.moved[0] * (not part.fixed[0]) - cell[1] * (not part.fixed[0]), part.column1 + at.moved[1] * (not part.fixed[1]) - cell[2] * (not part.fixed[1])))
                else:
                    out.append(getattr(part, "sign", getattr(part, "name", getattr(part, "value", type(part).__name__))))
            return out

        return shape(a) == shape(b)

    def difference(self, gap: Gap) -> dict[Cell, float]:
        """How the gap would move with each typed number."""
        both: dict[Cell, float] = {}
        for side, sign in ((gap.left, 1.0), (gap.right, -1.0)):
            for node in side:
                for cell, factor in self.follow.of(node, gap.at).items():
                    both[cell] = both.get(cell, 0.0) + sign * factor
        return self.follow.inputs(both)

    def _solve(self, gaps: list[Gap]) -> Shifts:
        shifts = Shifts({cell: abs(value) for cell, value in self.typed.items()})
        for kind in (SURE, LIKELY):
            for gap in gaps:
                if gap.kind != kind:
                    continue
                try:
                    moving = [any(self.follow.moves(self.follow.of(node, gap.at)) for node in side) for side in (gap.left, gap.right)]
                    if any(_is_typed(side) for side in (gap.left, gap.right)) or not any(moving) or (not all(moving) and kind != SURE):
                        continue
                    equation = self.difference(gap)
                except _ERRORS:
                    continue
                # A number that is compared with nothing, or with one that has to stay, is as real as the gap itself.
                # A gap between two numbers that both hang on one typed number is no such case: there the gap gives way.
                if equation:
                    shifts.add(equation, may_stop=self.everything or not all(moving))
        for best, others in self._chosen():
            for other in others:
                try:
                    both = self.follow.inputs({best: 1.0, other: -1.0})
                except _ERRORS:
                    continue
                if both:
                    shifts.add(both, may_stop=False)
        for twins in self._twins():
            for other in twins[1:]:
                shifts.add({twins[0]: 1.0, other: -1.0}, may_stop=False)
        return shifts

    def _chosen(self) -> Iterator[tuple[Cell, list[Cell]]]:
        """The lowest of a few offers, as in MIN(E6,G6,I6). When all of them move alike, the same one stays the lowest."""
        for node, at in self.trees.values():
            for part in tree_nodes(node):
                if isinstance(part, Call) and part.name in {"MIN", "MAX"}:
                    try:
                        areas = [self.before.value(arg, at) for arg in part.args]
                        cells = [cell for cell, value in self.before.filled(areas) if cell and is_number(value) and not self.follow.is_still(cell)]
                    except _ERRORS:
                        continue
                    if 2 <= len(cells) <= _FEW:
                        yield cells[0], cells[1:]

    def _whole_steps(self, shifts: Shifts) -> dict[Cell, Fraction]:
        """5% tax on a shift of 40 is 2.00 more. On a shift of 37 it would be rounded, and gaps behind it would be off by a cent."""
        out: dict[Cell, Fraction] = {}
        for cell, terms in self.follow.terms.items():
            if all(factor == int(factor) for factor in terms.values()) and cell not in self.trees:
                continue
            unit = self._rounded_to(cell)
            if unit == Fraction(1, 100) and all(factor == int(factor) for factor in terms.values()):
                continue
            try:
                inputs = self.follow.inputs(terms)
            except _ERRORS:
                continue
            for typed, factor in inputs.items():
                exact = Fraction(factor).limit_denominator(100_000)
                if exact and abs(float(exact) - factor) <= 1e-12 * abs(factor):
                    out[typed] = _shared(out.get(typed, Fraction(1, 100)), unit * exact.denominator)
        for cell, row in shifts.follows.items():
            for leader, by in row.items():
                out[leader] = _shared(out.get(leader, Fraction(1, 100)), out.get(cell, Fraction(1, 100)) * by.denominator)
        return out

    def _rounded_to(self, cell: Cell) -> Fraction:
        """The unit that a formula rounds to. Cents, when it does not say."""
        node, at = self.trees.get(cell, (None, None))
        for part in tree_nodes(node):
            if isinstance(part, Call) and part.name in {"ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC"}:
                try:
                    digits = int(number(one(self.before, at, part.args[1]))) if len(part.args) > 1 else 0
                except _ERRORS:
                    digits = 0
                return Fraction(10) ** -max(-6, min(digits, 6))
        return Fraction(1, 100)

    def _twins(self) -> list[list[Cell]]:
        """25,000 in every week is one decision. It stays the same in every week."""
        out = []
        for down, right in ((0, 1), (1, 0)):
            for cell, value in sorted(self.typed.items()):
                if not value or self.typed.get((cell[0], cell[1] - down, cell[2] - right)) == value:
                    continue
                run = [cell]
                while self.typed.get(following := (cell[0], cell[1] + down * len(run), cell[2] + right * len(run))) == value:
                    run.append(following)
                if len(run) >= 3:
                    out.append(run)
        return out

    # --- how far -------------------------------------------------------------------------------------------

    def _groups(self, shifts: Shifts) -> dict[Cell, Cell]:
        """Numbers that belong together get the same shift, so the gaps between them stay too, also where no formula works them out."""
        parent: dict[Cell, Cell] = {}

        def find(cell: Cell) -> Cell:
            parent.setdefault(cell, cell)
            while parent[cell] != cell:
                parent[cell] = parent[parent[cell]]
                cell = parent[cell]
            return cell

        def join(a: Cell, b: Cell) -> None:
            parent[find(b)] = find(a)

        for cell, terms in self.follow.terms.items():
            for other, factor in terms.items():
                if abs(factor) == 1:
                    join(cell, other)
        loose = [cell for cell in self.typed if cell not in parent]
        for cell in self.typed:
            family = shifts.family(cell)
            if family is not None:
                join(family, cell)
        where = set(loose)
        apart, growing = self._in_proportion(where), self._growing(where)
        self._pairs = [(cell, other) for cell in sorted(where) for key, other in _neighbours(cell) if key in apart and other in where]
        for cell in sorted(loose):
            for key, other in _neighbours(cell):
                if other in where and key not in apart and cell not in growing and other not in growing and self.shapes.get(cell) == self.shapes.get(other) and self._near(cell, other) and self._about(cell)[0] == self._about(other)[0]:
                    join(other, cell)
        return {cell: find(cell) for cell in self.typed}

    def _in_proportion(self, cells: set[Cell]) -> set[tuple[int, int, int]]:
        """New pay that is 3% above the old pay in nearly every line. With one shift for both, 3% of the difference would give each salary away.

        Also when a bonus stands between the two. So the second of them is tied to neither of its neighbours."""
        apart: set[tuple[int, int, int]] = set()
        for across in (1, 0):
            lines: dict[tuple[int, int], dict[int, float]] = defaultdict(dict)
            for sheet, row, column in cells:
                if value := self.typed[sheet, row, column]:
                    lines[(sheet, column) if across else (sheet, row)][row if across else column] = value
            for (sheet, at), line in sorted(lines.items()):
                for back in range(1, _WIDE):
                    other = lines.get((sheet, at - back), {})
                    shares = [line[place] / other[place] for place in line.keys() & other.keys()]
                    if len(shares) >= 3 and _steady(shares) and abs(statistics.median(shares) - 1) > 0.002:
                        apart |= {(sheet, across, at), (sheet, across, at + 1)}
                        break
        return apart

    def _growing(self, cells: set[Cell]) -> set[Cell]:
        """8% more in every year. From three such numbers that move alike, the real ones can be worked out."""
        found: set[Cell] = set()
        for cell in cells:
            for down, right in ((0, 1), (1, 0)):
                run = [(cell[0], cell[1] + down * i, cell[2] + right * i) for i in range(4)]
                if all(one in cells and self.typed[one] for one in run):
                    steps = [self.typed[b] / self.typed[a] for a, b in zip(run, run[1:])]
                    if max(steps) - min(steps) <= 0.01 and abs(statistics.median(steps) - 1) > 0.005:
                        found |= set(run)
        return found

    def _near(self, a: Cell, b: Cell) -> bool:
        x, y = abs(self.typed[a]), abs(self.typed[b])
        return not x or not y or max(x, y) / min(x, y) <= 30

    def _blocks(self) -> dict[Cell, tuple]:
        """Lines that are added up together, like all costs."""
        out: dict[Cell, tuple] = {}
        for cell in sorted(self.follow.terms):
            terms = self.follow.terms[cell]
            if len(terms) > 1:
                for other, factor in terms.items():
                    if other in self.typed and other not in out:
                        out[other] = (cell, factor > 0)
        return out

    def _choose(self, shifts: Shifts) -> None:
        groups, blocks = self._groups(shifts), self._blocks()
        free = [cell for cell in sorted(self.typed) if cell not in shifts.follows]
        members: dict[Cell, list[Cell]] = defaultdict(list)
        for cell in sorted(self.typed):
            members[shifts.family(cell) or cell].append(cell)
        by_group: dict[Cell, list[Cell]] = defaultdict(list)
        for cell in sorted(self.typed):
            by_group[groups[cell]].append(cell)
        scales = {group: self._scale(cells) for group, cells in by_group.items()}
        lowest = {group: min(abs(self.typed[cell]) for cell in cells) for group, cells in by_group.items()}
        by_block: dict[tuple, list[Cell]] = defaultdict(list)
        for cell in free:
            by_block[(groups[cell], blocks.get(cell))].append(cell)

        # Long workbooks get fewer tries. Counted in steps and not in seconds, so that every computer gets the same result.
        tries = max(1, min(_MOST_TRIES, _WORK // (self.before.steps + 50 * len(self.trees) + 10 * len(self.typed) + 1)))
        best = None
        for turn in range(tries):
            tier = 0 if turn < tries / 4 else 1 if turn < tries * 3 / 4 else 2
            chosen: dict[Cell, Fraction] = {}
            downward = self.random.random() < 0.4
            for (group, _), cells in by_block.items():
                if tier == 0:
                    steps = dict.fromkeys(cells, self._step(group, scales, turn))
                elif tier == 1:
                    scale = self._scale(cells)
                    steps = dict.fromkeys(cells, self._draw(*scale))
                else:
                    steps = {cell: self._draw(*self._scale(members[cell])) for cell in cells}
                for cell, step in steps.items():
                    sizes = [abs(self.typed[other]) for other in members[cell]]
                    if not all(sizes) or abs(step) > 1.5 * statistics.median(sizes):
                        # What was 0 now shows the shift itself, so that shift counts for nothing else.
                        # And 3 trucks do not become 60,000 because they stand below the price of the trucks.
                        step = self._draw(*self._scale(members[cell]))
                    if downward and step < 0.7 * (min(sizes) if tier == 2 else lowest[group]):
                        step = -step  # all of a group go down together, or the gaps between them would go
                    chosen[cell] = step * self._sign(members[cell])
            moved = {cell: shifts.value(cell, chosen) for cell in self.typed}
            new = {cell: self._add(self.typed[cell], shift) for cell, shift in moved.items() if shift}
            score = self._score(new, moved, shifts), tier
            if best is None or score < best[0]:
                best = score, new
            if best[0] == ((0, 0), 0):
                break
        self.plan.new = {cell: value for cell, value in best[1].items() if float(value) != self.typed[cell]}
        self.plan.kept_real = sorted(cell for cell, value in self.typed.items() if value and cell not in self.plan.new)

    def _step(self, group: Cell, scales: dict[Cell, tuple[float, Fraction]], turn: int) -> Fraction:
        if self._turn != turn:
            self._turn, self._steps = turn, {}
        if group not in self._steps:
            self._steps[group] = self._draw(*scales[group])
        return self._steps[group]

    def _draw(self, middle: float, grain: Fraction) -> Fraction:
        """Up to the usual size itself, as round as the numbers are. A shift of 37,412 on round thousands would give itself away."""
        count = max(1, round(middle * self.random.uniform(0.08, 1.0) / float(grain)))
        return grain * count

    def _scale(self, cells: list[Cell]) -> tuple[float, Fraction]:
        key = cells[0], len(cells)
        if key not in self._scales:
            self._scales[key] = self._measure(cells)
        return self._scales[key]

    def _measure(self, cells: list[Cell]) -> tuple[float, Fraction]:
        values = [abs(self.typed[cell]) for cell in cells if self.typed[cell]] or [100.0]
        exact = [Fraction(Decimal(repr(value))) for value in values[:5000]]
        middle = statistics.median(values)
        grain = Fraction(1, 100)
        # The largest round number that some of them share. For the others any shift will do.
        for power in range(0, 13):
            step = Fraction(10**power)
            if step > middle * 0.3 or sum(value % step == 0 for value in exact) < 0.2 * len(exact):
                break
            grain = step
        for cell in cells[:5000]:
            shared = _shared(grain, self._whole.get(cell, grain))
            if shared <= middle * 0.5:
                grain = shared
        if middle < 3 and all(value.denominator == 1 for value in exact):
            grain = Fraction(1)
        return middle, grain

    def _sign(self, cells: list[Cell]) -> int:
        """Costs that are written as negative numbers get more negative. A shift must not turn a cost into an income."""
        largest = max((self.typed[cell] for cell in cells), key=abs)
        return -1 if largest < 0 else 1 if largest > 0 else 0 if len(cells) == 1 else 1

    @staticmethod
    def _add(value: float, shift: Fraction) -> Decimal:
        total = Fraction(Decimal(repr(value))) + shift
        for places in (0, 2, 4, 10):
            if (total * 10**places).denominator == 1:
                return Decimal(int(total * 10**places)).scaleb(-places)
        return (Decimal(total.numerator) / Decimal(total.denominator)).quantize(Decimal(1).scaleb(-10))

    def _work_out(self, new: dict[Cell, Decimal]) -> Values:
        values = Values(self.book, FUNCTIONS, changed={**self._others, **{cell: float(value) for cell, value in new.items()}})
        values.run()
        return values

    def _score(self, new: dict[Cell, Decimal], moved: dict[Cell, Fraction], shifts: Shifts) -> tuple:
        """Lower is better: real numbers and results left in, then signs that turn and rules that decide another way."""
        after = self._work_out(new)
        real = sum(1 for cell, value in self.typed.items() if value and not moved[cell] and shifts.follows.get(cell) != {})
        turned = sum(1 for cell, value in new.items() if self.typed[cell] and (value < 0) != (self.typed[cell] < 0))
        for cell, other in self._pairs:  # a raise does not become a cut
            now = [float(new.get(one, self.typed[one])) for one in (cell, other)]
            turned += (now[0] < now[1]) != (self.typed[cell] < self.typed[other])
        for cell in self._results():
            (known, a), (still_known, b) = self.before.known(cell), after.known(cell)
            if known and still_known and is_number(a) and is_number(b) and a:
                real += abs(b - a) < 0.01 * abs(a) and self._can_move(cell, shifts)
                turned += (a < 0) != (b < 0)
        other_way = sum(1 for cell, kept in self.decisions.items() if after.decisions.get(cell) != kept)
        return real, turned * 2 + other_way * 2

    def _beside_zero(self) -> list[Cell]:
        found = []
        for gap in self.plan.gaps:
            if gap.rule or _is_typed(gap.left) or _is_typed(gap.right):
                continue
            was, now = gap.amount(self.plan.before), gap.amount(self.plan.after)
            if was and now is not None and _close(was, now) and any(Gap(gap.cell, gap.at, side, (), gap.kind).amount(self.plan.before) == 0 for side in (gap.left, gap.right)):
                found.append(gap.cell)
        return found

    def _given_away(self) -> list[Cell]:
        """A raise of 3% in every line: who sees the raise knows the salary."""
        lines: dict[tuple, list[tuple[Cell, float]]] = defaultdict(list)
        for gap in self.plan.gaps:
            if gap.rule or gap.kind == RESULT or not gap.moves:
                continue
            was, now = gap.amount(self.plan.before), gap.amount(self.plan.after)
            base = Gap(gap.cell, gap.at, gap.right, (), gap.kind).amount(self.plan.before)
            if was and base and now is not None and _close(was, now):
                for line in ((gap.cell[0], "column", gap.cell[2]), (gap.cell[0], "row", gap.cell[1])):
                    lines[line].append((gap.cell, was / base))
        return sorted({cell for found in lines.values() if len(found) >= 3 and _steady([share for _, share in found]) for cell, _ in found})

    def _same_results(self) -> list[Cell]:
        shown = {gap.cell for gap in self.plan.gaps if gap.kind != RESULT and not gap.rule}
        found = []
        real = {cell for cell in self.plan.left_alone.get(QUANTITIES, ()) if self._about(cell)[1]}  # prices that stay
        for cell in self.before.order():
            if cell not in self.trees or cell in shown or self.shapes.get(cell) in {"percent", "date"}:
                continue
            if self.follow.state.get(cell, STILL) == STILL:
                if not any(other in real for area in self.before.areas_read(cell) for other in self.book.cells(area)):
                    continue
                real.add(cell)
            (known, was), (still, now) = self.plan.before.known(cell), self.plan.after.known(cell)
            if known and still and was and _close(was, now) and abs(was) >= 1:
                found.append(cell)
        return found

    def _repair(self, shifts: Shifts) -> None:
        """Where rounding or a product stands between two sides, the typed number on one side can still be set so that the gap is right."""
        plan = self.plan
        alone = {cell for cell in self.typed if cell not in shifts.follows and shifts.is_free(cell)}
        for _ in range(3):
            changed = False
            for gap in plan.gaps:
                if gap.rule or gap.kind == RESULT or _is_typed(gap.left) or _is_typed(gap.right):
                    continue
                was, now = gap.amount(plan.before), gap.amount(plan.after)
                if was is None or now is None or _close(was, now):
                    continue
                for side, sign in ((gap.right, 1), (gap.left, -1)):
                    cell = self._single(side, gap.at)
                    if cell in alone:
                        value = float(plan.new.get(cell, Decimal(repr(self.typed[cell])))) + sign * (now - was)
                        if (value < 0) == (self.typed[cell] < 0) and not _close(value, self.typed[cell]):
                            plan.new[cell] = Decimal(repr(round(value, 6)))
                            alone.discard(cell)
                            changed = True
                            break
            if not changed:
                return
            plan.after = self._work_out(plan.new)

    def _single(self, side: tuple[Node, ...], at: Position) -> Cell | None:
        if len(side) != 1 or not isinstance(side[0], Place):
            return None
        area = self.before.value(side[0], at)
        return (area.sheet, area.row1, area.column1) if getattr(area, "height", 0) == getattr(area, "width", 0) == 1 else None

    def _can_move(self, cell: Cell, shifts: Shifts) -> bool:
        if cell not in self._movable:
            try:
                self._movable[cell] = not shifts.holds(self.follow.inputs({cell: 1.0}))
            except NotSteady:
                self._movable[cell] = False
        return self._movable[cell]

    def _results(self) -> list[Cell]:
        """Sums, profits and balances. The ones that no other formula reads come first, and a few hundred are enough."""
        if self._looked_at is None:
            steady = [cell for cell in self.follow.order if self.follow.state[cell] == STEADY]
            read_on = {other for terms in self.follow.terms.values() for other in terms}
            last = [cell for cell in steady if cell not in read_on][-_MOST_RESULTS // 2 :]
            step = max(1, len(steady) * 2 // _MOST_RESULTS)
            self._looked_at = sorted({*last, *steady[::step]})
        return self._looked_at


def _close(a: object, b: object) -> bool:
    return is_number(a) and is_number(b) and abs(a - b) <= max(1e-6, 1e-9 * max(abs(a), abs(b)))


def _shared(a: Fraction, b: Fraction) -> Fraction:
    """The smallest number that both go into."""
    return Fraction(math.lcm(a.numerator * b.denominator, b.numerator * a.denominator), a.denominator * b.denominator)


def _neighbours(cell: Cell) -> tuple[tuple[tuple[int, int, int], Cell], ...]:
    """The cells to the left and above, each with the column or the line that the two belong to."""
    sheet, row, column = cell
    return ((sheet, 1, column), (sheet, row, column - 1)), ((sheet, 0, row), (sheet, row - 1, column))


def _steady(shares: list[float]) -> bool:
    """Most of them are about the same. One promotion among the raises changes nothing for the others."""
    middle = statistics.median(shares)
    alike = sum(abs(share - middle) <= 0.015 * abs(middle) for share in shares)
    return bool(middle) and alike >= max(3, 0.6 * len(shares))


def _is_typed(side: tuple[Node, ...]) -> bool:
    """Only numbers in the formula itself, like the 1 of 1-B2/C2."""
    return all(isinstance(node, Value) for node in side)


def _signed(node: Node) -> tuple[list[Node], list[Node], list[Node]]:
    """What is added and what is taken away in B2+C2-D2, B2+(-C2) and SUM(B2,-C2). The third list holds the signs in between."""
    plus, minus, chain = [], [], []
    waiting = [(node, True)]
    while waiting:
        part, positive = waiting.pop()
        if isinstance(part, Sum) and part.sign in "+-":
            chain.append(part)
            waiting += [(part.right, positive == (part.sign == "+")), (part.left, positive)]
        elif isinstance(part, Sign) and part.sign == "-":
            waiting.append((part.inner, not positive))
        elif part is node and isinstance(part, Call):
            waiting += [(arg, True) for arg in reversed(part.args) if arg is not None]
        else:
            (plus if positive else minus).append(part)
    return plus, minus, chain
