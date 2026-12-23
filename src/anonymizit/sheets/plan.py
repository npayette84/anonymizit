"""Decides which typed numbers move and by how much.

Every number moves by adding something to it, never by multiplying. So a gap between two numbers that move together stays exact to the cent.
Kept in this order: the gaps that the workbook works out, no real number left in, the way its rules decide, the gaps nobody worked out.
"""

from __future__ import annotations

import random
import statistics
from collections import defaultdict
from collections.abc import Iterator
from dataclasses import dataclass, field
from decimal import Decimal
from fractions import Fraction

from . import words
from .book import Book, Cell, Problem, Unknown, Values
from .book import At as Position
from .follow import STEADY, Follow, NotSteady
from .formula import Call, Node, NotReadable, Place, Rows, Several, Sign, Sum, Value, read
from .functions import FUNCTIONS
from .shifts import Shifts

SURE, LIKELY, RESULT = "sure", "likely", "result"
_COMPARE = {"<", ">", "<=", ">=", "=", "<>"}
_MOST_TRIES, _LEAST_TRIES, _WORK = 40, 4, 100_000
_MOST_RESULTS = 300


@dataclass(frozen=True)
class Gap:
    """left - right, somewhere in the formula of a cell."""

    cell: Cell
    at: Position
    left: Node
    right: Node
    kind: str
    rule: bool = False  # a comparison like B2>C2, which shows no gap itself


@dataclass
class Plan:
    new: dict[Cell, Decimal] = field(default_factory=dict)  # the numbers that change
    gaps: list[Gap] = field(default_factory=list)
    kept_real: list[Cell] = field(default_factory=list)  # a gap leaves them no room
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
    if shape not in {"plain", "text"} or value != int(value) or value < 0:
        return False
    return words.says(words.CODE, labels.heading(cell)) and not words.says(words.MONEY, labels.heading(cell))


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


def tree_nodes(node: Node | None) -> Iterator[Node]:
    if node is None:
        return
    yield node
    parts: tuple = ()
    if isinstance(node, Call):
        parts = node.args
    elif isinstance(node, Sum):
        parts = node.left, node.right
    elif isinstance(node, Sign):
        parts = (node.inner,)
    elif isinstance(node, Several):
        parts = node.places
    for part in parts:
        yield from tree_nodes(part)


class Planner:
    def __init__(self, book: Book, shapes: dict[Cell, str], everything: bool, seed: bytes) -> None:
        self.book, self.shapes, self.everything = book, shapes, everything
        self.random = random.Random(seed)
        self.labels = words.Labels(book)
        self.plan = Plan()
        self._movable: dict[Cell, bool] = {}
        self._looked_at: list[Cell] | None = None
        self._steps: dict[Cell, Fraction] = {}
        self._scales: dict[tuple[Cell, int], tuple[float, Fraction]] = {}
        self._turn = -1
        self.trees: dict[Cell, tuple[Node, Position]] = {}
        for i, sheet in enumerate(book.sheets):
            for place, formula in sheet.formulas.items():
                try:
                    self.trees[(i, *place)] = read(formula.text), Position(i, *place, formula.moved)
                except (NotReadable, RecursionError):
                    pass
        self.typed: dict[Cell, float] = {}
        for i, sheet in enumerate(book.sheets):
            for place, value in sheet.values.items():
                cell = (i, *place)
                if not is_number(value):
                    continue
                why = why_left(book, cell, shapes.get(cell, "plain"), self.labels)
                if why:
                    self.plan.left_alone[why].append(cell)
                else:
                    self.typed[cell] = float(value)
        self.before = Values(book, FUNCTIONS)
        self.before.run()
        self.decisions = {cell: list(kept) for cell, kept in self.before.decisions.items()}

    def make(self, move: bool = True) -> Plan:
        """With move=False nothing moves, because the numbers may stay."""
        plan = self.plan
        plan.before = self.before
        if not move:
            self.typed = {}
        self.follow = self._without_factors()
        plan.gaps = [gap for cell in sorted(self.trees) for gap in self._gaps(cell)]
        shifts = self._solve(plan.gaps)
        if self.typed:
            self._choose(shifts)
        plan.after = self._work_out(plan.new)
        return plan

    # --- a price moves, a quantity stays ----------------------------------------------------------------------

    def _without_factors(self) -> Follow:
        """Where two typed numbers are multiplied, only one of them may move. Otherwise no gap could stay."""
        follow = Follow(self.before, self.typed)
        for _ in range(4):
            factors: set[Cell] = set()
            for node, at in self.trees.values():
                for part in tree_nodes(node):
                    factors |= self._factor(part, at, follow)
            factors &= set(self.typed)
            if not factors:
                break
            for cell in sorted(factors):
                self.plan.left_alone["quantities, prices and rates that amounts are multiplied by"].append(cell)
                del self.typed[cell]
            follow = Follow(self.before, self.typed)
        return follow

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

    def _gaps(self, cell: Cell) -> Iterator[Gap]:
        node, at = self.trees[cell]
        for part in tree_nodes(node):
            if isinstance(part, Sum) and part.sign in _COMPARE:
                yield Gap(cell, at, part.left, part.right, LIKELY, rule=True)
            elif isinstance(part, Sum) and part.sign == "-":
                yield Gap(cell, at, part.left, part.right, self._kind(cell, at, part))

    def _kind(self, cell: Cell, at: Position, node: Sum) -> str:
        """Budget less actual is a gap. Sales less costs is a result: it says how much somebody earns."""
        if self.everything:
            return SURE
        head, line = self.labels.above(cell), self.labels.left(cell)
        if any(words.says(words.GAP, text) for text in (head, line)):
            return SURE
        if self._goes_on(cell, node):
            return RESULT
        sides = [side for side in (node.left, node.right) if isinstance(side, Place)]
        same_row = len(sides) == 2 and all(side.row1 + at.moved[0] * (not side.fixed[0]) == cell[1] for side in sides)
        same_column = len(sides) == 2 and all(side.column1 + at.moved[1] * (not side.fixed[1]) == cell[2] for side in sides)
        texts = [head] if same_row else [line] if same_column else [head, line]
        if any(words.says(words.RESULT, text) for text in texts) or self._has_minus(node.left) or self._has_minus(node.right) or self._has_plus(node.left) != self._has_plus(node.right):
            return RESULT
        return LIKELY

    def _goes_on(self, cell: Cell, node: Sum) -> bool:
        """A balance that is carried from line to line: =D2-C3 in D3."""
        formula = self.book.sheets[cell[0]].formulas[cell[1:]]
        for side in tree_nodes(node):
            if isinstance(side, Place) and side.sheet is None and side.row1 == side.row2 and side.column1 == side.column2:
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

    @staticmethod
    def _has_minus(node: Node) -> bool:
        return isinstance(node, Sum) and (node.sign == "-" or (node.sign == "+" and (Planner._has_minus(node.left) or Planner._has_minus(node.right))))

    @staticmethod
    def _has_plus(node: Node) -> bool:
        return isinstance(node, Sum) and node.sign == "+"

    def difference(self, gap: Gap) -> dict[Cell, float]:
        """How the gap would move with each typed number."""
        left, right = self.follow.of(gap.left, gap.at), self.follow.of(gap.right, gap.at)
        both = dict(left)
        for cell, factor in right.items():
            both[cell] = both.get(cell, 0.0) - factor
        return self.follow.inputs(both)

    def _solve(self, gaps: list[Gap]) -> Shifts:
        shifts = Shifts({cell: abs(value) for cell, value in self.typed.items()})
        for kind in (SURE, LIKELY):
            for gap in gaps:
                if gap.kind != kind or not self._two_numbers(gap):
                    continue
                try:
                    equation = self.difference(gap)
                except (NotSteady, Unknown, Problem, NotReadable, ArithmeticError, ValueError, RecursionError):
                    continue
                if equation:
                    shifts.add(equation, may_stop=kind == SURE)
        return shifts

    def _two_numbers(self, gap: Gap) -> bool:
        """1-B2/C2 is no gap between two numbers, and neither is C2>100000: one side is a fixed number."""
        for side in (gap.left, gap.right):
            if isinstance(side, Value | Rows):
                return False
        moving = []
        for side in (gap.left, gap.right):
            try:
                moving.append(self.follow.moves(self.follow.of(side, gap.at)))
            except (NotSteady, Unknown, Problem, NotReadable, ArithmeticError, ValueError, RecursionError):
                return False
        return all(moving) or (gap.kind == SURE and any(moving))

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
        for cell in sorted(loose):
            for other in ((cell[0], cell[1], cell[2] - 1), (cell[0], cell[1] - 1, cell[2])):
                if other in where and self.shapes.get(cell) == self.shapes.get(other) and self._near(cell, other) and self._about(cell)[0] == self._about(other)[0]:
                    join(other, cell)
        return {cell: find(cell) for cell in self.typed}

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
        by_block: dict[tuple, list[Cell]] = defaultdict(list)
        for cell in free:
            by_block[(groups[cell], blocks.get(cell))].append(cell)

        tries = max(_LEAST_TRIES, min(_MOST_TRIES, _WORK // (len(self.trees) + 1)))
        best = None
        for turn in range(tries):
            tier = 0 if turn < tries / 4 else 1 if turn < tries * 3 / 4 else 2
            chosen: dict[Cell, Fraction] = {}
            for (group, _), cells in by_block.items():
                if tier == 0:
                    steps = dict.fromkeys(cells, self._step(group, scales, turn))
                elif tier == 1:
                    scale = self._scale(cells)
                    steps = dict.fromkeys(cells, self._draw(*scale))
                else:
                    steps = {cell: self._draw(*self._scale(members[cell])) for cell in cells}
                for cell, step in steps.items():
                    if any(not self.typed[other] for other in members[cell]):
                        # What was 0 now shows the shift itself. So that shift counts for nothing else.
                        step = self._draw(*self._scale(members[cell]))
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
        """Between 4% and 45% of the usual size, as round as the numbers themselves. A shift of 37,412 on round thousands would give itself away."""
        count = max(1, round(middle * self.random.uniform(0.04, 0.45) / float(grain)))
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
        values = Values(self.book, FUNCTIONS, changed={cell: float(value) for cell, value in new.items()})
        values.run()
        return values

    def _score(self, new: dict[Cell, Decimal], moved: dict[Cell, Fraction], shifts: Shifts) -> tuple:
        """Lower is better: real numbers and results left in, then signs that turn and rules that decide another way."""
        after = self._work_out(new)
        real = sum(1 for cell, value in self.typed.items() if value and not moved[cell] and shifts.follows.get(cell) != {})
        turned = sum(1 for cell, value in new.items() if self.typed[cell] and (value < 0) != (self.typed[cell] < 0))
        for cell in self._results():
            (known, a), (still_known, b) = self.before.known(cell), after.known(cell)
            if known and still_known and is_number(a) and is_number(b) and a:
                real += abs(b - a) < 0.01 * abs(a) and self._can_move(cell, shifts)
                turned += (a < 0) != (b < 0)
        other_way = sum(1 for cell, kept in self.decisions.items() if after.decisions.get(cell) != kept)
        return real, turned * 2 + other_way * 2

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
