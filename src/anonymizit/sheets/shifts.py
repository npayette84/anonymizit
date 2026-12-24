"""How far each typed number moves, so that chosen gaps stay exactly as they were.

A gap stays when both of its sides move by the same amount. Every gap is one equation about the shifts.
They are solved with fractions, so nothing gets lost in rounding.
"""

from __future__ import annotations

from collections.abc import Hashable
from fractions import Fraction

Key = Hashable
Row = dict[Key, Fraction]


class Shifts:
    """Some shifts are free. The others follow from them: follows[x] says how."""

    def __init__(self, size: dict[Key, float] | None = None) -> None:
        self.follows: dict[Key, Row] = {}
        self._users: dict[Key, set[Key]] = {}
        self._size = size or {}

    def _open(self, equation: dict[Key, float | Fraction]) -> Row:
        out: Row = {}
        for key, factor in equation.items():
            factor = factor if isinstance(factor, Fraction) else Fraction(repr(float(factor)))
            for other, by in self.follows.get(key, {key: Fraction(1)}).items():
                out[other] = out.get(other, Fraction(0)) + factor * by
        largest = max(map(abs, out.values()), default=Fraction(0))
        return {key: by for key, by in out.items() if abs(by) > largest * Fraction(1, 10**12)}

    def holds(self, equation: dict[Key, float]) -> bool:
        return not self._open(equation)

    def add(self, equation: dict[Key, float], may_stop: bool) -> bool:
        """Keep this gap. When that would leave a number no room to move at all, it is only kept with may_stop."""
        row = self._open(equation)
        if not row:
            return True
        if not may_stop and self._would_stop(row):
            return False
        pivot = min(row, key=lambda key: self._cost(key, row))
        factor = row.pop(pivot)
        self._set(pivot, {key: -by / factor for key, by in row.items()})
        return True

    def _would_stop(self, row: Row) -> bool:
        if len(row) == 1:
            return True
        for user in self._users.get(next(iter(row)), ()):
            follows = self.follows[user]
            if follows.keys() == row.keys():
                ratios = {follows[key] / row[key] for key in row}
                if len(ratios) == 1:
                    return True
        return False

    def _cost(self, key: Key, row: Row) -> tuple:
        """Best is a number that few others follow, that is not multiplied (an hourly rate would get many decimals), that stands alone on its side of the gap, and that is large."""
        alone = sum((by > 0) == (row[key] > 0) for by in row.values())
        return len(self._users.get(key, ())) > 0, abs(row[key]) != 1, alone, len(self._users.get(key, ())), -self._size.get(key, 0.0), str(key)

    def _set(self, pivot: Key, row: Row) -> None:
        for user in self._users.pop(pivot, set()):
            follows = self.follows[user]
            factor = follows.pop(pivot)
            for key, by in row.items():
                total = follows.get(key, Fraction(0)) + factor * by
                if total:
                    follows[key] = total
                    self._users.setdefault(key, set()).add(user)
                else:
                    follows.pop(key, None)
                    self._users.get(key, set()).discard(user)
        self.follows[pivot] = row
        for key in row:
            self._users.setdefault(key, set()).add(pivot)

    def is_free(self, key: Key) -> bool:
        """No other number goes along with this one."""
        return key not in self.follows and not self._users.get(key)

    def family(self, key: Key) -> Key | None:
        """The free number that this one simply goes along with. None when it follows several, or cannot move."""
        row = self.follows.get(key)
        if row is None:
            return key
        return next(iter(row)) if len(row) == 1 and next(iter(row.values())) == 1 else None

    def value(self, key: Key, free: dict[Key, Fraction]) -> Fraction:
        row = self.follows.get(key)
        return free[key] if row is None else sum((by * free[other] for other, by in row.items()), Fraction(0))
