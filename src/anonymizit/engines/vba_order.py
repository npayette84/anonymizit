"""Other numbers for the amounts in a macro, in the same order: Case Is < 50000 still comes before Case Is < 90000."""

from __future__ import annotations

import random
from bisect import bisect_left
from collections.abc import Iterable
from decimal import Decimal
from fractions import Fraction
from itertools import accumulate, pairwise
from math import floor

TYPES = (32_767, 2_147_483_647)  # Integer and Long: a number that grows past these stops the macro
_TRIES = 12
_NEAR = Fraction(3, 100)  # a number that moved by less than this says nearly what the old one said
_FINEST = 90  # steps. By then even two numbers that differ in their last digit are apart

Pair = tuple[Decimal, Decimal]


def in_order(numbers: dict[Decimal, Decimal]) -> list[Pair]:
    """The most numbers whose new values come in the order of the old ones."""
    pairs = sorted(numbers.items())
    ends: list[Decimal] = []  # the smallest new value that a row of each length can end with
    last: list[int] = []
    before: list[int] = []
    for i, (_, new) in enumerate(pairs):
        at = bisect_left(ends, new)
        before.append(last[at - 1] if at else -1)
        ends[at:at + 1], last[at:at + 1] = [new], [i]
    out, i = [], last[-1] if last else -1
    while i >= 0:
        out.append(pairs[i])
        i = before[i]
    return out[::-1]


def line_up(numbers: Iterable[Decimal], fixed: dict[Decimal, Decimal], chance: random.Random) -> dict[Decimal, Decimal]:
    """A new number for each, all of them above zero, and strictly in the old order.

    fixed holds numbers whose new value is settled, like those of a cell. The others find their place between them.
    """
    old = sorted(set(numbers) - set(fixed))
    held = [(Decimal(0), Decimal(0)), *in_order({a: b for a, b in fixed.items() if a > 0 and b > 0})]
    out: dict[Decimal, Decimal] = {}
    at = 0
    for low, high in [*pairwise(held), (held[-1], None)]:
        inside = []
        while at < len(old) and (high is None or old[at] < high[0]):
            inside.append(old[at])
            at += 1
        if inside:
            out.update(zip(inside, _best(inside, low, high, chance)))
    return out


def _best(old: list[Decimal], low: Pair, high: Pair | None, chance: random.Random) -> list[Decimal]:
    """Of several tries the one that stays nearest to its types, and farthest from the old numbers."""
    best, least = [], None
    for _ in range(_TRIES):
        new = _rounded(old, _targets(old, low, high, chance), low, high)
        outgrown = sum(b > limit >= a for a, b in zip(old, new) for limit in TYPES)
        near = sum(abs(Fraction(b) - Fraction(a)) < _NEAR * Fraction(a) for a, b in zip(old, new))
        if least is None or (outgrown, near) < least:
            best, least = new, (outgrown, near)
        if least == (0, 0):
            break
    return best


def _targets(old: list[Decimal], low: Pair, high: Pair | None, chance: random.Random) -> list[Fraction]:
    """Where the new numbers want to be. Each step from one to the next gets longer or shorter, and never turns around."""
    def some(a: int, b: int) -> Fraction:
        return Fraction(chance.randint(a, b), 1000)

    first, start = map(Fraction, low)
    row = [first, *map(Fraction, old)]
    steps = [b - a for a, b in pairwise(row)]
    least = [min(step, Fraction(1)) for step in steps]  # two whole numbers in a row need a whole step to stay whole
    if high is None:
        scale = some(1150, 1600) if chance.random() < 0.5 else some(600, 870)
        new = [max(step * scale * some(850, 1150), enough) for step, enough in zip(steps, least)]
        if row[1] * scale > start:  # after a settled number that is close, a longer step would still end near the old one
            new[0] = row[1] * scale - start
    else:  # between two settled numbers there is only so much room
        left = Fraction(high[0]) - row[-1]
        room = Fraction(high[1]) - start - sum(least) - min(left, Fraction(1))
        if room < 0:
            least, room = [Fraction(0)] * len(steps), Fraction(high[1]) - start
        wanted = [step * some(700, 1400) for step in steps]
        whole = sum(wanted) + left * some(700, 1400)
        new = [enough + step * room / whole for step, enough in zip(wanted, least)]
    return [start + done for done in accumulate(new)]


def _rounded(old: list[Decimal], targets: list[Fraction], low: Pair, high: Pair | None) -> list[Decimal]:
    """As round as the old numbers, but never so round that two of them meet. Whole numbers stay whole while there is room."""
    finer = [0] * len(old)
    new = [_round(a, target, 0) for a, target in zip(old, targets)]
    for _ in range(_FINEST):
        row = [low[1], *new, high[1] if high else None]
        wrong = {i for i, (a, b) in enumerate(zip(old, new)) if a == b}
        for i, (a, b) in enumerate(pairwise(row)):  # a pair that meets needs smaller steps on both sides
            if b is not None and a >= b:
                wrong |= {k for k in (i - 1, i) if 0 <= k < len(new)}
        if not wrong:
            break
        for i in wrong:
            finer[i] += 1
            new[i] = _round(old[i], targets[i], finer[i])
    return new


def _round(old: Decimal, target: Fraction, finer: int) -> Decimal:
    number = old.normalize()
    places = min(number.as_tuple().exponent, number.adjusted() - 1) - finer
    if places < 0 and old == old.to_integral_value():
        places = min(0, number.adjusted() + 1 - finer)  # a macro rounds what it puts into a Long, so whole numbers wait for their neighbours
    return Decimal(f"{floor(target / Fraction(10) ** places + Fraction(1, 2))}E{places}")
