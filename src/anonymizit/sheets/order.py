"""In which order the lines of a pivot table stand. A program that refreshes a table sorts it again, and a formula beside it
reads a place and not a name. So a table only goes on sorting when that leaves every line where it is.
"""

from __future__ import annotations

import heapq
import unicodedata
from collections import defaultdict
from graphlib import CycleError, TopologicalSorter
from itertools import pairwise

from .formula import Error
from .pivot import MOVED, VALUES, Line, NotKnown, Table, is_number


def runs(lines: list[Line]) -> dict[int, list[list[int]]]:
    """For each field: its items in the order in which they are shown, one list for each place in which it starts anew."""
    found: dict[int, dict[tuple, list[int]]] = defaultdict(dict)
    for line in lines:
        for depth, (field, item) in enumerate(line.items):
            one = found[field].setdefault(line.items[:depth], [])
            if not one or one[-1] != item:
                one.append(item)
    return {field: list(by_parent.values()) for field, by_parent in found.items()}


def as_shown(listed: list[int], shown: list[list[int]]) -> list[int]:
    """The list of items that puts the lines where they stand. It stays as it is when it does that already."""
    place = {item: i for i, item in enumerate(listed)}
    if all(place[a] < place[b] for run in shown for a, b in pairwise(run)):
        return listed
    order = TopologicalSorter({item: () for item in listed})
    for run in shown:
        for a, b in pairwise(run):
            order.add(b, a)
    try:
        order.prepare()
    except CycleError:  # sorted by an amount, the customers of the East can stand in another order than those of the West
        raise NotKnown(MOVED) from None
    out, ready = [], []
    while order.is_active():
        for item in order.get_ready():
            heapq.heappush(ready, place[item])
        out.append(listed[heapq.heappop(ready)])
        order.done(out[-1])
    return out


def values_in_order(shown: list[object], down: bool) -> bool:
    """Whether these numbers go up, or down. Two that are the same could change places."""
    return all(map(is_number, shown)) and all((a > b) if down else (a < b) for a, b in pairwise(shown))


def labels_in_order(labels: list[object], down: bool) -> bool:
    """Whether Excel would sort these items to where they stand. Where programs or languages sort in other ways, the answer is no."""
    if down and any(not is_number(label) and not isinstance(label, str) for label in labels):
        return False
    return all(_before(*((b, a) if down else (a, b))) for a, b in pairwise(labels))


def _before(a: object, b: object) -> bool:
    """Numbers, texts, FALSE and TRUE, errors, and empty cells at the end."""
    kinds = [4 if v is None else 3 if isinstance(v, Error) else 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0 for v in (a, b)]
    if kinds[0] != kinds[1]:
        return kinds[0] < kinds[1]
    return _text_before(a, b) if kinds[0] == 1 else kinds[0] in {0, 2} and a < b


def _text_before(a: str, b: str) -> bool:
    a, b = ("".join(c for c in unicodedata.normalize("NFKD", text) if not unicodedata.combining(c)).casefold() for text in (a, b))
    for c, d in zip(a, b):
        if c == d:
            continue
        kinds = [_kind(c), _kind(d)]
        return kinds in (["digit", "letter"], ["sign", "letter"]) or (kinds[0] == kinds[1] in {"digit", "letter"} and c < d)
    return len(a) < len(b) and _kind(b[len(a)]) != "unsure"


def _kind(sign: str) -> str:
    """Excel looks past a hyphen and an apostrophe."""
    if not sign.isascii() or sign in "-'":
        return "unsure"
    return "digit" if sign.isdigit() else "letter" if sign.isalpha() else "sign"


def labels_of(table: Table, field: int, items: list[int]) -> list[object] | None:
    """What the items are sorted by: their names, or for months and ranges their place. None when somebody gave one another name."""
    one = table.cache.fields[field]
    if one.group and one.group.by != "list":
        return items
    if any((field, item) in table.captions for item in items):
        return None
    return [table.cache.items(field)[item] for item in items]


def amounts_of(table: Table, field: int, data: int) -> list[list[tuple[int, int] | None]]:
    """The cells with the amounts that the items are sorted by, in the order in which they are shown. None is one that the table does not show."""
    found = []
    for lines in (table.rows, table.columns):
        cells: dict[tuple, dict[int, tuple[int, int] | None]] = defaultdict(dict)
        for line in lines:
            for depth, (f, item) in enumerate(line.items):
                if f == field:
                    above = frozenset(one for one in line.items[: depth + 1] if one[0] != VALUES)
                    cells[line.items[:depth]].setdefault(item, table.cell_of(data, above))
        found += [list(some.values()) for some in cells.values()]
    return found
