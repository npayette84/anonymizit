"""Compound files (MS-CFB): the small file system inside one file that holds the macros of a workbook.

Reading is strict. Writing starts from nothing, so no old sector, no date and no deleted stream of the source can stay.
"""

from __future__ import annotations

import struct

from ..errors import Unsupported

MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_FREE, _END, _FAT, _DIFAT, _NONE = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFC, 0xFFFFFFFF
_SECTOR, _MINI, _CUTOFF = 512, 64, 4096
_ENTRY = struct.Struct("<64sHBBIII16sIQQIQ")
_STORAGE, _STREAM, _ROOT = 1, 2, 5
_HEADER_FATS = 109
MAX_FILE = 60_000_000
MAX_ENTRIES = 20_000
MAX_DEPTH = 8

Tree = dict[str, "bytes | Tree"]  # a stream, or a storage with more of them


class _Reader:
    """Every sector belongs to one chain. A chain that meets a used sector is a loop or a lie, so the file is refused."""

    def __init__(self, data: bytes) -> None:
        if len(data) > MAX_FILE or len(data) < _SECTOR or data[:8] != MAGIC:
            raise _damaged()
        shift, mini_shift = struct.unpack_from("<HH", data, 30)
        if shift not in {9, 12} or mini_shift != 6:
            raise _damaged()
        self.data, self.size = data, 1 << shift
        self.used: set[int] = set()
        fats, first_entry, _, cutoff, first_mini, _, first_difat, _ = struct.unpack_from("<IIIIIIII", data, 44)
        if cutoff != _CUTOFF:
            raise _damaged()
        self.fat = self._fat(fats, first_difat)
        self.entries = self._entries(self._chain(first_entry))
        self.mini_fat = _numbers(self._chain(first_mini))
        self.used_mini: set[int] = set()
        root = self.entries[0]
        if root[2] != _ROOT:
            raise _damaged()
        self.mini = self._chain(root[11]) if root[12] else b""

    def _sector(self, number: int) -> bytes:
        start = (number + 1) * self.size
        if number in self.used or start >= len(self.data):
            raise _damaged()
        self.used.add(number)
        return self.data[start : start + self.size].ljust(self.size, b"\0")  # the last sector of a file can be cut short

    def _fat(self, count: int, difat: int) -> list[int]:
        places = list(struct.unpack_from(f"<{_HEADER_FATS}I", self.data, 76))
        while difat not in {_END, _FREE}:
            block = _numbers(self._sector(difat))
            places += block[:-1]
            difat = block[-1]
        places = [place for place in places if place != _FREE]
        if len(places) < count:
            raise _damaged()
        return [number for place in places[:count] for number in _numbers(self._sector(place))]

    def _chain(self, number: int) -> bytes:
        out = []
        while number not in {_END, _FREE}:
            out.append(self._sector(number))
            if number >= len(self.fat):
                raise _damaged()
            number = self.fat[number]
        return b"".join(out)

    def _entries(self, data: bytes) -> list[tuple]:
        if not data or len(data) > MAX_ENTRIES * 128:
            raise _damaged()
        return [_ENTRY.unpack_from(data, at) for at in range(0, len(data) - 127, 128)]

    def _stream(self, number: int, size: int) -> bytes:
        if size == 0:
            return b""
        if size > len(self.data):
            raise _damaged()
        if size >= _CUTOFF:
            found = self._chain(number)
        else:
            out = []
            while number != _END:
                if number in self.used_mini or number >= len(self.mini_fat) or (number + 1) * _MINI > len(self.mini):
                    raise _damaged()
                self.used_mini.add(number)
                out.append(self.mini[number * _MINI : (number + 1) * _MINI])
                number = self.mini_fat[number]
            found = b"".join(out)
        if len(found) < size:
            raise _damaged()
        return found[:size]

    def tree(self) -> Tree:
        out: Tree = {}
        seen = {0}
        waiting = [(self.entries[0][6], out, 0)]
        while waiting:
            number, folder, depth = waiting.pop()
            if number == _NONE:
                continue
            if number in seen or number >= len(self.entries) or depth > MAX_DEPTH:
                raise _damaged()
            seen.add(number)
            raw, length, kind, _, left, right, child, _, _, _, _, start, size = self.entries[number]
            waiting += [(left, folder, depth), (right, folder, depth)]
            if not 2 <= length <= 64 or kind not in {_STORAGE, _STREAM}:
                raise _damaged()
            name = raw[: length - 2].decode("utf-16-le", "replace")
            if name in folder:
                raise _damaged()
            if kind == _STORAGE:
                folder[name] = inside = {}
                waiting.append((child, inside, depth + 1))
            else:
                folder[name] = self._stream(start, size & 0xFFFFFFFF if self.size == _SECTOR else size)
        return out


def _damaged() -> Unsupported:
    return Unsupported("the macros in this file cannot be read. They may be damaged")


def _numbers(data: bytes) -> list[int]:
    return list(struct.unpack(f"<{len(data) // 4}I", data))


def read(data: bytes) -> Tree:
    """The storages and streams of a compound file. Anything that does not add up is refused."""
    return _Reader(data).tree()


# --- writing ------------------------------------------------------------------------------------------------


class _Entry:
    def __init__(self, name: str, kind: int, data: bytes = b"") -> None:
        self.name, self.kind, self.data = name, kind, data
        self.left = self.right = self.child = _NONE
        self.black = True
        self.start, self.size = 0, 0


def _sort_key(name: str) -> tuple[int, str]:
    """The format orders names by their length first."""
    return len(name.encode("utf-16-le")), name.upper()


def _add(entries: list[_Entry], tree: Tree) -> int:
    """Puts one folder in the list, as the balanced tree that the format asks for. Gives back its top."""
    names = sorted(tree, key=_sort_key)
    first = len(entries)
    for name in names:
        inside = tree[name]
        entries.append(_Entry(name, _STREAM, inside) if isinstance(inside, bytes) else _Entry(name, _STORAGE))
    deepest = len(names).bit_length() - 1
    full = len(names) + 1 == 1 << (deepest + 1)

    def top(low: int, high: int, depth: int) -> int:
        if low >= high:
            return _NONE
        middle = (low + high) // 2
        entry = entries[first + middle]
        entry.black = full or depth < deepest  # only the last row that is not full is red
        entry.left, entry.right = top(low, middle, depth + 1), top(middle + 1, high, depth + 1)
        return first + middle

    root = top(0, len(names), 0)
    for i, name in enumerate(names):
        if not isinstance(tree[name], bytes):
            entries[first + i].child = _add(entries, tree[name])
    return root


def _padded(data: bytes, size: int, filler: bytes = b"\0") -> bytes:
    return data + filler * (-len(data) % size)


def _linked(start: int, count: int) -> list[int]:
    return [*range(start + 1, start + count), _END] if count else []


def write(tree: Tree) -> bytes:
    """A new compound file with these streams and nothing else."""
    root = _Entry("Root Entry", _ROOT)
    entries = [root]
    root.child = _add(entries, tree)

    body: list[bytes] = []
    chain: list[int] = []

    def put(data: bytes) -> int:
        start = len(chain)
        body.append(_padded(data, _SECTOR))
        chain.extend(_linked(start, -(-len(data) // _SECTOR)))
        return start if data else _END

    small, mini_chain = b"", []
    for entry in entries:
        entry.size = len(entry.data)
        if entry.kind != _STREAM:
            continue
        if entry.size >= _CUTOFF:
            entry.start = put(entry.data)
        elif entry.size:
            entry.start = len(mini_chain)
            mini_chain += _linked(entry.start, -(-entry.size // _MINI))
            small += _padded(entry.data, _MINI)
        else:
            entry.start = _END
    root.start, root.size = put(small), len(small)
    first_mini = put(_padded(struct.pack(f"<{len(mini_chain)}I", *mini_chain), _SECTOR, b"\xff"))
    minis = -(-len(mini_chain) // (_SECTOR // 4))

    table = b""
    for entry in entries:
        name = entry.name.encode("utf-16-le")
        table += _ENTRY.pack(name, len(name) + 2, entry.kind, entry.black, entry.left, entry.right, entry.child, b"", 0, 0, 0, entry.start, entry.size)
    unused = _ENTRY.pack(b"", 0, 0, 0, _NONE, _NONE, _NONE, b"", 0, 0, 0, 0, 0)
    first_entry = put(_padded(table, _SECTOR, unused) if len(table) % _SECTOR else table)

    a_sector = _SECTOR // 4  # numbers in one
    fats = more = 0  # sectors for the table, and sectors that say where the table is, when it is long
    while fats * a_sector < len(chain) + fats + more:
        fats += 1
        more = -(-max(0, fats - _HEADER_FATS) // (a_sector - 1))
    fat = [*range(len(chain), len(chain) + fats)]
    first_more = len(chain) + fats
    chain += [_FAT] * fats + [_DIFAT] * more
    body.append(_padded(struct.pack(f"<{len(chain)}I", *chain), _SECTOR, b"\xff"))
    for number in range(more):
        listed = fat[_HEADER_FATS + number * (a_sector - 1) :][: a_sector - 1]
        follows = first_more + number + 1 if number + 1 < more else _END
        body.append(struct.pack(f"<{a_sector}I", *listed, *[_FREE] * (a_sector - 1 - len(listed)), follows))
    header = MAGIC + bytes(16) + struct.pack("<HHHHH6xIIIIIIIII", 0x3E, 3, 0xFFFE, 9, 6, 0, fats, first_entry, 0, _CUTOFF, first_mini, minis, first_more if more else _END, more)
    header += struct.pack(f"<{_HEADER_FATS}I", *fat[:_HEADER_FATS], *[_FREE] * (_HEADER_FATS - len(fat[:_HEADER_FATS])))
    return header + b"".join(body)
