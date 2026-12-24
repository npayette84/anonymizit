"""Reads the container that Office used before 2007: a small disk in one file, with folders and streams.

A stream can be exchanged for another one of the same length. A file that points in circles or outside itself is damaged, and is refused.
"""

from __future__ import annotations

import struct

from ..errors import Unsupported

MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_MARK = 0xFFFFFFFA  # this and larger numbers are marks, not sectors
_STREAM, _ROOT = 2, 5
_DEEPEST = 20  # folders in folders. Office needs four


class Container:
    """The names are paths in small letters, because Office does not look at capitals: _vba_project_cur/vba/dir."""

    def __init__(self, data: bytes) -> None:
        self._data = data
        self._streams: dict[str, tuple[int, int]] = {}  # where each one starts, and how long it is
        self.names: set[str] = set()  # folders too
        try:
            self._open()
        except (struct.error, IndexError, UnicodeDecodeError, ValueError) as error:
            raise Unsupported("this file cannot be opened. It is damaged") from error

    def __contains__(self, name: str) -> bool:
        return name.casefold() in self.names

    def read(self, name: str) -> bytes:
        start, size = self._streams[name.casefold()]
        try:
            small = size < self._cutoff
            found = self._chain(self._small if small else self._disk, self._small_table if small else self._table, start, 64 if small else self._sector, size)
        except (struct.error, IndexError, ValueError) as error:
            raise Unsupported("this file cannot be opened. It is damaged") from error
        return found[:size]

    def exchanged(self, name: str, new: bytes) -> bytes:
        """The whole file with another text of the same length in this stream."""
        start, size = self._streams[name.casefold()]
        if len(new) != size:
            raise ValueError
        out, small = bytearray(self._data), size < self._cutoff
        table, step = (self._small_table, 64) if small else (self._table, self._sector)
        holds = []  # the sectors in which the small ones stand
        number = self._small_start
        while small and number < _MARK and len(holds) * self._sector < len(self._small):
            holds.append(number)
            number = self._table[number]
        for at in range(0, size, step):
            place = (holds[start * 64 // self._sector] + 1) * self._sector + start * 64 % self._sector if small else (start + 1) * self._sector
            piece = new[at : at + step]
            out[place : place + len(piece)] = piece
            start = table[start]
        return bytes(out)

    def _open(self) -> None:
        data = self._data
        shift = struct.unpack_from("<H", data, 30)[0]
        if data[:8] != MAGIC or shift not in (9, 12):
            raise ValueError
        self._sector = 1 << shift
        self._disk = memoryview(data)[self._sector :]
        tables, folder, self._cutoff, small, more = (struct.unpack_from("<I", data, at)[0] for at in (44, 48, 56, 60, 68))
        places = list(struct.unpack_from("<109I", data, 76))
        seen = set()
        while more < _MARK:  # a large file has more of them in sectors of their own
            if more in seen:
                raise ValueError
            seen.add(more)
            *rest, more = struct.unpack(f"<{self._sector // 4}I", self._one(self._disk, more, self._sector))
            places += rest
        places = [place for place in places if place < _MARK]
        if len(places) < tables or len(set(places[:tables])) < tables:  # a small file could name the same one without end
            raise ValueError
        self._table = self._numbers(b"".join(self._one(self._disk, place, self._sector) for place in places[:tables]))
        entries = self._chain(self._disk, self._table, folder, self._sector)
        self._small_table = self._numbers(self._chain(self._disk, self._table, small, self._sector))
        if entries[66] != _ROOT:
            raise ValueError
        self._small_start, size = struct.unpack_from("<II", entries, 116)
        self._small = memoryview(self._chain(self._disk, self._table, self._small_start, self._sector, size))
        self._walk(entries)

    @staticmethod
    def _numbers(data: bytes) -> tuple[int, ...]:
        return struct.unpack(f"<{len(data) // 4}I", data)

    @staticmethod
    def _one(disk: memoryview, number: int, size: int) -> bytes:
        found = bytes(disk[number * size : (number + 1) * size])
        if not found:
            raise ValueError
        return found.ljust(size, b"\0")  # the last sector can be cut short

    def _chain(self, disk: memoryview, table: tuple[int, ...], start: int, size: int, wanted: int | None = None) -> bytes:
        out, seen = [], set()
        while start < _MARK and (wanted is None or len(out) * size < wanted):
            if start in seen:
                raise ValueError
            seen.add(start)
            out.append(self._one(disk, start, size))
            start = table[start]
        if wanted is not None and len(out) * size < wanted:
            raise ValueError
        return b"".join(out)

    def _walk(self, entries: bytes) -> None:
        waiting, seen = [(struct.unpack_from("<I", entries, 76)[0], "")], set()
        while waiting:
            number, folder = waiting.pop()
            if number >= _MARK:
                continue
            at = number * 128
            if number in seen or at + 128 > len(entries) or folder.count("/") > _DEEPEST:
                raise ValueError
            seen.add(number)
            length = struct.unpack_from("<H", entries, at + 64)[0]
            name = folder + entries[at : at + max(0, min(length, 64) - 2)].decode("utf-16-le").casefold()
            before, after, inside = struct.unpack_from("<III", entries, at + 68)
            waiting += [(before, folder), (after, folder), (inside, name + "/")]
            if name in self.names:  # nobody could say which one another program reads
                raise ValueError
            self.names.add(name)
            if entries[at + 66] == _STREAM:
                self._streams[name] = struct.unpack_from("<II", entries, at + 116)
