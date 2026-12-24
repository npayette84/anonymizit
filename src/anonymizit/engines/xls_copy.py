"""The copy of an .xls file that LibreOffice gets. It holds nothing that could make LibreOffice open another file.

A shape can name the file of a picture, and a picture can be a text that names more files. So this follows the records the
way LibreOffice does: a piece of a drawing that it would pass over has no number any more, and a drawing whose parts do not
add up is taken out whole. Nothing changes its length, so every place that the file names stays right.
"""

from __future__ import annotations

import io
import struct
from bisect import bisect_right
from collections.abc import Iterator
from dataclasses import dataclass

from PIL import Image

from ..errors import Unsupported
from .image import COVER

_BEGIN, _BEGINS, _END = 0x809, {0x09, 0x209, 0x409, 0x809}, 0x0A  # a part begins in another way in each version of the format
_SHEET, _MORE, _ROW = 0x85, 0x3C, 0x208
_VIEW, _VIEW_END = 0x1AA, 0x1AB  # how one person looks at the sheet. LibreOffice passes over all of it
_BLOCK, _BLOCK_END, _FILL = 0x1033, 0x1034, 0x1066  # in a chart
_PICTURES, _SHAPES, _SELECTED, _OBJECT, _OLD_PICTURE, _TEXT, _BACKGROUND = 0xEB, 0xEC, 0xED, 0x5D, 0x7F, 0x1B6, 0xE9
_OF_DRAWINGS = {_SHAPES, _SELECTED, _OBJECT, _OLD_PICTURE, _TEXT, _END}  # what goes on behind these can only be a drawing
_NOBODY = 0x0EEE  # no record has this number, so every program passes over it
_GROUPS, _STORE, _STORED = {0xF000, 0xF001, 0xF002, 0xF003, 0xF004, 0xF005}, 0xF001, 0xF007  # parts of a drawing that hold others
_PICTURE_DATA = range(0xF018, 0xF118)
_LISTS = {0xF00B, 0xF121, 0xF122}  # the settings of a shape
_FILES = {0x105, 0x187, 0x1C6}  # settings with the file of a picture: in the shape, its background or its line
_INSIDE = {0x8104, 0x8186, 0x81C5}  # settings that hold a whole picture themselves
_NOTHING = b"\x30\xc1"  # the number of a setting that means nothing
# How a picture made of dots begins, for each kind. Any other kind can hold lines, texts and more files.
_DOTS = {0x46A: (b"\xff\xd8\xff",), 0x6E2: (b"\xff\xd8\xff",), 0x6E0: (b"\x89PNG\r\n\x1a\n",), 0x6E4: (b"II*\0", b"MM\0*"), 0x7A8: (b"\x28\0\0\0",)}
_DEEPEST = 50  # parts in parts
_MOST_SETTINGS, _MOST_PIECES = 5_000_000, 1_000_000
_MOST_BANDS = 200  # rows with a look of their own beside rows without. LibreOffice needs megabytes for each


@dataclass
class Copy:
    data: bytes = b""
    linked: int = 0  # pictures that stood in other files
    lost: int = 0  # drawings that nobody can read
    covered: int = 0  # pictures that are not made of dots
    plain_rows: bool = False  # whole rows lost their look


class _Broken(Exception):
    """The parts of a drawing do not add up."""


def safe_copy(data: bytes) -> Copy:
    copy = _copied(data)
    left = _copied(copy.data)
    if left.linked or left.lost or left.covered:  # nothing may be left for a second look
        raise _damaged()
    return copy


def _damaged() -> Unsupported:
    return Unsupported("this file cannot be opened. It is damaged")


def _copied(data: bytes) -> Copy:
    book, copy, most = _Book(data), Copy(), _MOST_SETTINGS
    for drawing in book.drawings:
        try:
            lists, stored = drawing.parts()
        except _Broken:
            drawing.take_out()
            copy.lost += 1
            continue
        most -= sum(count for _, count in lists)
        if most < 0:
            raise _damaged()
        copy.linked += sum(drawing.without_file(*each) for each in lists)
        copy.covered += sum(drawing.only_dots(*each) for each in stored)
    copy.plain_rows = book.plain_rows()
    copy.data = bytes(book.out)
    return copy


class _Drawing:
    """It is cut into records, anywhere. This is the whole of it, and where each piece stands."""

    def __init__(self, out: bytearray) -> None:
        self.out, self.data, self.where, self.broken = out, bytearray(), [], False

    def add(self, at: int, size: int) -> None:
        self.where.append((len(self.data), at + 4))
        self.data += self.out[at + 4 : at + 4 + size]
        if len(self.where) > _MOST_PIECES:
            raise _damaged()

    def take_out(self) -> None:
        for _, at in self.where:
            struct.pack_into("<H", self.out, at - 4, _NOBODY)

    def _write(self, at: int, new: bytes) -> None:
        self.data[at : at + len(new)] = new
        number = bisect_right(self.where, (at, len(self.out))) - 1
        while new:  # a record can end in the middle
            begin, stands = self.where[number]
            end = self.where[number + 1][0] if number + 1 < len(self.where) else len(self.data)
            piece, new = new[: end - at], new[end - at :]
            self.out[stands + at - begin : stands + at - begin + len(piece)] = piece
            at, number = at + len(piece), number + 1

    def parts(self) -> tuple[list[tuple[int, int]], list[tuple[int, int]]]:
        """Where each list of settings begins and how many it has, and where each stored picture begins and its length."""
        lists, stored, at, ends = [], [], 0, [(len(self.data), 0)]
        while len(ends) > 1 or at < ends[-1][0]:
            end, inside = ends[-1]
            if at == end:
                ends.pop()
                continue
            if self.broken or at + 8 > end:
                raise _Broken
            first, kind, size = struct.unpack_from("<HHI", self.data, at)
            at += 8
            if at + size > end or (kind in _GROUPS) != (first & 0xF == 0xF) or (kind == _STORED) != (inside == _STORE) or kind in _PICTURE_DATA:
                raise _Broken
            if kind in _LISTS:
                if (first >> 4) * 6 > size:
                    raise _Broken
                lists.append((at, first >> 4))
            if kind == _STORED:
                if size < 36 or 36 < size < 44 or first & 0xF != 2:
                    raise _Broken
                stored.append((at, size))
            if kind in _GROUPS:
                ends.append((at + size, kind))
                if len(ends) > _DEEPEST:
                    raise _Broken
            else:
                at += size
        return lists, stored

    def without_file(self, at: int, count: int) -> bool:
        """Each setting is a number and four bytes. Whether a picture is gone with it."""
        held, files = {}, []
        for n, (key, value) in enumerate(struct.iter_unpack("<HI", bytes(self.data[at : at + 6 * count]))):
            if key & 0x3FFF in _FILES or key & 0xBFFF in _INSIDE:
                self._write(at + 6 * n, _NOTHING)
            if key & 0x3FFF in _FILES and value > 2:  # charts have it without any letters
                files.append(key & 0x3FFF)
            held[key & 0x3FFF] = value
        # The setting before it is the picture itself, when it is in the file. Then the other one only says where it came from.
        return any(not held.get(key - 1) for key in files)

    def only_dots(self, at: int, size: int) -> bool:
        """Exchanges a stored picture for a grey one, unless it is made of dots. Whether it did."""
        if self.data[at + 28 : at + 32] != bytes(4):  # it could stand somewhere else, also inside another picture
            self._write(at + 28, bytes(4))
        if not any(self.data[at + 36 : at + min(size, 44)]):  # there is none
            return False
        first, _, length = struct.unpack_from("<HHI", self.data, at + 36)
        begins = at + 44 + 17 + (first >> 4 & 1) * 16
        if 44 + length <= size and any(self.data.startswith(start, begins) for start in _DOTS.get(first >> 4 & 0xFFE, ())):
            return False
        room = size - 44
        grey = struct.pack("<HHI", 0x6E0 << 4, 0xF01E, room) + bytes(17) + _grey()
        self._write(at + 20, struct.pack("<I", size - 36))
        self._write(at + 33, b"\0")  # it has no name
        self._write(at + 36, (grey if len(grey) <= room + 8 else b"").ljust(room + 8, b"\0"))
        return True


def _grey() -> bytes:
    out = io.BytesIO()
    Image.new("RGB", (8, 8), COVER).save(out, "PNG")
    return out.getvalue()


class _Part:
    """A sheet, or a chart inside it."""

    def __init__(self, out: bytearray) -> None:
        self.drawing = _Drawing(out)
        self.goes_on = False  # whether the next record can still belong to the drawing
        self.before = 0  # the last record that does not only carry on another one
        self.blocks = 0
        self.chart_follows = False
        self.letters = self.looks = self.picture = 0  # what still has to come, before the drawing goes on


class _Book:
    def __init__(self, data: bytes) -> None:
        self.data, self.out = data, bytearray(data)
        self.drawings: list[_Drawing] = []
        self.rows: list[tuple[int, int]] = []  # the sheet, and where the record stands
        pictures, sheets, places = _Drawing(self.out), [], []
        for at, kind, size, part, before in self._walk(0):
            if part > 1 or (kind == _BEGIN and data[at + 6 : at + 8] != b"\5\0"):
                raise _damaged()
            if kind == _SHEET:
                sheets.append(struct.unpack_from("<I", data, at + 4)[0])
            if kind == _PICTURES or (kind == _MORE and before == _PICTURES):
                pictures.add(at, size)
            end = at + 4 + size
        places.append((0, end))
        for start in sheets:
            for at, kind, size, part, before in self._walk(start):
                if kind == _ROW and size >= 16 and part == 1:
                    self.rows.append((start, at))
                if kind == _PICTURES or (kind == _MORE and before == _PICTURES):
                    self._pass_over(at)
                end = at + 4 + size
            places.append((start, end))
        places.sort()
        if any(end > start for (_, end), (start, _) in zip(places, places[1:])):  # what is right for one could change the other
            raise _damaged()
        self.drawings.append(pictures)

    def _pass_over(self, at: int) -> None:
        struct.pack_into("<H", self.out, at, _NOBODY)

    def _walk(self, at: int) -> Iterator[tuple[int, int, int, int, int]]:
        """Each record of a part up to its end: its place, kind and size, how deep it stands, and the kind before it."""
        parts, fill, view = [], None, False
        while True:
            if at + 4 > len(self.data):
                raise _damaged()
            kind, size = struct.unpack_from("<HH", self.data, at)
            if at + 4 + size > len(self.data) or (not parts and kind != _BEGIN) or len(parts) > _DEEPEST:
                raise _damaged()
            if kind in _BEGINS | {_END} and (view or (parts and parts[-1].blocks)):  # LibreOffice would not see it
                raise _damaged()
            if kind in _BEGINS:
                if parts:
                    parts[-1].goes_on &= parts[-1].chart_follows and kind == _BEGIN
                    parts[-1].chart_follows = False
                parts.append(_Part(self.out))
                self.drawings.append(parts[-1].drawing)
            part = parts[-1]
            yield at, kind, size, len(parts), part.before
            if kind == _VIEW:
                view = True
            elif kind == _VIEW_END:
                view = False
            if kind == _FILL:
                if part.before != _FILL:
                    fill = _Drawing(self.out)
                    self.drawings.append(fill)
                fill.add(at, size)
                self._drawn(part, kind, at, size, view)
            elif kind == _MORE and part.before == _FILL:
                fill.add(at, size)
            elif kind == _MORE:
                self._more(part, at, size, view)
            elif kind == _END:
                parts.pop()
                if not parts:
                    return
                parts[-1].before = _END
            elif kind not in _BEGINS:
                self._drawn(part, kind, at, size, view)
            if kind != _MORE:
                parts[-1].before = kind
            at += 4 + size

    def _drawn(self, part: _Part, kind: int, at: int, size: int, view: bool) -> None:
        """What a record that does not carry on another one means for the drawing."""
        part.letters = part.looks = part.picture = 0
        part.chart_follows = False
        part.blocks = max(0, part.blocks + (kind == _BLOCK) - (kind == _BLOCK_END))
        body = self.data[at + 4 : at + 4 + size]
        seen = not view and not part.blocks
        if kind == _SHAPES and seen or kind == _SELECTED and part.goes_on:
            part.goes_on = True
            part.drawing.add(at, size)
        elif kind == _OBJECT and part.goes_on:
            part.chart_follows = size >= 10 and body[:2] == b"\x15\0" and body[2:4] >= b"\6\0" and body[4:6] == b"\5\0"
        elif kind == _OLD_PICTURE and part.goes_on and part.before == _OBJECT:
            part.picture = struct.unpack_from("<I", body, 4)[0] - (size - 8) if size >= 8 else -1
            part.drawing.broken |= part.picture < 0
        elif kind == _TEXT and part.goes_on:
            part.letters, part.looks = struct.unpack_from("<HH", body, 10) if size == 18 else (0, 0)
            part.drawing.broken |= size != 18
        else:
            part.goes_on = False
            if kind in {0, _SHAPES, _SELECTED, _OLD_PICTURE} or (kind == _BACKGROUND and body[:2] != b"\x09\0"):
                self._pass_over(at)

    def _more(self, part: _Part, at: int, size: int, view: bool) -> None:
        if part.goes_on and part.letters:
            part.drawing.broken |= size < 1 or part.letters * (1 + (self.data[at + 4] & 1)) > size - 1
            part.letters = 0
        elif part.goes_on and part.looks:
            part.drawing.broken |= size != part.looks
            part.looks = 0
        elif part.goes_on and part.picture:
            part.picture -= size
            part.drawing.broken |= part.picture < 0
        elif part.goes_on:
            part.drawing.add(at, size)
        elif part.before in _OF_DRAWINGS:
            self._pass_over(at)

    def plain_rows(self) -> bool:
        """LibreOffice needs gigabytes when many rows have a look of their own. The cells keep theirs."""
        looks = {}
        for sheet, at in self.rows:
            row, look = struct.unpack_from("<H12xH", self.data, at + 4)
            looks[sheet, row] = 1 + (look & 0xFFF) if self.data[at + 16] & 0x80 else 0
        if sum(look != looks.get((sheet, row - 1), 0) for (sheet, row), look in looks.items()) <= _MOST_BANDS:
            return False
        for _, at in self.rows:
            self.out[at + 16] &= 0x7F
        return True
