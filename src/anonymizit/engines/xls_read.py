"""Reads what an .xls file says about its cells: what was typed, and what each formula showed.

Another program turns the file into .xlsx. With this, its work can be checked, and put right where it is known to go wrong.
"""

from __future__ import annotations

import re
import struct
from bisect import bisect_right
from collections.abc import Iterator
from dataclasses import dataclass, field

from ..errors import Unsupported
from ..sheets.formula import Error
from .ole import Container

# How many bytes follow each sign of a formula. Texts, jumps and signs without anything behind them are not in the list.
_BEHIND = {
    0x01: 4, 0x02: 4, 0x1C: 1, 0x1D: 1, 0x1E: 2, 0x1F: 8, 0x20: 7, 0x21: 2, 0x22: 3, 0x23: 4, 0x24: 4, 0x25: 8, 0x26: 6, 0x27: 6, 0x28: 6, 0x29: 2, 0x2A: 4, 0x2B: 8, 0x2C: 4, 0x2D: 8,
    0x39: 6, 0x3A: 6, 0x3B: 10, 0x3C: 6, 0x3D: 10,
}
_BOF, _EOF, _PASSWORD, _SHEET, _BASE, _PRECISION, _SETUP, _VIEW, _PANES = 0x809, 0x0A, 0x2F, 0x85, 0x22, 0x0E, 0x81, 0x23E, 0x41
_FORMULA, _RESULT, _MORE, _ARRAY, _WHAT_IF = 0x06, 0x207, 0x3C, 0x221, 0x236
_NUMBER, _SHORT, _SHORTS, _TRUTH = 0x203, 0x27E, 0xBD, 0x205
_TEXT, _OLD_TEXTS, _ALL_TEXTS = 0xFD, {0x204, 0xD6}, 0xFC
_ERRORS = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!", 0x2A: "#N/A"}
_COLOUR_RULES, _INPUT_RULE, _NAME = {0x1B1, 0x87A}, 0x1BE, 0x18
_FILES, _SHEETS_READ = 0x1AE, 0x17  # which files the formulas read, this one too, and which sheets of them
_SHARED = 0x4BC  # one formula for many cells
_CELLS, _CHART = 0x10, 0x20
_DELETED, _WITH_SHEET = {0x2A, 0x2B, 0x3C, 0x3D}, {0x3A, 0x3B}  # signs for cells that are gone, and for cells that are named with their sheet
_DRAWINGS = {0xEB, 0xEC}
_SETTINGS_LIST = re.compile(rb"(?s)(?=[\x03\x13\x23\x33\x43\x53\x63\x73\x83\x93\xa3\xb3\xc3\xd3\xe3\xf3].(?:\x0b\xf0|[\x21\x22]\xf1)....)")  # of a shape
_PICTURE_FILES = {0x105, 0x187, 0x1C6}  # settings with the file of a picture: in the shape, its background or its line
_MOST_FILLED = 1_000_000  # cells that formulas fill by themselves. LibreOffice takes gigabytes for more, from a file of a few bytes
_LONGEST = 32_767  # letters in a cell
_PART_INSIDE = -1  # no number of the format: the beginning of a part inside another one

Place = tuple[int, int]  # row and column, from 1
Name = tuple[int | None, str]  # a name counts for one sheet, from 0, or for all of them. Two sheets can have the same one


@dataclass
class WhatIf:
    """A what-if table: Excel puts other numbers into one or two cells and shows what comes out."""

    first: Place
    last: Place
    by_row: bool
    both: bool
    inputs: tuple[Place, Place]


@dataclass
class OldSheet:
    is_chart: bool = False
    charts: int = 0
    typed: dict[Place, object] = field(default_factory=dict)
    results: dict[Place, object] = field(default_factory=dict)  # None when the file does not say
    leads: dict[Place, Place] = field(default_factory=dict)  # the cell that holds the formula, when that is another one
    arrays: set[Place] = field(default_factory=set)  # the cells whose formula fills others
    what_ifs: dict[Place, WhatIf] = field(default_factory=dict)
    frozen: tuple[int, int, Place] | None = None  # columns and rows that stay when somebody scrolls, and the first cell that moves
    colour_rules: int = 0
    input_rules: list[Place] = field(default_factory=list)  # what may be typed: the first cell of each rule
    with_errors: set[Place] = field(default_factory=set)  # formulas with an error like #REF! typed into them
    to_files: set[Place] = field(default_factory=set)  # formulas that read another file
    to_nowhere: set[Place] = field(default_factory=set)  # formulas that read cells somebody deleted

    filled_cells: int = 0  # how many cells the formulas for whole areas fill

    def filled(self, place: Place) -> bool:
        """Worked out by a formula that stands in another cell."""
        return self.leads.get(place, place) != place and self.leads[place] in self.arrays


@dataclass
class OldBook:
    sheets: list[OldSheet]
    starts_1904: bool = False
    names: int = 0  # names for cells and values that somebody made
    macros: set[Name] = field(default_factory=set)  # names of functions that a macro holds
    to_nowhere: set[Name] = field(default_factory=set)  # names for cells that somebody deleted
    as_shown: bool = False  # formulas count with the digits a cell shows


def without_links(data: bytes) -> tuple[bytes, int]:
    """The workbook without the places of pictures that stand in other files, and how many there were. LibreOffice would open them."""
    out, count, seen = bytearray(data), 0, set()
    starts = [0]
    while starts:
        at, drawing, where, before = starts.pop(), bytearray(), [], 0
        while at not in seen and at + 4 <= len(data):
            seen.add(at)
            kind, size = struct.unpack_from("<HH", data, at)
            if kind == _SHEET and size >= 4 and at + 8 <= len(data):
                starts.append(struct.unpack_from("<I", data, at + 4)[0])
            if kind in _DRAWINGS or (kind == _MORE and before in _DRAWINGS):  # a drawing is cut into records anywhere
                where.append((len(drawing), at + 4))
                drawing += data[at + 4 : at + 4 + size]
                kind = 0xEC
            before = kind
            at += 4 + size
        for start, length in _linked_pictures(drawing):
            count += 1
            for place in range(start, start + length):
                begin, held = where[bisect_right(where, (place, len(data))) - 1]
                out[held + place - begin] = 0
    return bytes(out), count


def _linked_pictures(drawing: bytes) -> Iterator[tuple[int, int]]:
    """Where a drawing names the file of a picture, and how long that name is. Shapes have lists of settings, with the long ones behind the list."""
    most = 5_000_000  # settings. A hostile file could have lists inside lists
    for found in _SETTINGS_LIST.finditer(drawing):
        at, count = found.start(), struct.unpack_from("<H", drawing, found.start())[0] >> 4
        behind = at + 8 + 6 * count
        if behind > len(drawing):
            continue
        most -= count
        if most < 0:
            raise Unsupported("this file cannot be opened. It is damaged")
        for key, size in struct.iter_unpack("<HI", drawing[at + 8 : behind]):
            if key & 0x8000:
                if key & 0x3FFF in _PICTURE_FILES and any(drawing[behind : behind + size]):
                    yield behind, min(size, len(drawing) - behind)
                behind += size


def has_macros(held: Container) -> bool:
    return any(name.split("/")[0] == "_vba_project_cur" for name in held.names)


def read_book(held: Container) -> OldBook:
    if "workbook" not in held:
        if "encryptedpackage" in held:
            raise Unsupported("this file is protected by a password. Take the password off and try again")
        if "book" in held:
            raise Unsupported("this workbook was saved by Excel 95 or older. Open it in Excel, save it as .xlsx and try again")
        raise Unsupported("this is not an Excel workbook. Open it in the program it comes from, save it as .xlsx and try again")
    try:
        return _book(held.read("workbook"))
    except (struct.error, IndexError, KeyError, ValueError) as error:
        raise Unsupported("this file cannot be opened. It is damaged") from error


def _records(data: bytes, at: int):
    """From the beginning of one part to its end. Of a chart inside a sheet, which is a part of its own, only the beginning."""
    depth = 0
    while True:
        kind, size = struct.unpack_from("<HH", data, at)
        body = data[at + 4 : at + 4 + size]
        if len(body) < size or (not depth and kind != _BOF):
            raise ValueError
        depth += (kind == _BOF) - (kind == _EOF)
        if not depth:
            return
        if depth == 1:
            yield kind, body
        elif kind == _BOF:
            yield _PART_INSIDE, body
        at += 4 + size


def _book(data: bytes) -> OldBook:
    book, places, texts, names, links, before = OldBook([]), [], [], [], _Links(), 0
    for kind, body in _records(data, 0):
        if kind == _BOF and struct.unpack_from("<H", body)[0] != 0x600:
            raise Unsupported("this workbook was saved by Excel 95 or older. Open it in Excel, save it as .xlsx and try again")
        if kind == _PASSWORD:
            raise Unsupported("this workbook, or its structure, is protected by a password. Take the password off in Excel and try again")
        if kind == _SHEET:
            places.append(struct.unpack_from("<IBB", body))
        if kind == _BASE:
            book.starts_1904 = body[:1] == b"\1"
        if kind == _ALL_TEXTS or (kind == _MORE and before == _ALL_TEXTS):
            texts.append(body)
            kind = _ALL_TEXTS
        if kind == _NAME:
            book.names += _is_a_name(body)
            names.append(body)
        if kind == _FILES:
            links.files.append(len(body) == 4 and body[2:] == b"\1\4")
        if kind == _SHEETS_READ or (kind == _MORE and before == _SHEETS_READ):
            links.listed += body[2:] if kind == _SHEETS_READ else body
            kind = _SHEETS_READ
        if kind == _PRECISION:
            book.as_shown = body[:1] == b"\0"
        before = kind
    for body in names:
        number = struct.unpack_from("<H", body, 8)[0]
        name = (number - 1 if number else None), _name(body).casefold()
        if body[0] & 0x0E:
            book.macros.add(name)
        if _reads(_after_name(body), links) & {"nowhere", "file"} == {"nowhere"}:
            book.to_nowhere.add(name)
    if len({at for at, _, _ in places}) < len(places):  # many sheets in one place would make much out of little
        raise ValueError
    texts = _Texts(texts).all() if texts else []
    for at, _, kind in places:
        if kind not in (0, 2):
            raise Unsupported("this file holds a macro sheet of Excel 4, which cannot be cleaned")
        book.sheets.append(_sheet(data, at, texts, links))
    if sum(one.filled_cells for one in book.sheets) > _MOST_FILLED:
        raise Unsupported(f"this workbook has formulas that fill more than {_MOST_FILLED:,} cells by themselves. Make their areas smaller and try again")
    if not book.sheets:
        raise ValueError
    return book


class _Texts:
    """The list of all texts. A long list goes on in other records, and a text can be cut anywhere."""

    def __init__(self, parts: list[bytes]) -> None:
        self.parts, self.part, self.at = parts, 0, 0

    def _next(self, size: int) -> bytes:
        out = b""
        while len(out) < size:
            piece = self.parts[self.part][self.at : self.at + size - len(out)]
            out += piece
            self.at += len(piece)
            if not piece:
                self.part, self.at = self.part + 1, 0
        return out

    def _letters(self, count: int, wide: int) -> str:
        out = ""
        while count:
            if self.at >= len(self.parts[self.part]):  # the rest begins with a new sign for its width
                self.part, self.at = self.part + 1, 1
                wide = self.parts[self.part][0] & 1
            piece = self.parts[self.part][self.at : self.at + count * (1 + wide)]
            self.at += len(piece)
            text = piece.decode("utf-16-le" if wide else "latin-1", "surrogatepass")
            count -= len(piece) // (1 + wide)
            out += text
        return out.encode("utf-16-le", "surrogatepass").decode("utf-16-le", "surrogatepass")  # one sign can be cut in two

    def all(self) -> list[str]:
        out = []
        for _ in range(struct.unpack_from("<I", self._next(8), 4)[0]):
            count, flags = struct.unpack("<HB", self._next(3))
            formats = struct.unpack("<H", self._next(2))[0] if flags & 8 else 0
            more = struct.unpack("<I", self._next(4))[0] if flags & 4 else 0
            out.append(self._letters(count, flags & 1))
            self._next(4 * formats + more)
        return out


def _signs(code: bytes):
    """The signs of a formula and where each begins. Signs for cells come in three kinds that say the same here."""
    at = 0
    while at < len(code):
        sign = code[at] if code[at] < 0x20 else code[at] & 0x1F | 0x20
        yield sign, at
        if sign == 0x17:  # a text in quotes
            at += 3 + code[at + 1] * (1 + (code[at + 2] & 1))
        elif sign == 0x19:  # a jump, or the spaces that somebody typed. After CHOOSE there is a list of them
            at += 4 + (2 * (struct.unpack_from("<H", code, at + 2)[0] + 1) if code[at + 1] & 4 else 0)
        elif sign == 0x18:
            return  # labels in place of cells, an old habit that LibreOffice does not read either
        else:
            at += 1 + _BEHIND.get(sign, 0)


@dataclass
class _Links:
    files: list[bool] = field(default_factory=list)  # whether each one is this file
    listed: bytearray = field(default_factory=bytearray)

    def place(self, number: int) -> str:
        """Where the cells are that a formula names with this number for their sheet."""
        if len(self.listed) < 6 * number + 6:
            return "file"
        file, first, last = struct.unpack_from("<Hhh", self.listed, 6 * number)
        here = file < len(self.files) and self.files[file]
        return "file" if not here else "nowhere" if min(first, last) < 0 else ""


def _reads(code: bytes, links: _Links) -> set[str]:
    """What there is to know about a formula: file when it reads another one, nowhere when it reads deleted cells, error when one is typed into it."""
    found = set()
    for sign, at in _signs(code):
        if sign in _DELETED:
            found.add("nowhere")
        elif sign in _WITH_SHEET:
            found.add(links.place(struct.unpack_from("<H", code, at + 1)[0]))
        elif sign == 0x1C and code[at + 1] != 0x2A:
            found.add("error")
    return found - {""}


def _short_number(packed: int) -> float:
    """A number in 30 bits: a whole number, or the front half of a long one, and perhaps a hundred times too large."""
    if packed & 2:
        value = float((packed >> 2) - (1 << 30 if packed & 0x80000000 else 0))
    else:
        value = struct.unpack("<d", struct.pack("<II", 0, packed & 0xFFFFFFFC))[0]
    return value / 100 if packed & 1 else value


def _result(body: bytes) -> object:
    if body[12:14] != b"\xff\xff":
        return struct.unpack_from("<d", body, 6)[0]
    kind, value = body[6], body[8]
    return {0: None, 1: bool(value), 2: Error(_ERRORS.get(value, "#N/A")), 3: ""}[kind]


def _words(body: bytes) -> str:
    """The first byte says whether each sign takes one byte or two."""
    return body[1:].decode("utf-16-le" if body[0] & 1 else "latin-1", "replace")


def _name(body: bytes) -> str:
    return _words(body[14 : 15 + body[3] * (1 + (body[14] & 1))])


def _after_name(body: bytes) -> bytes:
    """What the name stands for."""
    start = 15 + body[3] * (1 + (body[14] & 1))
    return body[start : start + struct.unpack_from("<H", body, 4)[0]]


def _is_a_name(body: bytes) -> bool:
    """Not one that Excel made itself, also for a function newer than the format, and not a function of a macro."""
    flags, size = struct.unpack_from("<HxxH", body)
    return bool(size) and not flags & 0x2E and not _name(body).startswith("_xl")


def _input_rule(body: bytes) -> Place | None:
    """Where a rule for what may be typed begins. None for one that allows everything and says nothing."""
    at, says = 4, False
    for _ in range(4):  # the titles and messages. One without letters is written as a zero
        size, wide = struct.unpack_from("<HB", body, at)
        says |= any(body[at + 3 : at + 3 + size * (1 + (wide & 1))])
        at += 3 + size * (1 + (wide & 1))
    for _ in range(2):  # the formulas
        at += 4 + struct.unpack_from("<H", body, at)[0]
    count, row, _, column = struct.unpack_from("<4H", body, at)
    return (row + 1, column + 1) if count and (body[0] & 0xF or says) else None


def _sheet(data: bytes, at: int, texts: list[str], links: _Links) -> OldSheet:
    sheet, last = OldSheet(), (0, 0)
    reads: dict[Place, set[str]] = {}

    def put(row: int, column: int, value: object) -> None:
        sheet.results.pop((row + 1, column + 1), None)
        sheet.typed[row + 1, column + 1] = value

    before, is_frozen = 0, False
    for kind, body in _records(data, at):
        if kind == _BOF:
            shape = struct.unpack_from("<H", body, 2)[0]
            if shape not in (_CELLS, _CHART):
                raise Unsupported("this file holds a macro sheet of Excel 4, which cannot be cleaned")
            sheet.is_chart = shape == _CHART
            sheet.charts += sheet.is_chart
        elif kind == _PART_INSIDE:
            sheet.charts += struct.unpack_from("<H", body, 2)[0] == _CHART
        elif kind == _SETUP and not sheet.is_chart and struct.unpack_from("<H", body)[0] & 0x10:
            raise Unsupported("this file holds a sheet that is a dialog of a macro, which cannot be cleaned")
        elif sheet.is_chart:
            continue
        elif kind == _VIEW:
            is_frozen = bool(body[0] & 8)
        elif kind == _PANES and is_frozen:
            across, down, row, column = struct.unpack_from("<4H", body)
            sheet.frozen = across, down, (row + 1, column + 1)
        elif kind in _COLOUR_RULES:
            sheet.colour_rules += 1
        elif kind == _INPUT_RULE:
            sheet.input_rules += [place for place in [_input_rule(body)] if place]
        elif kind == _FORMULA:
            row, column = struct.unpack_from("<HH", body)
            last = row + 1, column + 1
            sheet.typed.pop(last, None)
            sheet.results[last] = _result(body)
            reads[last] = _reads(body[22 : 22 + struct.unpack_from("<H", body, 20)[0]], links)
            if body[22:23] in (b"\1", b"\2"):  # not a formula, only the place of one
                row, column = struct.unpack_from("<HH", body, 23)
                sheet.leads[last] = row + 1, column + 1
        elif kind == _RESULT:
            sheet.results[last] = _words(body[2:])
        elif kind == _MORE and before in (_RESULT, _MORE) and isinstance(sheet.results.get(last), str):  # a long text goes on
            sheet.results[last] += _words(body)
            if len(sheet.results[last]) > _LONGEST:
                raise ValueError
        elif kind in {_ARRAY, _SHARED}:
            start = 14 if kind == _ARRAY else 10
            reads.setdefault(last, set()).update(_reads(body[start : start + struct.unpack_from("<H", body, start - 2)[0]], links))
            if kind == _ARRAY:
                sheet.arrays.add(last)
                top, bottom, left, right = struct.unpack_from("<HHBB", body)
                sheet.filled_cells += max(0, bottom - top + 1) * max(0, right - left + 1)
        elif kind == _WHAT_IF and len(body) == 16:  # LibreOffice writes longer ones, with the cells in other places
            top, bottom, left, right, flags, *spots = struct.unpack_from("<HHBB5H", body)
            a, b = ((spots[n] + 1, (spots[n + 1] & 0xFF) + 1) for n in (0, 2))
            sheet.arrays.add((top + 1, left + 1))
            sheet.filled_cells += max(0, bottom - top + 1) * max(0, right - left + 1)
            sheet.what_ifs[top + 1, left + 1] = WhatIf((top + 1, left + 1), (bottom + 1, right + 1), bool(flags & 4), bool(flags & 8), (a, b))
        elif kind == _NUMBER:
            put(*struct.unpack_from("<HH", body), struct.unpack_from("<d", body, 6)[0])
        elif kind == _SHORT:
            put(*struct.unpack_from("<HH", body), _short_number(struct.unpack_from("<I", body, 6)[0]))
        elif kind == _SHORTS:
            row, column = struct.unpack_from("<HH", body)
            for n in range((len(body) - 6) // 6):
                put(row, column + n, _short_number(struct.unpack_from("<I", body, 6 + 6 * n)[0]))
        elif kind == _TRUTH:
            row, column, _, value, wrong = struct.unpack_from("<HHHBB", body)
            put(row, column, Error(_ERRORS.get(value, "#N/A")) if wrong else bool(value))
        elif kind == _TEXT:
            put(*struct.unpack_from("<HH", body), texts[struct.unpack_from("<I", body, 6)[0]])
        elif kind in _OLD_TEXTS:
            size, wide = struct.unpack_from("<HB", body, 6)
            put(*struct.unpack_from("<HH", body), _words(body[8 : 9 + size * (1 + (wide & 1))]))
        before = kind
    for place in sheet.results:
        found = reads.get(place, set()) | reads.get(sheet.leads.get(place, place), set())
        for what, places in (("error", sheet.with_errors), ("nowhere", sheet.to_nowhere), ("file", sheet.to_files)):
            if what in found:
                places.add(place)
    return sheet
