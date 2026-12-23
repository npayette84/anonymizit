"""Reads a formula the way a workbook stores it: English function names, commas between arguments.

A formula is cut into pieces first. Changing a sheet name or a word in quotes replaces one piece, and every
other character of the formula stays as it was. For working it out, the pieces become a tree.
"""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass
from functools import lru_cache

MAX_ROW, MAX_COLUMN = 1_048_576, 16_384
MAX_DEPTH = 80


class NotReadable(Exception):
    """This formula is written in a way that is not known here."""


@dataclass(frozen=True)
class Piece:
    kind: str
    text: str

    @property
    def function(self) -> str:
        """SUM for "SUM(" and "_xlfn.SUM(", and nothing for other pieces."""
        return re.sub(r"^(?:_XLFN\.|_XLWS\.)+", "", self.text.upper()).rstrip("( ") if self.kind == "function" else ""


_CELL = r"\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}"
_PIECES = re.compile(
    r"(?P<space>\s+)"
    r"|(?P<string>\"(?:[^\"]|\"\")*\")"
    r"|(?P<error>\#(?:REF!|DIV/0!|VALUE!|NAME\?|N/A|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!))"
    r"|(?P<sheet>'(?:[^']|'')+'!|(?:\[[^\[\]'!]+\])?[^\W\d][\w.]*(?::[^\W\d][\w.]*)?!|\[\d+\]!)"
    rf"|(?P<cell>{_CELL}(?![\w.(\[!]))"
    r"|(?P<columns>\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}(?![\w.(\[!]))"
    r"|(?P<rows>\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6}(?![\w.(\[!]))"
    r"|(?P<number>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)"
    r"|(?P<function>[^\W\d][\w.]*\()"
    r"|(?P<name>[^\W\d]\w*(?:[.\\?]\w+)*|\\\w+)"
    r"|(?P<operator><=|>=|<>|[-+*/^&=<>%])"
    r"|(?P<other>[(),;{}:@\#])"
)


def _bracket(text: str, at: int) -> int:
    """Where a [table part] ends. Brackets stand inside brackets, and ' makes the next sign an ordinary one."""
    depth = 0
    while at < len(text):
        char = text[at]
        if char == "'":
            at += 1
        elif char == "[":
            depth += 1
        elif char == "]":
            depth -= 1
            if not depth:
                return at + 1
        at += 1
    raise NotReadable("a bracket stays open")


@lru_cache(maxsize=100_000)
def pieces(text: str) -> tuple[Piece, ...]:
    out, at = [], 0
    while at < len(text):
        m = _PIECES.match(text, at)
        if text[at] == "[" and not (m and m.lastgroup == "sheet"):
            end = _bracket(text, at)
            out.append(Piece("table", text[at:end]))
            at = end
            continue
        if m is None:
            raise NotReadable(f"sign {at}")
        out.append(Piece(m.lastgroup, m.group()))
        at = m.end()
    return tuple(out)


def rewrite(text: str, change: Callable[[Piece, Piece | None], str]) -> str:
    """The same formula with some pieces changed. change gets each piece and the one before it, spaces aside."""
    out, before = [], None
    for piece in pieces(text):
        out.append(change(piece, before))
        if piece.kind != "space":
            before = piece
    return "".join(out)


def unquote_sheet(text: str) -> str:
    """'Tom''s sheet'! is the sheet Tom's sheet."""
    text = text.removesuffix("!")
    return text[1:-1].replace("''", "'") if text.startswith("'") else text


def quote_sheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'!"


# --- places -------------------------------------------------------------------------------------------


def column_number(letters: str) -> int:
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - 64
    return number


@lru_cache(maxsize=None)
def column_letters(number: int) -> str:
    out = ""
    while number:
        number, rest = divmod(number - 1, 26)
        out = chr(65 + rest) + out
    return out


def address(row: int, column: int) -> str:
    return f"{column_letters(column)}{row}"


def read_address(text: str) -> tuple[int, int]:
    m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", text)
    if not m:
        raise NotReadable("an address")
    return int(m[2]), column_number(m[1])


def read_range(text: str) -> tuple[int, int, int, int]:
    """First row, first column, last row, last column. B:C and 2:5 are whole columns and rows."""
    first, _, last = text.partition(":")
    last = last or first
    if re.fullmatch(r"\$?[A-Za-z]{1,3}", first):
        a, b = (column_number(x.strip("$")) for x in (first, last))
        return 1, min(a, b), MAX_ROW, max(a, b)
    if re.fullmatch(r"\$?\d+", first):
        a, b = (int(x.strip("$")) for x in (first, last))
        return min(a, b), 1, max(a, b), MAX_COLUMN
    (r1, c1), (r2, c2) = read_address(first), read_address(last)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


# --- the tree -------------------------------------------------------------------------------------------


@dataclass(frozen=True)
class Node:
    pass


@dataclass(frozen=True)
class Value(Node):
    """A number, a text, TRUE, FALSE or an error that is typed into the formula."""

    value: object


@dataclass(frozen=True)
class Error:
    code: str


@dataclass(frozen=True)
class Place(Node):
    """Cells. The $ signs say which numbers stay when the formula is copied to another cell."""

    sheet: str | None
    row1: int
    column1: int
    row2: int
    column2: int
    fixed: tuple[bool, bool, bool, bool]  # row1, column1, row2, column2
    last_sheet: str | None = None  # Jan:Dec!B4


@dataclass(frozen=True)
class Name(Node):
    sheet: str | None
    name: str


@dataclass(frozen=True)
class TablePart(Node):
    table: str | None  # None: the table the formula stands in
    part: str


@dataclass(frozen=True)
class Call(Node):
    name: str
    args: tuple[Node | None, ...]


@dataclass(frozen=True)
class Sum(Node):
    """Any two sides with a sign between them."""

    sign: str
    left: Node
    right: Node


@dataclass(frozen=True)
class Sign(Node):
    """-A1, +A1 or A1%."""

    sign: str
    inner: Node


@dataclass(frozen=True)
class Rows(Node):
    """{1,2;3,4}"""

    rows: tuple[tuple[Node, ...], ...]


@dataclass(frozen=True)
class Several(Node):
    """(A1:A3,C1:C3)"""

    places: tuple[Node, ...]


_LEVELS = (("=", "<", ">", "<=", ">=", "<>"), ("&",), ("+", "-"), ("*", "/"), ("^",))


class _Reader:
    def __init__(self, text: str) -> None:
        self.pieces = [p for p in pieces(text) if p.kind != "space"]
        # A space between two places means where they cross. Nobody writes that by accident, and nothing here works it out.
        whole = [p for p in pieces(text)]
        for a, b, c in zip(whole, whole[1:], whole[2:]):
            if b.kind == "space" and a.kind in {"cell", "columns", "rows", "table"} and c.kind in {"cell", "columns", "rows", "sheet", "name"}:
                raise NotReadable("where two ranges cross")
        self.at = 0
        self.depth = 0

    def peek(self) -> Piece | None:
        return self.pieces[self.at] if self.at < len(self.pieces) else None

    def next(self) -> Piece:
        piece = self.peek()
        if piece is None:
            raise NotReadable("the formula ends too soon")
        self.at += 1
        return piece

    def take(self, text: str) -> bool:
        piece = self.peek()
        if piece and piece.kind in {"other", "operator"} and piece.text == text:
            self.at += 1
            return True
        return False

    def expect(self, text: str) -> None:
        if not self.take(text):
            raise NotReadable(f"{text} is missing")

    def whole(self) -> Node:
        node = self.side(0)
        if self.peek():
            raise NotReadable("something follows the end")
        return node

    def side(self, level: int) -> Node:
        if level == len(_LEVELS):
            return self.signed()
        self.depth += 1
        if self.depth > MAX_DEPTH * len(_LEVELS):
            raise NotReadable("too many brackets")
        node = self.side(level + 1)
        while (piece := self.peek()) and piece.kind == "operator" and piece.text in _LEVELS[level]:
            self.at += 1
            node = Sum(piece.text, node, self.side(level + 1))
        self.depth -= 1
        return node

    def signed(self) -> Node:
        if self.take("-"):
            return Sign("-", self.signed())
        if self.take("+"):
            return self.signed()
        node = self.joined()
        while self.take("%"):
            node = Sign("%", node)
        return node

    def joined(self) -> Node:
        """A1:B2, and also INDEX(...):B2."""
        node = self.single()
        if self.take("#"):
            raise NotReadable("a range that grows by itself")
        while self.take(":"):
            node = _span(node, self.single())
        return node

    def single(self) -> Node:
        piece = self.next()
        kind, text = piece.kind, piece.text
        if kind == "number":
            return Value(float(text))
        if kind == "string":
            return Value(text[1:-1].replace('""', '"'))
        if kind == "error":
            return Value(Error(text))
        if kind in {"cell", "columns", "rows"}:
            return _place(None, text)
        if kind == "sheet":
            return self.on_sheet(unquote_sheet(text))
        if kind == "table":
            return TablePart(None, text)
        if kind == "function":
            return Call(text[:-1].upper().removeprefix("_XLFN.").removeprefix("_XLWS."), self.arguments())
        if kind == "name":
            if text.upper() in {"TRUE", "FALSE"}:
                return Value(text.upper() == "TRUE")
            following = self.peek()
            if following and following.kind == "table":
                self.at += 1
                return TablePart(text, following.text)
            return Name(None, text)
        if text == "(":
            node = self.side(0)
            if self.take(","):
                places = [node, self.side(0)]
                while self.take(","):
                    places.append(self.side(0))
                node = Several(tuple(places))
            self.expect(")")
            return node
        if text == "{":
            return self.rows()
        raise NotReadable(f"{text} in an unusual place")

    def on_sheet(self, sheet: str) -> Node:
        if "[" in sheet:
            raise NotReadable("another file")
        piece = self.next()
        if piece.kind in {"cell", "columns", "rows"}:
            first, _, last = sheet.partition(":")
            return _place(first, piece.text, last or None)
        if piece.kind == "name":
            return Name(sheet, piece.text)
        if piece.kind == "error":
            return Value(Error(piece.text))
        raise NotReadable("a sheet with nothing behind it")

    def arguments(self) -> tuple[Node | None, ...]:
        if self.take(")"):
            return ()
        out: list[Node | None] = []
        while True:
            following = self.peek()
            if following and following.kind == "other" and following.text in {",", ")"}:
                out.append(None)
            else:
                out.append(self.side(0))
            if self.take(")"):
                return tuple(out)
            self.expect(",")

    def rows(self) -> Node:
        rows, row = [], []
        while True:
            minus = self.take("-")
            piece = self.next()
            if piece.kind == "number":
                row.append(Value(-float(piece.text) if minus else float(piece.text)))
            elif piece.kind == "string":
                row.append(Value(piece.text[1:-1].replace('""', '"')))
            elif piece.kind == "name" and piece.text.upper() in {"TRUE", "FALSE"}:
                row.append(Value(piece.text.upper() == "TRUE"))
            elif piece.kind == "error":
                row.append(Value(Error(piece.text)))
            else:
                raise NotReadable("a list with something unusual in it")
            if self.take(","):
                continue
            rows.append(tuple(row))
            row = []
            if self.take("}"):
                return Rows(tuple(rows))
            self.expect(";")


def _place(sheet: str | None, text: str, last_sheet: str | None = None) -> Place:
    r1, c1, r2, c2 = read_range(text)
    if ":" in text:
        whole_columns = text.strip("$")[0].isalpha()
        a, b = text.split(":")
        marks = (True, a.startswith("$"), True, b.startswith("$")) if whole_columns else (a.startswith("$"), True, b.startswith("$"), True)
        return Place(sheet, r1, c1, r2, c2, marks, last_sheet)
    row, column = "$" in text[1:], text.startswith("$")
    return Place(sheet, r1, c1, r2, c2, (row, column, row, column), last_sheet)


def _span(a: Node, b: Node) -> Node:
    """Everything between two cells."""
    if isinstance(a, Place) and isinstance(b, Place) and b.sheet in {None, a.sheet} and a.last_sheet is None:
        rows = sorted([(a.row1, a.fixed[0]), (b.row2, b.fixed[2])], key=lambda x: x[0])
        columns = sorted([(a.column1, a.fixed[1]), (b.column2, b.fixed[3])], key=lambda x: x[0])
        return Place(a.sheet, rows[0][0], columns[0][0], rows[1][0], columns[1][0], (rows[0][1], columns[0][1], rows[1][1], columns[1][1]))
    if isinstance(a, Place) or isinstance(b, Place) or isinstance(a, Call) or isinstance(b, Call):
        return Call(":", (a, b))
    raise NotReadable("a range between two unusual ends")


@lru_cache(maxsize=100_000)
def read(text: str) -> Node:
    """The tree of a formula, without the = in front."""
    return _Reader(text.lstrip("=")).whole()
