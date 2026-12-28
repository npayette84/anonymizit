"""Reads an Excel file: sheets, cells, formulas, names and tables, and which kind of number each cell shows."""

from __future__ import annotations

import datetime
import re
import unicodedata
from dataclasses import dataclass, field

from lxml import etree

from ..errors import Unsupported
from ..sheets.book import MAX_FILL, Book, Cell, Formula, Sheet, Table
from ..sheets.formula import Error, NotReadable, address, pieces, read_address, read_range
from .office import Paragraph
from .ooxml import Package, R, S, local

MAIN = f"{{{S}}}"
DATA_TABLE = "ANONYMIZIT.DATATABLE()"  # a what-if table: its cells are worked out by Excel, not by a formula in them

_LITERAL = re.compile(r"\s*[+-]?\s*\d+(?:\.\d*)?\s*(?:[+-]\s*\d+(?:\.\d*)?\s*)*")  # =1200+300 or =-1200

_GONE = {"GETPIVOTDATA", "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET", "CUBESETCOUNT", "CUBEVALUE"}
# Number formats that every program knows by their number.
_DATES = {*range(14, 23), *range(27, 37), *range(45, 48), *range(50, 59)}
_PERCENT, _MONEY, _PLAIN, _TEXT = {9, 10}, {5, 6, 7, 8, 37, 38, 39, 40, 41, 42, 43, 44}, {0, 1}, {49}


def shape_of(number: int, code: str | None) -> str:
    """date, percent, money, number (with a comma or decimals), plain or text."""
    if code is None:
        for ids, shape in ((_DATES, "date"), (_PERCENT, "percent"), (_MONEY, "money"), (_PLAIN, "plain"), (_TEXT, "text")):
            if number in ids:
                return shape
        return "number"
    code = re.sub(r"\[\$-[0-9A-Fa-f]+\]", "", code)  # the language of a date
    bare = re.sub(r"\"[^\"]*\"|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]", "", code, flags=re.I)
    if "%" in bare:
        return "percent"
    if "general" not in bare.casefold() and re.search(r"[ymdhs]", bare, re.I):
        return "date"
    if re.search(r"[$€£¥]|\b(?:CAD|USD|EUR|GBP|CHF)\b", code):
        return "money"
    if bare.strip() in {"", "@"}:
        return "text"
    if re.fullmatch(r"[0# ()@;-]+", bare) and (re.search(r"[0#]-[0#]", bare) or re.fullmatch(r"0[0 ]*(?:;@)?", bare.strip())):
        return "plain"  # 000-000-000 and (###) ###-####, the way Excel writes insurance and phone numbers
    return "plain" if re.fullmatch(r"General|#", bare.strip(), re.I) else "number"


@dataclass
class SheetPart:
    name: str
    part: str  # the name of its part in the file
    hidden: bool
    cells: dict[tuple[int, int], etree._Element] = field(default_factory=dict)


@dataclass
class Workbook:
    package: Package
    main: str
    book: Book
    parts: list[SheetPart]
    shapes: dict[Cell, str]
    strings: list[etree._Element]
    saved: dict[Cell, object]  # what each formula showed when the file was saved
    tables: list[tuple[str, Table]]  # the part, and the table in it
    literals: set[Cell]  # numbers written as a sum, like =1200+300
    turned: int = 0  # formulas that had to become plain values
    gone: set[str] = field(default_factory=set)  # names that stood for something in another file
    names_gone: int = 0  # how many of them had something in them

    def type_in(self, cell: Cell) -> None:
        """The formula goes, and what it showed becomes a typed value."""
        sheet, place = self.book.sheets[cell[0]], cell[1:]
        element = self.parts[cell[0]].cells[place]
        for written in element.findall(f"{MAIN}f"):
            element.remove(written)
        del sheet.formulas[place]
        value = self.saved.pop(cell, None)
        if value is not None:
            sheet.values[place] = value
        self.turned += 1

    def uses_gone(self, text: str) -> bool:
        return _uses(text, self.gone)


def strings_part(package: Package, main: str) -> str | None:
    return by_kind(package, main, "sharedStrings")


def by_kind(package: Package, owner: str, kind: str) -> str | None:
    for _, part, rel in package.relationships():
        if part == owner and rel.get("Type", "").endswith("/" + kind) and rel.get("TargetMode") != "External":
            name = package.resolve(owner, rel.get("Target", ""))
            if name in package.xml:
                return name
    return None


def plain_text(item) -> str:
    """The text of a cell. Excel writes signs it cannot store as _x000D_."""
    return Paragraph(item).text


def _number_or_text(text: str) -> object:
    if not re.fullmatch(r"\s*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?\s*", text, re.ASCII):
        raise Unsupported("a cell of this workbook holds a number that cannot be read")
    return float(text)


def day_or_text(text: str, starts_1904: bool) -> float | str:
    try:
        moment = datetime.datetime.fromisoformat(text.rstrip("Z")).replace(tzinfo=None)
    except ValueError:
        return text
    start = datetime.datetime(1904, 1, 1) if starts_1904 else datetime.datetime(1899, 12, 30)
    gone = moment - start
    return gone.days + gone.seconds / 86400


# What only holds other things. It says nothing without them, and Excel can call a file damaged that has an empty one.
_HOLDERS = {"definedNames", "conditionalFormatting", "conditionalFormattings", "dataValidations", "sparklines", "sparklineGroup", "sparklineGroups", "ext", "extLst"}
_HELD = _HOLDERS | {"definedName", "cfRule", "dataValidation", "sparkline"}


def take_out(element) -> bool:
    """Takes out a name, a rule or a small chart, and what would stand there empty without it. False when it was gone already."""
    holder = element.getparent()
    if holder is None:
        return False
    holder.remove(element)
    if local(holder) in _HOLDERS and not any(local(other) in _HELD for other in holder):
        take_out(holder)
    elif holder.get("count"):
        holder.set("count", str(len(holder)))
    return True


def reads_elsewhere(text: str) -> bool:
    """A formula that looks into another file, or that is written in a way nobody here can change safely."""
    try:
        return any(piece.kind == "sheet" and "[" in piece.text or piece.kind == "other" and piece.text == "#" for piece in pieces(text) if piece.kind in {"sheet", "other"})
    except NotReadable:
        return True


def _filled(area: str) -> tuple[int, int, int, int]:
    """The cells that one formula fills. Nobody works out more than MAX_FILL, so the old results would stay in them."""
    fills = read_range(area)
    if (fills[2] - fills[0] + 1) * (fills[3] - fills[1] + 1) > MAX_FILL:
        raise Unsupported("a formula of this workbook fills too many cells")
    return fills


def _named(text: str) -> set[str]:
    try:
        return {p.text.casefold().rstrip("( ") for p in pieces(text) if p.kind in {"name", "function"}}
    except NotReadable:
        return set()


def asks_a_pivot(text: str) -> bool:
    try:
        return "GETPIVOTDATA" in text.upper() and any(p.function == "GETPIVOTDATA" for p in pieces(text))
    except NotReadable:
        return False


def _uses(text: str, gone: set[str], functions: set[str] = _GONE) -> bool:
    """The name of a range in another file, a pivot table or a data cube. None of them is in the result."""
    try:
        return any(p.function in functions for p in pieces(text) if p.kind == "function") or not gone.isdisjoint(_named(text))
    except NotReadable:
        return False


def _values(cell, kind: str, strings: list, starts_1904: bool) -> object:
    held = cell.find(f"{MAIN}v")
    text = held.text if held is not None and held.text is not None else None
    if kind == "inlineStr":
        inside = cell.find(f"{MAIN}is")
        return plain_text(inside) if inside is not None else None
    if text is None:
        return None
    if kind == "s":
        try:
            return plain_text(strings[int(text)])
        except (ValueError, IndexError):
            raise Unsupported("a cell of this workbook points to a text that is not there") from None
    if kind == "b":
        return text.strip() in {"1", "true"}
    if kind == "e":
        return Error(text)
    if kind == "str":
        return text
    if kind == "d":
        return day_or_text(text, starts_1904)
    return _number_or_text(text)


class Reader:
    def __init__(self, package: Package) -> None:
        self.package = package
        self.main = package.main_part() or ""
        root = package.xml[self.main]
        setting = root.find(f"{MAIN}workbookPr")
        self.starts_1904 = setting is not None and setting.get("date1904") in {"1", "true"}
        part = strings_part(package, self.main)
        self.strings = list(package.xml[part].iter(f"{MAIN}si")) if part else []
        self.shapes_of_styles = self._styles()
        self.turned = 0
        self.gone: set[str] = set()  # names that stood for something in another file
        self.names_gone = 0
        self.saved: dict[Cell, object] = {}
        self.shapes: dict[Cell, str] = {}
        self.literals: set[Cell] = set()

    def _styles(self) -> list[str]:
        part = by_kind(self.package, self.main, "styles")
        if part is None:
            return []
        root = self.package.xml[part]
        codes = {e.get("numFmtId"): e.get("formatCode", "") for e in root.iterfind(f"{MAIN}numFmts/{MAIN}numFmt")}
        return [shape_of(int(e.get("numFmtId", "0")), codes.get(e.get("numFmtId"))) for e in root.iterfind(f"{MAIN}cellXfs/{MAIN}xf")]

    def read(self) -> Workbook:
        names = self._names()
        parts, sheets = [], []
        targets = {rel.get("Id"): self.package.resolve(owner, rel.get("Target", "")) for _, owner, rel in self.package.relationships() if owner == self.main}
        for element in self.package.xml[self.main].iterfind(f"{MAIN}sheets/{MAIN}sheet"):
            name = targets.get(element.get(f"{{{R}}}id"), "")
            if name not in self.package.xml or self.package.role(name) not in {"worksheet", "chartsheet"}:
                raise Unsupported("this workbook has a sheet of a kind that cannot be cleaned")
            part = SheetPart(element.get("name", ""), name, element.get("state", "visible") != "visible")
            parts.append(part)
            sheets.append(self._sheet(len(sheets), part))
        if not sheets:
            raise Unsupported("this workbook has no sheets")
        tables = self._tables(parts)
        book = Book(sheets, names, [table for _, table in tables], self.starts_1904)
        return Workbook(self.package, self.main, book, parts, self.shapes, self.strings, self.saved, tables, self.literals, self.turned, self.gone, self.names_gone)

    # --- one sheet ----------------------------------------------------------------------------------------

    def _sheet(self, number: int, part: SheetPart) -> Sheet:
        sheet = Sheet(part.name)
        root = self.package.xml[part.part]
        shared: dict[str, tuple[int, int, str]] = {}
        filled: list[tuple[int, int, int, int]] = []
        row_number = 0
        for row in root.iterfind(f"{MAIN}sheetData/{MAIN}row"):
            row_number = int(row.get("r", row_number + 1))
            row.set("r", str(row_number))
            if row.get("hidden") in {"1", "true"}:
                sheet.hidden_rows.add(row_number)
            column = 0
            for cell in row.findall(f"{MAIN}c"):
                place = cell.get("r")
                column = self._address(place)[1] if place else column + 1
                if (row_number, column) in part.cells:  # a second cell at the same place, which no program shows
                    row.remove(cell)
                    continue
                cell.set("r", address(row_number, column))
                part.cells[row_number, column] = cell
                self._cell(number, sheet, row_number, column, cell, shared, filled)
        for r1, c1, r2, c2 in filled:
            for place in [p for p in sheet.values if r1 <= p[0] <= r2 and c1 <= p[1] <= c2]:
                del sheet.values[place]  # worked out by the formula that fills it, not typed
        return sheet

    @staticmethod
    def _address(text: str) -> tuple[int, int]:
        try:
            return read_address(text)
        except NotReadable:
            raise Unsupported("a cell of this workbook has no proper address") from None

    def _cell(self, number: int, sheet: Sheet, row: int, column: int, cell, shared: dict, filled: list) -> None:
        kind = cell.get("t", "n")
        value = _values(cell, kind, self.strings, self.starts_1904)
        style = int(cell.get("s", "0"))
        self.shapes[number, row, column] = self.shapes_of_styles[style] if style < len(self.shapes_of_styles) else "plain"
        if kind == "d":
            self.shapes[number, row, column] = "date"
        written = cell.find(f"{MAIN}f")
        if written is None:
            if value is not None:
                sheet.values[row, column] = value
            return
        formula = self._formula(written, row, column, shared, filled)
        # In a cell of its own, GETPIVOTDATA waits here for sheet_pivots.py to say which cell it reads.
        waits = formula is not None and not formula.fills and asks_a_pivot(formula.text)
        if formula is None or _uses(formula.text, self.gone, _GONE - {"GETPIVOTDATA"} if waits else _GONE):
            # What it showed becomes a typed value, and is then treated like one.
            cell.remove(written)
            self.turned += 1
            if value is not None:
                sheet.values[row, column] = value
            return
        if _LITERAL.fullmatch(formula.text) and isinstance(value, float):
            written.text = formula.text
            for key in ("t", "si", "ref"):
                written.attrib.pop(key, None)
            sheet.values[row, column] = value
            self.literals.add((number, row, column))
            return
        sheet.formulas[row, column] = formula
        if value is not None:
            self.saved[number, row, column] = value

    def _formula(self, written, row: int, column: int, shared: dict, filled: list) -> Formula | None:
        kind, text, area = written.get("t", "normal"), written.text or "", written.get("ref")
        if kind == "dataTable":
            fills = _filled(area) if area else None
            filled.append(fills or (row, column, row, column))
            return Formula(DATA_TABLE, fills=fills)
        if kind == "shared":
            key = written.get("si", "")
            if text:
                shared[key] = (row, column, text)
            elif key not in shared:
                return None
            first_row, first_column, text = shared[key]
            return None if reads_elsewhere(text) else Formula(text, (row - first_row, column - first_column))
        if not text or reads_elsewhere(text):
            return None
        if kind == "array" and area:
            fills = _filled(area)
            filled.append(fills)
            return Formula(text, fills=fills)
        return Formula(text)

    # --- names and tables ------------------------------------------------------------------------------------

    def _names(self) -> dict[tuple[int | None, str], str]:
        elements = list(self.package.xml[self.main].iterfind(f"{MAIN}definedNames/{MAIN}definedName"))
        users: dict[str, list] = {}  # for each name, the names that use it
        going = []
        for element in elements:
            if not element.text or reads_elsewhere(element.text) or _uses(element.text, set()):
                going.append(element)
            else:
                for name in _named(element.text):
                    users.setdefault(name, []).append(element)
        removed = set()
        while going:  # a name can use another one that goes
            element = going.pop()
            if element not in removed:
                removed.add(element)
                name = element.get("name", "").casefold()
                self.gone.add(name)
                going += users.pop(name, [])
        for element in removed:
            self.names_gone += bool(element.text)
            take_out(element)
        elements = [e for e in elements if e not in removed]
        return {(int(sheet) if (sheet := e.get("localSheetId")) else None, e.get("name", "")): e.text for e in elements}

    def _tables(self, parts: list[SheetPart]) -> list[tuple[str, Table]]:
        numbers = {part.part: i for i, part in enumerate(parts)}
        out = []
        for _, owner, rel in self.package.relationships():
            name = self.package.resolve(owner, rel.get("Target", ""))
            if owner not in numbers or name not in self.package.xml or self.package.role(name) != "table":
                continue
            root = self.package.xml[name]
            columns = [decoded(e.get("name", "")) for e in root.iterfind(f"{MAIN}tableColumns/{MAIN}tableColumn")]
            table = Table(root.get("displayName") or root.get("name", ""), numbers[owner], read_range(root.get("ref", "A1")), columns, int(root.get("headerRowCount", "1")), int(root.get("totalsRowCount", "0")))
            out.append((name, table))
        return sorted(out, key=lambda item: item[0])


def decoded(text: str) -> str:
    return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m[1], 16)), text)


_DEEPEST = 10  # codes that only show up when other codes are read
_CODE = re.compile(r"_x005[Ff]_|(?:_x(?!005[Ff])[0-9A-Fa-f]{4}_)+")


# What is typed in a formula stays as it is, and so do the names that formulas use. sheet.py looks through their codes at the end.
FORMULAS = {"f", "formula", "formula1", "formula2", "definedName", "calculatedColumnFormula", "totalsRowFormula"}


def spell_out(package: Package) -> None:
    """A letter can be written as a code. From here on every text has its letters, so that all of the program reads the same."""
    for name, root in package.xml.items():
        if is_sheet_part(package, name):
            for element in root.iter(etree.Element):
                kind = local(element)
                if element.text and "_x" in element.text and kind not in FORMULAS:
                    element.text = spelled(element.text)
                for key, value in element.items():
                    if "_x" in value and kind not in {"definedName", "table"}:
                        element.set(key, spelled(value))


def spelled(text: str) -> str:
    """Line ends and tabs keep their codes, other signs that nobody sees go. Two codes together can be one sign. _x005F_ says that what follows is no code."""
    def letters(match: re.Match) -> str:
        if match[0].casefold() == "_x005f_":
            return match[0]
        units = [int(code, 16) for code in re.findall(r"_x(.{4})_", match[0])]
        read = b"".join(unit.to_bytes(2, "little") for unit in units).decode("utf-16-le", "replace")
        return "".join(f"_x{ord(c):04x}_" if c in "\t\n\r\v\f" else c for c in read if c in "\t\n\r\v\f" or unicodedata.category(c)[0] != "C")

    for _ in range(_DEEPEST):
        new = _CODE.sub(letters, text)
        if len(new) == len(text):
            return new
        text = new
    raise Unsupported("a text of this workbook has codes inside codes, which cannot be read safely")


def is_sheet_part(package: Package, name: str) -> bool:
    """Written in the language of workbooks, and not in that of drawings and charts."""
    root = package.xml.get(name)
    return root is not None and isinstance(root.tag, str) and root.tag.startswith(MAIN)


__all__ = ["DATA_TABLE", "FORMULAS", "MAIN", "Reader", "SheetPart", "Workbook", "asks_a_pivot", "by_kind", "day_or_text", "reads_elsewhere", "decoded", "is_sheet_part", "local", "shape_of", "spell_out", "spelled", "strings_part", "take_out"]
