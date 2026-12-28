"""The words of a workbook. The same text gets the same replacement everywhere, so that sums by name and lookups still find it."""

from __future__ import annotations

import copy
import re
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Iterator, Set
from decimal import Decimal

from lxml import etree

from ..finders import Block, Finder, Span
from ..finders.base import merge
from ..finders.engine import all_ordinary
from ..labels import NAME_KINDS, plain
from ..report import Report
from ..settings import Settings
from ..sheets.book import Cell, Table, plain_column, table_column
from ..sheets.formula import NotReadable, Piece, pieces, quote_sheet, read_range, rewrite, unquote_sheet
from ..sheets.functions import FUNCTIONS, LONGEST_CONDITION, wildcard
from ..sheets.words import DAY, NO_NAME, Labels, name_head
from ..spelling import in_words
from .office import Paragraph
from .ooxml import XML_SPACE, Package
from .sheet_classify import ColumnRole, HeaderClassifier
from .sheet_hidden import XM
from .sheet_read import MAIN, Workbook, decoded, is_sheet_part, local, reads_elsewhere, strings_part, take_out

heads = HeaderClassifier()
HEADER_CODES = re.compile(r"&(?:\"[^\"]*\"|\d{1,3}|K[0-9A-Fa-f]{6}|K\d\d[+-]\d{3}|[A-Za-z&])")
# "#,##0.00" and "yyyy-mm-dd" say how a number looks. They stand in TEXT().
_LOOK = re.compile(r"(?:[#0?.,%$€£ ()/:;_*+ymdhsYMDHS-]|AM/PM)+")
_SIGN = re.compile(r"<=|>=|<>|[=<>]")
_NUMBER = re.compile(r"[\s\d.,-]*")
_AMOUNT_AS_TEXT = re.compile(r"(?P<a>\s*[$€£]?\s?-?)(?P<n>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d{3,}(?:\.\d+)?|\d+\.\d+)(?P<z>\s*[$€£]?\s*)", re.ASCII)
_LONGEST_LIST = 257  # with its quotes
_LONGEST = {"promptTitle": 32, "errorTitle": 32, "error": 225}
_COUNTS = {"<", ">", "<=", ">=", "+", "-", "*", "/", "^", "%"}
_LONGEST_NAME = 80
_LABEL = re.compile(r"[A-Z]+_\d+")  # of a workbook that was cleaned before
_DAYS_LATE = re.compile(r"(?:0|1|31|61|91|121|181) ?(?:-|–|to|à) ?\d{2,3}(?: (?:days|jours|d|j))?|(?:over|plus de|>) ?\d{1,3}(?: (?:days|jours))?|\d{1,3} ?\+(?: (?:days|jours))?", re.I)
_LABELLED = re.compile(r"(?P<head>[^:\n]{2,40}?)\s?:\s+(?P<v>[^\n]{2,80})")
# What Excel itself calls things.
_DEFAULT = re.compile(r"(?:sheet|feuil|feuille|table|tableau|chart|graph(?:ique)?|column|colonne|name|print[ _]area|zone[ _]d[ _]impression|print[ _]titles)[ _]?\d{0,4}", re.I)


def looks_like_format(text: str) -> bool:
    return bool(_LOOK.fullmatch(text)) and not text.strip(" .,-").isdigit()


_LOOKS = {"VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "MATCH", "XMATCH", "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "FILTER", "SWITCH"}
_COMPARES = _LOOKS | {"EXACT", "SEARCH", "FIND", "SUBSTITUTE", "REPLACE", "LEFT", "RIGHT", "MID", "LEN", "TEXT", "TEXTJOIN", "CONCAT", "CONCATENATE"}
_DEEPEST = 65  # Excel puts no more than 64 functions inside each other
_ADDS = {"SUM", "MIN", "MAX", "PRODUCT", "AVERAGE", "MEDIAN", "ROUND", "ROUNDUP", "ROUNDDOWN", "CEILING", "FLOOR", "MOD", "ABS", "INT"}


def _looked_for(text: str) -> set[int]:
    """Which numbers of a formula are looked for: MATCH(100202,...) or A2=100202. The 50000 of C2>50000 is a limit, also when an account has that number."""
    found, around = set(), [""]
    whole = pieces(text)
    shown = [i for i, piece in enumerate(whole) if piece.kind != "space"]
    listed = False  # inside {61234,61235}, which something is compared with
    for n, i in enumerate(shown):
        piece = whole[i]
        before = whole[shown[n - 1]].text if n else ""
        after = whole[shown[n + 1]].text if n + 1 < len(shown) else ""
        if piece.kind == "function" or piece.text == "(":
            around.append(piece.function or around[-1])
        elif piece.text == ")" and len(around) > 1:
            around.pop()
        elif piece.text == "{":
            listed = before in {"=", "<>"} or around[-1] in _LOOKS
        elif piece.text == "}":
            listed = False
        elif piece.kind == "number" and listed:
            found.add(i)
        elif piece.kind == "number" and before not in _COUNTS and after not in _COUNTS and ({before, after} & {"=", "<>"} or around[-1] in _LOOKS):
            found.add(i)
    return found


def _limits(text: str) -> set[int]:
    """Which quoted numbers of a formula are an amount to compare or to count with: C2>"50000", or C2>IF(D2=1,VALUE("50000"),0)."""
    whole = pieces(text)
    shown = [i for i, piece in enumerate(whole) if piece.kind != "space"]
    call: dict[int, tuple[int, int]] = {}  # for each piece: where the brackets around it open and close
    opened: list[int] = []
    inside: list[list[int]] = [[]]
    for n, i in enumerate(shown):
        if whole[i].kind == "function" or whole[i].text == "(":
            inside[-1].append(n)
            opened.append(n)
            inside.append([])
        elif whole[i].text == ")" and opened:
            call.update(dict.fromkeys(inside.pop(), (opened.pop(), n)))
        else:
            inside[-1].append(n)
    out = set()
    for n, i in enumerate(shown):
        if whole[i].kind != "string":
            continue
        first, last = n, n
        for _ in range(_DEEPEST):  # what stands around "50000", then around VALUE("50000"), and so on
            beside = {whole[shown[at]].text for at in (first - 1, last + 1) if 0 <= at < len(shown)}
            around = call.get(first)
            name = whole[shown[around[0]]].function if around else ""
            if beside & {"=", "<>"} or (not beside & _COUNTS and (not around or name in _COMPARES)):
                break  # looked for, or only shown
            if beside & _COUNTS or name in _ADDS:
                out.add(i)
                break
            first, last = around
    return out


# And what stands around a pivot table.
_OF_PIVOT = re.compile(r"(?:row|column) labels|grand total|total result|\((?:all|blank|empty|multiple items|tous|vide|plusieurs éléments)\)|étiquettes de (?:lignes|colonnes)|total général", re.I)


def says_nothing(text: str) -> bool:
    """"Client" and "Project manager" above a column, "31-60" above what is that many days late, or "Sheet1"."""
    return bool(name_head(text) or _DAYS_LATE.fullmatch(text.strip()) or _DEFAULT.fullmatch(text.strip()) or _OF_PIVOT.fullmatch(text.strip()))


def _is_a_title(value: str) -> bool:
    """Harbour Gate Tower: ordinary words, but together, and with capitals, a name wherever they stand."""
    words = [word for word in value.split() if len(word) > 3 or word[:1].isupper()]
    return len(words) >= 2 and sum(word[:1].isupper() for word in words) >= 2 and words[1][:1].isupper()


def _starts_a_table(here: dict[int, object], below: dict[int, object], lists: Iterable[int]) -> bool:
    """Whether something else than the next names of a list stands after an empty row. In doubt the list goes on."""
    texts = {column: value for column, value in here.items() if isinstance(value, str)}
    numbers = {column: value for column, value in below.items() if isinstance(value, (int, float)) and not isinstance(value, bool)}
    years = [column for column, value in here.items() if isinstance(value, (int, float)) and 1900 <= value <= 2100 and value == int(value)]
    if len(texts) + len(years) < len(here) or len(here) < 2 or not numbers.keys() & here.keys():
        return False
    if years:  # "Costs", 2024, 2025 over amounts
        return len(years) > 1 and not any(1900 <= numbers.get(column, 0) <= 2100 for column in years)
    # A list holds texts, so a known heading over a number in its own column starts a table too: "Client | Region", then "Item | Amount" over 900.
    return any((column not in lists or column in numbers) and heads.classify_header(text) != ColumnRole.UNKNOWN for column, text in texts.items())


def _block(here: dict[int, object], column: int) -> dict[int, object]:
    """The cells next to each other around a text of the column, in one row."""
    if not isinstance(here.get(column), str):
        return {}
    first = last = column
    while first - 1 in here:
        first -= 1
    while last + 1 in here:
        last += 1
    return {c: here[c] for c in range(first, last + 1)}


class Names:
    """Which cells hold a name, because of what stands above them or in front of them."""

    def __init__(self, workbook: Workbook, remembered: Iterable[tuple[str, str]] = (), usual: Set[str] = frozenset()) -> None:
        """usual holds words of Excel itself, like "Sum of Sales". remembered holds heads and texts of pivot tables. They can show, or a macro can ask for, what no column lists any more."""
        self.kinds: dict[str, str] = {}
        self._usual = usual
        for number, sheet in enumerate(workbook.book.sheets):
            texts = {place: value for place, value in sheet.values.items() if isinstance(value, str) and value.strip()}
            filled = Counter(row for row, _ in [*sheet.values, *sheet.formulas])
            by_row = Counter(row for row, _ in texts)
            tables = [t for t in workbook.book.tables.values() if t.sheet == number]
            current: dict[int, tuple[int, str]] = {}  # for each column: the row of its head, and what it lists
            cells: dict[int, dict[int, object]] = defaultdict(dict)
            for (row, column), value in [*((place, 0) for place in sheet.formulas), *sheet.values.items()]:
                cells[row][column] = value
            after = dict(zip(sorted(cells), sorted(cells)[1:]))
            last = 0
            for (row, column), value in sorted(texts.items()):
                if current and row != last and row - 1 not in filled and not any(t.area[0] <= row <= t.area[2] for t in tables):
                    # An empty row alone does not end a list: the clients after it are clients too. A table beside it does not either.
                    for column_of_list in [c for c in current if _starts_a_table(_block(cells[row], c), cells.get(after.get(row), {}), current)]:
                        del current[column_of_list]
                last = row
                kind = name_head(value)
                if kind and by_row[row] >= 2 and not value.rstrip().endswith(":"):
                    current[column] = row, kind
                    continue
                if column in current and current[column][0] < row:
                    self._note(value, current[column][1])
                    continue
                both = _LABELLED.fullmatch(value.strip())  # "Engagement: Harbour Gate Tower" in one cell
                if both and name_head(both["head"]):
                    self._note(both["v"], name_head(both["head"]))
                    continue
                before = texts.get((row, column - 1), "")
                if before.rstrip().endswith(":") or (filled[row] == 2 and before and not all_ordinary(value)):
                    self._note(value, name_head(before))
        for head, value in remembered:
            self._note(value, name_head(head))

    def _note(self, value: str, kind: str | None) -> None:
        text = value.strip()
        if kind and text not in self._usual and not _LABEL.fullmatch(text) and len(text) <= _LONGEST_NAME and text.count("\n") < 2 and any(c.isalpha() for c in text) and not NO_NAME.fullmatch(plain(text)) and not _OF_PIVOT.fullmatch(text):
            self.kinds.setdefault(value, kind)


class Texts:
    def __init__(self, workbook: Workbook, finder: Finder, settings: Settings, report: Report, captions: Set[str] = frozenset(), remembered: Iterable[tuple[str, str]] = (), usual: Set[str] = frozenset()) -> None:
        self.workbook, self.finder, self.settings, self.report = workbook, finder, settings, report
        self.package: Package = workbook.package
        self.labels = Labels(workbook.book)
        self.codes: dict[float, float] = {}  # numbers that name something, and their replacements
        self.coded: dict[Cell, float] = {}  # the cells that hold them
        self.named = Names(workbook, remembered, usual).kinds
        self.captions = captions - self.named.keys()  # what Excel calls the groups of a pivot table
        self._contexts: dict[str, set[str]] = defaultdict(set)
        self._known: dict[str, list[Span]] = {}
        self._shapes: dict[str, str] = {}  # "North*", and what it reads now
        self._same: dict[str, str] = {}  # in small letters: how the text reads now
        for i, sheet in enumerate(workbook.book.sheets):
            for (row, column), value in sheet.values.items():
                if isinstance(value, str) and value.strip():
                    self._contexts[value].add(self._context(i, row, column))
        self._typed = list(self._contexts)
        for value in workbook.saved.values():  # what formulas showed. It is worked out again, so nothing in it needs a label
            if isinstance(value, str) and value.strip():
                self._contexts[value].add("")
        self._moved: set[str] = set()
        self.rules_gone = 0
        self.long_lists = 0  # taken out, because their labels made them too long
        self.sheets: dict[str, str] = {}
        self.names: dict[str, str] = {}
        self.taken: set[str] = set()
        self.reserved: set[str] = set()  # names in the macros, which no new name may be
        self.columns: dict[str, dict[str, str]] = {}
        self.heads: dict[tuple[int, int, int], str] = {}  # a head of a table has to read like the column of the table

    def _context(self, sheet: int, row: int, column: int) -> str:
        return " | ".join(text for text in (self.labels.above((sheet, row, column)), self.labels.left((sheet, row, column))) if text)[:200]

    def says_nothing(self, text: str) -> bool:
        """For the text of a cell. "21-30" is a group where a pivot table says so, and a reference everywhere else."""
        return text in self.captions or says_nothing(text)

    # --- reading everything first ------------------------------------------------------------------------------

    def blocks(self) -> Iterator[Block]:
        for text, contexts in self._contexts.items():
            if not self.says_nothing(text):
                for context in sorted(contexts):
                    yield Block(text, context, cell=True)
        for text in [*(part.name for part in self.workbook.parts), *(in_words(name) or name for name in self.own_names()), *(text for _, text in self._loose())]:
            if not says_nothing(text):
                yield Block(text, cell=True)

    def own_names(self) -> list[str]:
        root = self.package.xml[self.workbook.main]
        names = [name for e in root.iter(f"{MAIN}definedName") if not (name := e.get("name", "")).startswith("_xl")]
        return sorted({*names, *(table.name for _, table in self.workbook.tables)})

    def learn_names(self) -> None:
        """Before the finder reads: a name in a list of customers is a name everywhere."""
        for text, kind in self.named.items():
            if kind == "JOB_TITLE" and not self.settings.hide_details:
                continue
            value = text.strip()
            if kind in NAME_KINDS and (not all_ordinary(value) or _is_a_title(value)):
                self.finder.teach(kind, value)
            else:
                self.finder.labels.label(kind, value, remember=False)  # "Target" and "Rent" are words elsewhere

    # --- one text ------------------------------------------------------------------------------------------------

    def spans(self, text: str) -> list[Span]:
        """What goes in a text. Of all the places it stands in, the one that hides most counts for all."""
        if self.says_nothing(text):
            return []
        if text not in self._known:
            contexts = sorted(self._contexts.get(text, {""}))
            found = max((self.finder.spans(text, context, cell=True) for context in contexts), key=lambda spans: sum(s.end - s.start for s in spans))
            kind = self.named.get(text)
            if kind and (kind != "JOB_TITLE" or self.settings.hide_details):
                start = len(text) - len(text.lstrip())
                end = start + len(text.strip())
                if not any(s.start <= start and s.end >= end for s in found):
                    label = self.finder.labels.label(kind, text.strip(), remember=False)
                    found = [Span(start, end, kind, 95, text.strip(), label)]
            self._known[text] = found
        return self._known[text]

    def settle(self, shown: list[str]) -> None:
        """Half of a name can be learned from another cell, after this one was read. So every text is read once more, when all names are known."""
        for text in self._typed:
            self.spans(text)
        for text in [*(part.name for part in self.workbook.parts), *(text for _, text in self._loose())]:
            if not says_nothing(text):
                self.finder.spans(text, aside=True)
        for text in shown:
            if not says_nothing(text):
                self.finder.spans(text)
        self._known.clear()
        self._same = {key: text for key, text in self._same.items() if key in {moved.casefold() for moved in self._moved}}
        for text in self._typed:
            left = self._replaced(text, self.spans(text))
            if self.finder.leaks(left):
                self._known[text] = [*merge([*self.spans(text), *self.finder.known(text), *self._rest(text)])]

    def _rest(self, text: str) -> list[Span]:
        """Everything between the first and the last capital word that is still there: "Meubles NAME_1"."""
        spans = self.spans(text)
        words = [m for m in re.finditer(r"[^\W\d_][\w'’.-]*", text) if m[0][:1].isupper() and self.finder.leaks(m[0])]
        if not words:
            return []
        near = [s for s in spans if s.start <= words[-1].end() + 1 and s.end >= words[0].start() - 1]
        start, end = min([words[0].start(), *(s.start for s in near)]), max([words[-1].end(), *(s.end for s in near)])
        value = text[start:end]
        return [Span(start, end, "NAME", 99, value, self.finder.labels.label("NAME", value))]

    def holds(self, text: str) -> bool:
        """Whether a cell reads like this."""
        return text in self._contexts or text.casefold() in self._same

    def clean(self, text: str) -> str:
        if not text.strip():
            return text
        key = text.casefold()
        if key not in self._same:
            new = self._replaced(text, self.spans(text))
            if new == text:
                return text  # "YES" and "Yes" stay two spellings
            self._same[key] = new
        return self._same[key]

    def _replaced(self, text: str, spans: list[Span]) -> str:
        for span in reversed(spans):
            text = text[: span.start] + self.finder.replacement(span) + text[span.end :]
        return text

    # --- numbers that are typed as texts ------------------------------------------------------------------------------

    def move_numbers(self, chance) -> None:
        """"5,100" in a cell of texts: formulas can still count with it, so it becomes another number and not a label."""
        for text in list(self._contexts):
            shape = _AMOUNT_AS_TEXT.fullmatch(text)
            if shape and not self._code(text) and any(s.kind in {"AMOUNT", "NUMBER"} for s in self.spans(text)):
                digits = shape["n"].replace(",", "")
                value = Decimal(digits) * Decimal(repr(round(chance.uniform(0.55, 1.6), 3)))
                places = len(digits.partition(".")[2])
                self._same[text.casefold()] = shape["a"] + (f"{value:,.{places}f}" if "," in shape["n"] else f"{value:.{places}f}") + shape["z"]
                self._moved.add(text)

    def new_numbers(self) -> dict[Cell, object]:
        return {(i, *place): self.clean(value) for i, sheet in enumerate(self.workbook.book.sheets) for place, value in sheet.values.items() if isinstance(value, str) and value in self._moved}

    # --- names of things -------------------------------------------------------------------------------------------

    def rename(self) -> None:
        """New names for sheets, tables, columns and named cells, where the old one says too much."""
        taken: set[str] = set()
        for number, part in enumerate(self.workbook.parts, 1):
            new = re.sub(r"[\[\]:*?/\\]", " ", self.clean(part.name)).strip().strip("'")[:31] or f"Sheet {number}"
            self.sheets[part.name.casefold()] = one_of_a_kind(new, taken, 31, " ")
        taken = {name.casefold() for name in self.own_names()} | self.reserved
        for name in self.own_names():
            if name.startswith("_xl"):
                continue
            words = in_words(name) or name
            if not says_nothing(words) and (self.finder.spans(words, cell=True) or self.finder.known(name)):
                taken.discard(name.casefold())
                self.names[name.casefold()] = one_of_a_kind("Name_1", taken, 200, "_", always=True)
        self.taken = taken
        for _, table in self.workbook.tables:
            columns: dict[str, str] = {}
            used: set[str] = set()
            for i, column in enumerate(table.columns):
                columns[column.casefold()] = new = one_of_a_kind(self.clean(column) or f"Column{i + 1}", used, 255, "")
                if table.header:
                    self.heads[table.sheet, table.area[0], table.area[1] + i] = new
            self.columns[table.name.casefold()] = columns

    def sheet(self, name: str) -> str:
        return self.sheets.get(name.casefold(), name)

    # --- formulas -----------------------------------------------------------------------------------------------------

    def formula(self, text: str, table: Table | None = None, as_list: bool = False) -> str:
        """The same formula, with the new names and words in it."""

        looked_for, limits = (_looked_for(text), _limits(text)) if self.codes else (set(), set())
        at = -1

        def change(piece: Piece, before: Piece | None) -> str:
            nonlocal at
            at += 1
            if piece.kind == "string":
                inside = piece.text[1:-1].replace('""', '"')
                if as_list:
                    new = ",".join(self._code(part) or self.word(part) for part in inside.split(","))
                else:
                    code = self._code(inside)
                    new = inside if code and at in limits else code or self.word(inside)
                return '"' + new.replace('"', '""') + '"'
            if piece.kind == "sheet":
                old = unquote_sheet(piece.text)
                if old.casefold() in self.sheets:
                    return self._sheet_in_front(piece.text, [old])
                return self._sheet_in_front(piece.text, old.split(":"))
            if piece.kind == "name":
                return self._name(piece.text)
            if piece.kind == "function":
                name = piece.text.rstrip("( ")
                return (name if piece.function in FUNCTIONS else self._name(name)) + piece.text[len(name) :]
            if piece.kind == "table":
                owner = before.text.casefold() if before and before.kind == "name" else table.name.casefold() if table else ""
                return self._part_of_table(piece.text, self.columns.get(owner, {}))
            if piece.kind == "number" and at in looked_for and float(piece.text) in self.codes:
                return str(int(self.codes[float(piece.text)]))
            return piece.text

        return rewrite(text, change)

    def renumber(self, codes: dict[float, float], coded: dict[Cell, float]) -> None:
        """An account keeps one new number, also where it is typed as a text."""
        self.codes, self.coded = codes, coded
        for text in self._typed:
            new = self._code(text)
            if new:
                self._same[text.casefold()] = new

    def _code(self, text: str) -> str | None:
        """The new number of an account in "100202", "=100202" or "<>100202". A limit like "<50000" is none."""
        found = re.fullmatch(r"(\s*(?:=|<>)?\s*)(\d+)(\s*)", text, re.ASCII)
        new = self.codes.get(float(found[2])) if found else None
        return None if new is None else found[1] + str(int(new)).zfill(len(found[2])) + found[3]

    def _with_codes(self, text: str, shown: Set[float] | None) -> str:
        """A filter shows "E-48213377" where the cell holds 48213377, and the cell has another number now."""

        def change(m: re.Match) -> str:
            old = re.sub(r"\D", "", m[0])
            new = self.codes.get(float(old)) if len(old) < 16 and (shown is None or float(old) in shown) else None
            if new is None:
                return m[0]
            digits = iter(str(int(new)).zfill(len(old)))
            return re.sub(r"\d", lambda _: next(digits), m[0])

        return re.sub(r"(?<!\w)[0-9]+(?:[ ,.-][0-9]+)*(?!\w)", change, text)

    def _filtered(self, name: str, column: etree._Element | None) -> set[float] | None:
        """The codes in the column that a filter looks at. None where it is not clear which column that is, or a formula shows what it holds."""
        sheets = {part.part: i for i, part in enumerate(self.workbook.parts)} | {part: table.sheet for part, table in self.workbook.tables}
        auto = column.getparent() if column is not None else None
        if name not in sheets or auto is None or not column.get("colId", "").isdigit():
            return None
        try:
            top, left, bottom, _ = read_range(auto.get("ref") or self.package.xml[name].get("ref", ""))
        except NotReadable:
            return None
        at = left + int(column.get("colId"))
        areas = [formula.fills or (row, col, row, col) for (row, col), formula in self.workbook.book.sheets[sheets[name]].formulas.items()]
        if any(c1 <= at <= c2 and r1 <= bottom and top <= r2 for r1, c1, r2, c2 in areas):
            return None
        return {value for (sheet, row, col), value in self.coded.items() if sheet == sheets[name] and col == at and top <= row <= bottom}

    def _name(self, text: str) -> str:
        """The name of a cell, of something inside LET or LAMBDA, or of a function that somebody made."""
        if text.casefold() in self.names:
            return self.names[text.casefold()]
        start = re.match(r"(?:_xl\w*\.)*", text, re.I).end()
        head, rest = text[:start], text[start:]
        if rest.casefold() in self.names:
            return head + self.names[rest.casefold()]
        if "." in rest and any(part.casefold() in self.names for part in rest.split(".")):  # a function with the name of its module in front
            return head + ".".join(self.names.get(part.casefold(), part) for part in rest.split("."))
        if not (self.finder.known(rest) or self.finder.known(in_words(rest) or rest)):
            return text
        self.names[rest.casefold()] = one_of_a_kind("Name_1", self.taken, 200, "_", always=True)
        return head + self.names[rest.casefold()]

    def _sheet_in_front(self, text: str, names: list[str]) -> str:
        new = [self.sheets.get(name.casefold()) or self.clean(name) for name in names]
        return text if new == names else quote_sheet(":".join(new))

    def _part_of_table(self, text: str, columns: dict[str, str]) -> str:
        def change(m: re.Match) -> str:
            old = decoded(plain_column(m[2]))
            new = columns.get(old.casefold(), old)
            return m[0] if new == old else m[1] + table_column(new) + m[3]

        return re.sub(r"(\[@?)((?:[^\[\]'#@]|'.)(?:[^\[\]']|'.)*)(\])", change, text)

    def word(self, text: str) -> str:
        """A text inside a formula: a cell it looks for, a condition like "<>Rent", or a way to show a number."""
        if text.casefold() in self._same or text in self._contexts:
            return self.clean(text)
        sign = _SIGN.match(text)
        head, rest = (sign.group(), text[sign.end() :]) if sign else ("", text)
        if not rest.strip() or _NUMBER.fullmatch(rest) or _LOOK.fullmatch(rest) or DAY.fullmatch(rest.strip()):
            return text
        return head + (self._wildcard(rest) if re.search(r"[*?]", rest) else self.clean(rest))

    def _wildcard(self, text: str) -> str:
        """"North*" looks for a customer that is now called COMPANY_3."""
        if text not in self._shapes:
            self._shapes[text] = self._new_shape(text) if len(text) <= LONGEST_CONDITION else self.clean(text)
        return self._shapes[text]

    def _new_shape(self, text: str) -> str:
        shape = wildcard(text)
        found = {self.clean(value) for value in self._contexts if shape.fullmatch(value)}
        if not found or all(shape.fullmatch(value) for value in found):
            return text if not self.spans(text) else self.clean(text)
        return found.pop() if len(found) == 1 else self.clean(text)

    # --- the other places with words ----------------------------------------------------------------------------------------

    def _loose(self) -> Iterator[tuple[Callable[[str], None], str]]:
        """Messages, headers, number formats, names of styles: how to write each one back, and what it reads now."""
        for name, root in self.package.xml.items():
            if not is_sheet_part(self.package, name):
                continue
            for element in root.iter():
                kind = local(element)
                for key in {"dataValidation": ("prompt", "promptTitle", "error", "errorTitle"), "cfRule": ("text",), "filter": ("val",), "table": ("totalsRowLabel",), "tableColumn": ("totalsRowLabel",)}.get(kind, ()):
                    if element.get(key):
                        yield (lambda new, e=element, k=key: e.set(k, new[: _LONGEST.get(k, 255)])), element.get(key)
                if kind == "numFmt" and element.get("formatCode"):
                    element.set("formatCode", re.sub(r"(?:\\.){2,}", lambda m: '"' + m[0][1::2].replace('"', "") + '"', element.get("formatCode")))
                    for part in re.findall(r"\"([^\"]*(?:[^\W\d_]{2}|\d[\d ,.]*\d)[^\"]*)\"|\[\$([^\]-]*[^\W\d_]{2}[^\]-]*)", element.get("formatCode")):
                        text = part[0] or part[1]
                        yield (lambda new, e=element, old=text: e.set("formatCode", e.get("formatCode").replace(old, new.replace('"', "")))), text
                if kind.endswith(("Header", "Footer")) and element.text:
                    for part, text in header_texts(element.text):
                        yield (lambda new, e=element, p=part: setattr(e, "text", put_header(e.text, p, new))), text

    def outside(self) -> list[str]:
        """Words that stand in no cell: messages, lists, rules, formulas, names of ranges and heads of tables. Read before anything is written."""
        found = [text for _, text in self._loose()]
        found += [in_words(name) or name for name in self.own_names()]
        found += [column for _, table in self.workbook.tables for column in table.columns]
        for text in self._formulas():
            for piece in pieces(text):
                if piece.kind == "string":
                    found += re.split(r"[,;]", _SIGN.sub("", piece.text[1:-1]))
        return [text for text in dict.fromkeys(found) if text.strip() and not says_nothing(text)]

    def _formulas(self) -> Iterator[str]:
        for sheet in self.workbook.book.sheets:
            yield from dict.fromkeys(formula.text for formula in sheet.formulas.values())
        for element, _ in formula_places(self.package):
            try:
                pieces(element.text)
            except NotReadable:
                continue
            yield element.text

    def is_half_a_name(self, text: str) -> bool:
        """The Tremb of LEFT(A3,5)="Tremb" or "Tremb*"."""
        part = text.strip("*?~ ").casefold()
        if len(part) < 3 or self.spans(text) or all_ordinary(part):
            return False
        return any(part in known.value.casefold() for known in self.finder.labels.originals.values() if known.kind in NAME_KINDS)

    def clean_loose(self) -> None:
        for write, text in list(self._loose()):
            spans = self.spans(text)
            if spans:
                self.report.replaced.update(Counter(s.kind for s in spans))
                write(self.clean(text))
        shown: dict[etree._Element | None, set[float] | None] = {}
        for name, root in self.package.xml.items():
            for element in root.iter() if self.codes and is_sheet_part(self.package, name) else ():
                text = element.get("val", "") if local(element) == "filter" else ""
                if not text or self.holds(text):
                    continue
                column = next((e for e in element.iterancestors() if local(e) == "filterColumn"), None)
                if column not in shown:
                    shown[column] = self._filtered(name, column)
                if (new := self._with_codes(text, shown[column])) != text:
                    element.set("val", new)
            if is_sheet_part(self.package, name) and local(root) == "styleSheet":
                self._styles(root)
            for limit in root.iter(f"{MAIN}cfvo") if is_sheet_part(self.package, name) else ():
                if any(c.isalpha() for c in limit.get("val", "")):
                    try:
                        limit.set("val", self.formula(limit.get("val")))
                    except NotReadable:
                        limit.set("val", "0")

    def _styles(self, root) -> None:
        for style in root.iter(f"{MAIN}cellStyle"):
            if style.get("builtinId") is None or style.get("customBuiltin"):
                style.set("name", f"Style {style.get('xfId', '')}".strip())
        self.table_styles = {}
        for number, style in enumerate(root.iter(f"{MAIN}tableStyle"), 1):
            self.table_styles[style.get("name", "")] = f"Table look {number}"
            style.set("name", f"Table look {number}")
        for styles in root.iter(f"{MAIN}tableStyles"):
            for key in ("defaultTableStyle", "defaultPivotStyle"):
                if styles.get(key) in self.table_styles:
                    styles.set(key, self.table_styles[styles.get(key)])
        for _, other in self.package.xml.items():
            if local(other) == "table":
                for info in other.iter(f"{MAIN}tableStyleInfo"):
                    if info.get("name") in self.table_styles:
                        info.set("name", self.table_styles[info.get("name")])
        for font in root.iter(f"{MAIN}name", f"{MAIN}rFont"):
            if font.get("val") and self.finder.leaks(in_words(font.get("val"))):
                font.set("val", "Arial")


def header_texts(header: str) -> Iterator[tuple[list[int], str]]:
    """The left, the middle and the right part of a page header, each read as one text. A name can change its font halfway."""
    pieces, codes = HEADER_CODES.split(header), HEADER_CODES.findall(header)
    parts: list[list[int]] = [[0]]
    for i, code in enumerate(codes, 1):
        if code in {"&L", "&C", "&R", "&P", "&N", "&D", "&T", "&F", "&A", "&Z", "&G"}:
            parts.append([])
        parts[-1].append(i)
    for part in parts:
        text = "".join(pieces[i] for i in part)
        if text.strip():
            yield part, text


def put_header(header: str, numbers: list[int], new: str) -> str:
    pieces, codes = HEADER_CODES.split(header), HEADER_CODES.findall(header)
    for number in numbers:
        pieces[number] = ""
    pieces[numbers[0]] = new
    return "".join(piece + code for piece, code in zip(pieces, [*codes, ""]))


def one_of_a_kind(name: str, taken: set[str], longest: int, between: str, always: bool = False) -> str:
    """Two sheets of one customer cannot both be called COMPANY_1."""
    new, number = name[:longest], 1
    start = re.sub(r"_\d+$", "", name)
    while new.casefold() in taken:
        number += 1
        end = f"{between}{number}"
        new = (start if always else name[: longest - len(end)]) + end
    taken.add(new.casefold())
    return new


# --- the shared list of texts -----------------------------------------------------------------------------------------------


def write_texts(workbook: Workbook, texts: Texts) -> None:
    """Writes the list of cell texts anew. The old one can hold texts of cells that were deleted long ago."""
    package = workbook.package
    name = strings_part(package, workbook.main)
    root = package.xml[name] if name else None
    kept: dict[tuple, int] = {}
    new_items = []
    for number, part in enumerate(workbook.parts):
        for (row, column), cell in part.cells.items():
            kind = cell.get("t")
            value = workbook.book.sheets[number].values.get((row, column))
            if kind not in {"s", "inlineStr", "str"} or not isinstance(value, str):
                continue
            head = texts.heads.get((number, row, column))
            spans = texts.spans(value) if value.strip() else []
            texts.report.replaced.update(Counter(s.kind for s in spans))
            if kind == "inlineStr":
                item = cell.find(f"{MAIN}is")
                if head or texts.clean(value) != value:
                    _write_item(item, value, texts, head)
                continue
            if kind == "str":  # what a formula showed that had to go
                cell.find(f"{MAIN}v").text = texts.clean(value)
                continue
            old = int(cell.find(f"{MAIN}v").text)
            key = old, head
            if key not in kept:
                item = copy.deepcopy(workbook.strings[old])
                if head or texts.clean(value) != value:
                    _write_item(item, value, texts, head)
                kept[key] = len(new_items)
                new_items.append(item)
            cell.find(f"{MAIN}v").text = str(kept[key])
    if root is not None:
        for child in list(root):
            root.remove(child)
        root.extend(new_items)
        root.attrib.pop("count", None)
        root.set("uniqueCount", str(len(new_items)))


def _write_item(item, value: str, texts: Texts, head: str | None) -> None:
    new = texts.clean(value) if head is None else head
    if head is None and new == texts._replaced(value, texts.spans(value)):
        paragraph = Paragraph(item)  # keeps bold words bold
        for span in reversed(texts.spans(value)):
            paragraph.replace(span.start, span.end, texts.finder.replacement(span))
    elif new != value:
        for child in list(item):
            item.remove(child)
        etree.SubElement(item, f"{MAIN}t").text = new
    for node in item.iter(f"{MAIN}t"):
        if node.text and node.text != node.text.strip():
            node.set(XML_SPACE, "preserve")


def formula_places(package: Package) -> Iterator[tuple[object, bool]]:
    """Every element with a formula in it, cells aside. True where a list of words can stand."""
    for name, root in package.xml.items():
        if not is_sheet_part(package, name):
            continue
        for element in root.iter(f"{MAIN}definedName", f"{MAIN}formula", f"{MAIN}formula1", f"{MAIN}formula2", f"{MAIN}calculatedColumnFormula", f"{MAIN}totalsRowFormula", f"{{{XM}}}f"):
            if element.text:
                yield element, local(element) in {"formula1", "formula2"} or local(element.getparent()) in {"formula1", "formula2"}


def owner_of(element):
    """The rule, the small chart or the name that a formula belongs to. A column of a table can stay without its formula."""
    return next((e for e in element.iterancestors() if local(e) in {"cfRule", "dataValidation", "sparkline", "sparklineGroup"}), element)


def write_formulas(workbook: Workbook, texts: Texts) -> None:
    package = workbook.package
    tables = {name: table for name, table in workbook.tables}
    by_sheet: dict[int, list[Table]] = defaultdict(list)
    for table in tables.values():
        by_sheet[table.sheet].append(table)
    for number, part in enumerate(workbook.parts):
        for (row, column), cell in part.cells.items():
            written = cell.find(f"{MAIN}f")
            if written is not None and written.text and (number, row, column) not in workbook.literals:
                table = next((t for t in by_sheet[number] if t.area[0] <= row <= t.area[2] and t.area[1] <= column <= t.area[3]), None)
                written.text = texts.formula(written.text, table)
    owners = {id(root): tables.get(name) for name, root in package.xml.items()}
    for element, as_list in list(formula_places(package)):
        try:
            if reads_elsewhere(element.text) or workbook.uses_gone(element.text):
                raise NotReadable("another file")
            element.text = texts.formula(element.text, owners.get(id(element.getroottree().getroot())), as_list=as_list)
            if as_list and element.text.startswith('"') and len(element.text) > _LONGEST_LIST:  # Excel does not open it
                texts.long_lists += take_out(owner_of(element))
        except NotReadable:
            texts.rules_gone += take_out(owner_of(element))
    root = package.xml[workbook.main]
    for i, part in enumerate(root.iterfind(f"{MAIN}sheets/{MAIN}sheet")):
        part.set("name", texts.sheet(workbook.parts[i].name))
    for element in root.iter(f"{MAIN}definedName"):
        element.set("name", texts.names.get(element.get("name", "").casefold(), element.get("name", "")))
    for name, table in workbook.tables:
        element = package.xml[name]
        new = texts.names.get(table.name.casefold(), table.name)
        element.set("displayName", new)
        element.set("name", new)
        for column in element.iterfind(f"{MAIN}tableColumns/{MAIN}tableColumn"):
            old = decoded(column.get("name", ""))
            column.set("name", texts.columns[table.name.casefold()].get(old.casefold(), old).replace("\n", "_x000a_"))
    for name in package.xml:
        if is_sheet_part(package, name):
            for link in package.xml[name].iter(f"{MAIN}hyperlink"):
                if link.get("location"):
                    try:
                        link.set("location", texts.formula(link.get("location")))
                    except NotReadable:
                        del link.attrib["location"]
