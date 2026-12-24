"""Pivot tables. The old ones never reach the result: each is read, its cells become formulas over the source, and a new one is
written from the cleaned source. So the names and amounts that a pivot table remembers have no way into the file.
"""

from __future__ import annotations

import datetime
import functools
import re
from collections import defaultdict
from collections.abc import Callable, Iterator
from itertools import islice
from dataclasses import dataclass, field, replace

from lxml import etree

from ..errors import AnonymizitError
from ..labels import plain
from ..report import Report
from ..sheets.book import Area, At, Book, Cell, Formula, Problem, Unknown, Values, text
from ..sheets.formula import MAX_COLUMN, MAX_ROW, Error, Name, NotReadable, Place, address, column_letters, pieces, quote_sheet, read, read_range
from ..sheets.functions import FUNCTIONS
from ..sheets.order import amounts_of, as_shown, labels_in_order, labels_of, runs, values_in_order
from ..sheets.pivot import (
    AGGREGATES, ALIKE, ELSEWHERE, KIND, LARGE, SHARES, SOURCE, STALE, SUBTOTALS, UNSEEN, VALUES, MOST_CELLS, MOST_LEVELS, Budget, Cache, Data, Field, Grouping, Line, NotKnown, Shown, Table, day_of, finite, is_number, key_of, lines_from_labels,
)
from .ooxml import TYPES, Package, R, S, link_kind, local
from .sheet_read import MAIN, Reader, Workbook, asks_a_pivot, decoded
from .sheet_text import Texts, _one_of_a_kind, says_nothing

X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml."
_LINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
_ERRORS = (NotKnown, NotReadable, Problem, Unknown, ValueError, KeyError, IndexError, ArithmeticError, RecursionError)
_LEAST = {"createdVersion": "6", "refreshedVersion": "6", "minRefreshableVersion": "3"}
_MOST_ITEMS = 200_000  # that one line of a table can point to
_MOST_TABLES = 200
_GONE = "PivotTable0"  # what a macro asks for when its pivot table is gone
_MOST_REMEMBERED = 5000  # old items that no cell shows, but a macro can ask for
_SAY_NOTHING = {0, 1, 100}  # numbers in the formula of a calculated field that need no word in the report
# What Excel itself calls groups. A longer number could be an amount, so it is looked at like any other text.
_GROUPS = {"range": re.compile(r"\d\d?-\d\d?"), "list": re.compile(r"groupe?\d{0,4}", re.I)}

# Settings that are yes, no or a number. Everything else in a pivot table is written anew or goes.
_OF_TABLE = set(
    """dataOnRows applyNumberFormats applyBorderFormats applyFontFormats applyPatternFormats applyAlignmentFormats applyWidthHeightFormats showError showMissing updatedVersion minRefreshableVersion
    createdVersion asteriskTotals showItems editData disableFieldList showCalcMbrs visualTotals showMultipleLabel showDataDropDown showDrill printDrill showMemberPropertyTips showDataTips enableWizard
    enableDrill enableFieldProperties preserveFormatting useAutoFormatting pageWrap pageOverThenDown subtotalHiddenItems rowGrandTotals colGrandTotals fieldPrintTitles itemPrintTitles mergeItem
    showDropZones indent showEmptyRow showEmptyCol showHeaders compact outline outlineData compactData published gridDropZones multipleFieldFilters fieldListSortAscending customListSort""".split()
)
_OF_FIELD = set(
    """showDropDowns compact outline subtotalTop dragToRow dragToCol dragToData dragToPage dragOff multipleItemSelectionAllowed showAll insertBlankRow insertPageBreak hideNewItems
    includeNewItemsInFilter defaultSubtotal sumSubtotal countASubtotal avgSubtotal maxSubtotal minSubtotal productSubtotal countSubtotal stdDevSubtotal stdDevPSubtotal varSubtotal varPSubtotal""".split()
)
_OF_STYLE = "showRowHeaders showColHeaders showRowStripes showColStripes showLastColumn".split()
_OF_ITEM = "h sd d e c".split()
_NUMBERS = {"indent", "updatedVersion", "minRefreshableVersion", "createdVersion", "firstHeaderRow", "firstDataRow", "firstDataCol", "rowPageCount", "colPageCount"}
_BUILT_IN = re.compile(r"PivotStyle(?:Light|Medium|Dark)\d{1,2}")
_HARMLESS = {"", "0", "-", "--", "n/a", "na", "s.o.", "values", "valeurs", "data", "données"}
_SUM_OF = re.compile(r"(?:sum|count|average|max|min|product|stddevp?|varp?|somme|nombre|nb|moyenne|produit)(?: of| de| -) ", re.I)
_LEVELS = {"months", "quarters", "years", "days"}
_LEVELS_SAID = {*_LEVELS, "mois", "trimestres", "annees", "jours"}


def _on(element, key: str, usual: bool = False) -> bool:
    return element.get(key, "1" if usual else "0") in {"1", "true"}


def _whole(element, key: str, end: int, usual: str | None = "0", start: int = 0) -> int:
    """A number that points into a list. One that points outside would be a place that nobody checks."""
    number = int(element.get(key, usual))
    if not start <= number < end:
        raise NotKnown(KIND)
    return number


def _settings(element, known) -> dict[str, str]:
    return {key: value for key, value in element.attrib.items() if key in known and re.fullmatch(r"\d{1,3}" if key in _NUMBERS else "0|1|true|false", value)}


def _each(root, path: str) -> list:
    return root.findall("/".join(MAIN + step for step in path.split("/")))


@dataclass(eq=False)
class _Old:
    """One pivot table of the source file."""

    root: etree._Element
    cache: etree._Element
    owner: str  # the part of its sheet
    sheet: int = -1
    table: Table | None = None
    cells: dict[tuple[int, int], Shown] = field(default_factory=dict)
    seen: set[str] = field(default_factory=set)  # every text in it that a reader sees
    new: Table | None = None
    name: str = ""  # of the new one
    place: dict[int, dict[int, int]] = field(default_factory=dict)  # for each field and old item, the new one


@dataclass
class _Asked:
    """A formula with GETPIVOTDATA in it, and the cell that each of them reads. None is one that the table does not show."""

    calls: list[tuple[_Old, tuple[int, int] | None]]
    group: tuple


class Pivots:
    def __init__(self, package: Package, report: Report) -> None:
        """Takes the pivot tables out of the file, so nothing of them can stay by mistake."""
        self.report = report
        self.olds: list[_Old] = []
        self.gone: dict[str, list[tuple[int, int, int, int, int]]] = defaultdict(list)  # why, and where they stood
        self.asked: dict[Cell, _Asked] = {}
        self.filtered = 0  # tables whose filters became a choice of items
        self.amounts = 0  # calculated fields with a typed number in them
        self.unsorted = 0  # tables that do not sort by themselves any more
        self.left: set[str] = set()  # names of groups that stay in the cells of a table that is taken out
        self._caches: dict[int, Cache | Exception] = {}
        targets = {(owner, link_kind(rel)): package.resolve(owner, rel.get("Target", "")) for _, owner, rel in package.relationships() if link_kind(rel) == "pivotCacheDefinition"}
        found = {}
        for _, owner, rel in package.relationships():
            name = package.resolve(owner, rel.get("Target", ""))
            if link_kind(rel) == "pivotTable" and package.role(name) == "pivotTable" and name in package.xml and name not in found and package.role(owner) == "worksheet":
                cache = package.xml.get(targets.get((name, "pivotCacheDefinition"), ""))
                if cache is not None and cache.tag == f"{MAIN}pivotCacheDefinition" and package.xml[name].tag == f"{MAIN}pivotTableDefinition":
                    found[name] = _Old(package.xml[name], cache, owner)
        self.olds = [found[name] for name in sorted(found)]
        old_parts = [name for name in package.raw if package.role(name) in {"pivotTable", "pivotCacheDefinition"}]
        for name in old_parts:
            package.remove_part(name)
        if old_parts:
            report.add(report.hidden_parts, "What pivot tables remember: copies of their source, old items, and who refreshed them")

    # --- before anything is changed ------------------------------------------------------------------------------

    def prove(self, workbook: Workbook) -> None:
        """Turns the cells of each pivot table into formulas over its source, and keeps those that give what was shown."""
        self.workbook = workbook
        for part in workbook.parts:
            for rule in workbook.package.xml[part.part].iter(f"{MAIN}conditionalFormatting", f"{{{X14}}}conditionalFormatting"):
                rule.attrib.pop("pivot", None)  # from now on it belongs to the cells
        numbers = {part.part: i for i, part in enumerate(workbook.parts)}
        values = Values(workbook.book, FUNCTIONS)
        self.budget = Budget()
        taken: set[Cell] = set()
        for number, old in enumerate(self.olds):
            old.sheet = numbers.get(old.owner, -1)
            try:
                if old.sheet < 0 or number >= _MOST_TABLES:
                    raise NotKnown(LARGE if number >= _MOST_TABLES else KIND)
                old.table = self._table(old, values)
                self._stand_alone(old)
                old.seen = {v for r, c in self._spots(old.table) if isinstance(v := self._shown(old.sheet, r, c), str)}
                old.cells = old.table.cells(lambda r, c, i=old.sheet: self._shown(i, r, c))
                if not taken.isdisjoint((old.sheet, *place) for place in old.cells):
                    raise NotKnown(KIND)
                taken |= {(old.sheet, *place) for place in old.cells}
            except _ERRORS as error:
                self._give_up(old, str(error) if isinstance(error, NotKnown) else KIND)
        self._try_out()
        self._ask()
        for old in self._good():
            for place in old.cells:
                _empty(workbook.parts[old.sheet].cells[place])  # from here on no old amount is left in the file
        workbook.book = _fresh(workbook.book)

    def _good(self) -> list[_Old]:
        return [old for old in self.olds if old.table is not None]

    def _give_up(self, old: _Old, why: str) -> None:
        old.table = old.new = None
        old.cells = {}
        try:
            area = read_range(old.root.find(f"{MAIN}location").get("ref"))
        except (AttributeError, NotReadable, TypeError):
            area = (1, 1, 1, 1)
        self.gone[why].append((max(old.sheet, 0), *area))

    def _shown(self, sheet: int, row: int, column: int) -> object:
        return self.workbook.book.sheets[sheet].values.get((row, column))

    @staticmethod
    def _spots(table: Table) -> Iterator[tuple[int, int]]:
        r1, c1, r2, c2 = table.page_area
        yield from ((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1))
        for i in range(table.top, table.bottom + 1):
            for j in range(table.left, table.right + 1):
                if i < table.top + table.row_start or j < table.left + table.column_start:
                    yield i, j

    def _stand_alone(self, old: _Old) -> None:
        """Two pivot tables never share a cell, and nobody types a formula into one."""
        new = old.table
        for other in self._good():
            if other is not old and other.sheet == old.sheet and other.table.top <= new.bottom and new.top <= other.table.bottom and other.table.left <= new.right and new.left <= other.table.right:
                raise NotKnown(KIND)
        held = self.workbook.book.sheets[old.sheet]
        few = held.formulas if len(held.formulas) < (new.bottom - new.top + 1) * (new.right - new.left + 1) else ((r, c) for r in range(new.top, new.bottom + 1) for c in range(new.left, new.right + 1))
        if any(new.top <= r <= new.bottom and new.left <= c <= new.right and (r, c) in held.formulas for r, c in few):
            raise NotKnown(STALE)

    def _try_out(self) -> None:
        """Two tables can read each other, so each goes on its own when it turns out wrong, and the others are worked out again."""
        book = self.workbook.book
        while True:
            typed: dict[Cell, object] = {}
            for old in self._good():
                held = book.sheets[old.sheet]
                name = self.workbook.parts[old.table.cache.area.sheet].name
                for place, shown in old.cells.items():
                    typed[(old.sheet, *place)] = held.values.pop(place, None)
                    held.formulas[place] = Formula(shown.written(name))
            values = Values(book, FUNCTIONS)
            wrong = [old for old in self._good() if not all(self._same(values, (old.sheet, *place), typed) for place in old.cells)]
            if not wrong:
                self.workbook.saved.update(typed)
                return
            for cell, value in typed.items():
                del book.sheets[cell[0]].formulas[cell[1:]]
                if value is not None:
                    book.sheets[cell[0]].values[cell[1:]] = value
            for old in wrong:
                self._give_up(old, STALE)

    @staticmethod
    def _same(values: Values, cell: Cell, typed: dict[Cell, object]) -> bool:
        known, value = values.known(cell)
        return known and alike(value, typed[cell])

    # --- reading one table ---------------------------------------------------------------------------------------------

    def _table(self, old: _Old, values: Values) -> Table:
        root = old.root
        listed = ("pivotFields/pivotField/items/item", "rowItems/i", "colItems/i")
        self.budget.spend("items", sum(len(_each(root, path)) for path in listed) + sum(len(_each(old.cache, f"cacheFields/cacheField/{path}")) for path in ("sharedItems/*", "fieldGroup/groupItems/*")))
        cache = self._cache(old, values)
        place = root.find(f"{MAIN}location")
        top, left, bottom, right = read_range(place.get("ref", ""))
        row_start, column_start = _whole(place, "firstDataRow", 50, None), _whole(place, "firstDataCol", 300, None)
        fields = _each(root, "pivotFields/pivotField")
        if len(fields) != len(cache.fields) or bottom - top + 1 <= row_start or right - left + 1 < column_start:
            raise NotKnown(KIND)
        rows, columns = ([_whole(e, "x", len(fields), None, VALUES) for e in _each(root, f"{kind}/field")] for kind in ("rowFields", "colFields"))
        pages = [_whole(e, "fld", len(fields), None) for e in _each(root, "pageFields/pageField")]
        real = [f for f in [*rows, *columns, *pages] if f != VALUES]
        if max(len(rows), len(columns), len(pages)) > MOST_LEVELS or len(cache.fields) > MAX_COLUMN:
            raise NotKnown(LARGE)
        if len(set(real)) != len(real) or -1 in rows + columns or (rows + columns).count(VALUES) > 1:
            raise NotKnown(KIND)
        table = Table(cache, old.sheet, top, left, row_start, column_start, rows, columns, [], [], [self._data(e, cache) for e in _each(root, "dataFields/dataField")])
        table.missing = root.get("missingCaption", "")
        if not 0 < len(table.data) <= MOST_LEVELS:
            raise NotKnown(KIND)
        self._choices(table, fields, _each(root, "pageFields/pageField"))
        self._page_area(table, place)
        if _each(root, "rowItems/i") and _each(root, "colItems/i"):
            table.rows = self._lines(_each(root, "rowItems/i"), rows, table)
            table.columns = self._lines(_each(root, "colItems/i"), columns, table)
        full = [[line for line in lines if line.kind != "blank"] for lines in (table.rows, table.columns)]
        if not all(full) or any(len(set(lines)) < len(lines) for lines in full):  # LibreOffice 26 can write the same line for two kinds of sums
            shown = lambda r, c: self._shown(old.sheet, r, c)  # noqa: E731
            self.budget.spend("items", (bottom - top + 1) * column_start + (right - left + 1) * row_start)
            table.rows = lines_from_labels([[shown(r, c) for c in range(left, left + column_start)] for r in range(top + row_start, bottom + 1)], rows, table) if column_start else [Line("grand", ())] * (bottom - top + 1 - row_start)
            deep = len([f for f in columns if f != VALUES]) + (len(table.data) > 1 and VALUES not in rows and len([f for f in rows if f != VALUES]) == column_start)
            heads = [[shown(r, c) for r in range(top + row_start - deep, top + row_start)] for c in range(left + column_start, right + 1)] if deep else [[] for _ in range(left + column_start, right + 1)]
            table.columns = lines_from_labels(heads, columns, table) if deep else [Line("grand", ())] * len(heads)
        if table.bottom != bottom or table.right != right:
            raise NotKnown(KIND)
        if len(table.rows) * len(table.columns) > MOST_CELLS or (row_start + column_start) * (len(table.rows) + len(table.columns)) > MOST_CELLS:
            raise NotKnown(LARGE)
        if _each(root, "filters/filter") or any(_on(e, "autoShow") for e in fields):
            self._filters_to_choices(table)
        return table

    def _cache(self, old: _Old, values: Values) -> Cache:
        """Several pivot tables can have the same source."""
        key = id(old.cache)
        if key not in self._caches:
            try:
                self._caches[key] = self._new_cache(old.cache, values)
            except _ERRORS as error:
                self._caches[key] = error
        if isinstance(self._caches[key], Exception):
            raise self._caches[key]
        return self._caches[key]

    def _new_cache(self, root, values: Values) -> Cache:
        source = root.find(f"{MAIN}cacheSource")
        if source is None or source.get("type") != "worksheet" or source.get("connectionId"):
            raise NotKnown(ELSEWHERE)
        if any(local(e) not in {"cacheSource", "cacheFields", "extLst"} and len(e) for e in root):
            raise NotKnown(KIND)
        area = self._area(source.find(f"{MAIN}worksheetSource"), self.workbook, values)
        fields, column = [], area.column1
        listed = _each(root, "cacheFields/cacheField")
        for element in listed:
            one = self._field(element, len(listed))
            if _on(element, "databaseField", True):
                one.column = column
                column += 1
            fields.append(one)
        if column != area.column2 + 1 or not fields:
            raise NotKnown(STALE)

        def shown(row: int, column: int) -> object:
            known, value = values.known((area.sheet, row, column))
            if not known:
                raise NotKnown(SOURCE)
            return _as_item(value)

        for one in fields:
            if one.column is not None and not _is_called(one.name, shown(area.row1, one.column)):
                raise NotKnown(STALE)
        return Cache(fields, area, values.book.used(area.sheet)[0], shown, self.workbook.book.starts_1904, self.budget)

    @staticmethod
    def _area(source, workbook: Workbook, values: Values) -> Area:
        """The cells below a pivot table: A1:D20 of a sheet, a table, or a name that somebody gave to some cells."""
        if source is None or source.get(f"{{{R}}}id"):
            raise NotKnown(ELSEWHERE)
        book = workbook.book
        sheet = book.by_name.get(source.get("sheet", "").casefold())
        if source.get("name"):
            table = book.tables.get(source.get("name").casefold())
            if table is not None:
                r1, c1, r2, c2 = table.area
                area = Area(table.sheet, r1, c1, r2 - table.totals, c2)
                if not table.header:
                    raise NotKnown(KIND)
                return area
            area = values.value(Name(source.get("sheet"), source.get("name")), At(sheet or 0, 1, 1))
        else:
            if sheet is None:
                raise NotKnown(ELSEWHERE)
            r1, c1, r2, c2 = read_range(source.get("ref", ""))
            area = Area(sheet, r1, c1, r2, c2)
        if not isinstance(area, Area) or area.height < 2 or area.row2 > MAX_ROW or area.column2 > MAX_COLUMN:
            raise NotKnown(ELSEWHERE)
        return area

    def _field(self, element, count: int) -> Field:
        if element.get("formula") is not None:
            return Field(decoded(element.get("name", "")), formula=element.get("formula"))
        shared = element.find(f"{MAIN}sharedItems")
        items = [_item(e, self.workbook.book.starts_1904) for e in shared] if shared is not None else []
        one = Field(decoded(element.get("name", "")), items=items, dates=shared is not None and any(local(e) == "d" for e in shared))
        group = element.find(f"{MAIN}fieldGroup")
        if group is None:
            if not _on(element, "databaseField", True):
                raise NotKnown(KIND)
            return one
        if group.get("base") is not None:
            base = _whole(group, "base", count)
            one.base = base if not _on(element, "databaseField", True) else None
        if group.get("par") is not None:
            one.parent = _whole(group, "par", count)
        ranges, listed = group.find(f"{MAIN}rangePr"), group.find(f"{MAIN}discretePr")
        captions = [e.get("v", "") for e in _each(group, "groupItems/s")]
        if ranges is None and listed is None:
            return one
        if len(captions) != len(_each(group, "groupItems/*")) or len(captions) < (2 if listed is None else 1):
            raise NotKnown(KIND)
        if listed is not None:
            one.group = Grouping("list", captions, [_whole(e, "v", len(captions)) for e in _each(listed, "x")])
            return one
        by = ranges.get("groupBy", "range")
        automatic = _on(ranges, "autoStart", True), _on(ranges, "autoEnd", True)
        if by == "range":
            start, end, step = (finite(ranges.get(key, usual)) for key, usual in (("startNum", "x"), ("endNum", "x"), ("groupInterval", "1")))
            if step <= 0 or end < start:
                raise NotKnown(KIND)
        elif by in _LEVELS and ranges.get("groupInterval", "1") == "1":
            start, end = (_day(ranges.get(key, ""), self.workbook.book.starts_1904) for key in ("startDate", "endDate"))
            step = 1.0
            if len(captions) != {"months": 14, "quarters": 6, "days": 368}.get(by, len(captions)):
                raise NotKnown(KIND)
        else:
            raise NotKnown(KIND)
        one.group = Grouping(by, captions, start=start, end=end, step=step, automatic=automatic)
        return one

    @staticmethod
    def _data(element, cache: Cache) -> Data:
        share, function = element.get("showDataAs", "normal"), element.get("subtotal", "sum")
        if function not in AGGREGATES or share not in SHARES | {"normal"} or any(e.get("pivotShowAs") for e in element.iter()):
            raise NotKnown(KIND)
        return Data(element.get("name", ""), _whole(element, "fld", len(cache.fields), None), function, share if share in SHARES else None)

    def _choices(self, table: Table, fields: list, pages: list) -> None:
        """The items of each field, in the order of the table, and those that somebody took out."""
        self._items: dict[int, list[int]] = {}
        for number, element in enumerate(fields):
            if element.get("name") is not None:
                table.names[number] = element.get("name")
            size = len(table.cache.items(number))
            order = []
            for item in _each(element, "items/item"):
                if item.get("t", "data") != "data":
                    if item.get("t") not in {"default", *SUBTOTALS}:
                        raise NotKnown(KIND)
                    continue
                if _on(item, "f"):
                    raise NotKnown(KIND)  # a calculated item
                place = _whole(item, "x", size, None)
                order.append(place)
                if item.get("n") is not None:
                    table.captions[number, place] = item.get("n")
                if _on(item, "h"):
                    table.hidden.setdefault(number, set()).add(place)
                if not _on(item, "sd", True):
                    table.closed.add((number, place))
            if len(set(order)) != len(order):
                raise NotKnown(KIND)
            self._items[number] = order
        for element in pages:
            number = _whole(element, "fld", len(fields))
            order = self._items[number]
            table.pages[number] = order[_whole(element, "item", len(order))] if element.get("item") is not None else None

    @staticmethod
    def _page_area(table: Table, place) -> None:
        down, right = _whole(place, "rowPageCount", 300), _whole(place, "colPageCount", 50)
        if table.pages and down:
            table.page_area = max(1, table.top - 1 - down), table.left, table.top - 2, min(MAX_COLUMN, table.left + 3 * max(right, 1) - 1)

    def _lines(self, elements: list, fields: list[int], table: Table) -> list[Line]:
        out: list[Line] = []
        before: list[int] = []
        for element in elements:
            kind = element.get("t", "data")
            if kind not in {"data", "default", "grand", "blank", *SUBTOTALS}:
                raise NotKnown(KIND)
            data = _whole(element, "i", len(table.data))
            if kind in {"grand", "blank"}:
                out.append(Line(kind, (), data))
                continue
            now = [*before[: _whole(element, "r", len(before) + 1)], *(_whole(e, "v", _MOST_ITEMS) for e in _each(element, "x"))]
            if len(now) > len(fields):
                raise NotKnown(KIND)
            before = now
            items = []
            for f, place in zip(fields, now):
                if f == VALUES:
                    data = place
                    items.append((f, place))
                else:
                    items.append((f, self._items[f][place]))
            if data >= len(table.data):
                raise NotKnown(KIND)
            out.append(Line(kind, tuple(items), data))
        return out

    def _filters_to_choices(self, table: Table) -> None:
        """"The best ten" or "larger than 50,000" would choose others now, and has an amount in it. The items that it chose stay chosen."""
        for f in table.on_axis():
            if f not in table.pages:
                seen = {item for line in [*table.rows, *table.columns] for g, item in line.items if g == f}
                table.hidden[f] = table.hidden.get(f, set()) | (set(range(len(table.cache.items(f)))) - seen)
        self.filtered += 1

    # --- formulas that ask a pivot table -------------------------------------------------------------------------------

    def _ask(self) -> None:
        book, saved = self.workbook.book, self.workbook.saved
        asking = [(i, *place) for i, sheet in enumerate(book.sheets) for place, formula in sheet.formulas.items() if asks_a_pivot(formula.text)]
        values = Values(book, FUNCTIONS)
        wrong: set[tuple] = set()
        for cell in asking:
            formula = book.sheets[cell[0]].formulas[cell[1:]]
            written = self.workbook.parts[cell[0]].cells[cell[1:]].find(f"{MAIN}f")
            group = (cell[0], written.get("si")) if written is not None and written.get("t") == "shared" else cell
            try:
                calls = _calls(formula.text)[1::2]
                self.asked[cell] = _Asked([self._answer(call, At(*cell, formula.moved), values) for call in calls], group)
                if any(place is None and _names_an_item(call) for call, (_, place) in zip(calls, self.asked[cell].calls)):
                    raise NotKnown(STALE)  # a customer or an amount that the table does not have. Nothing else would say that it stands here
                book.sheets[cell[0]].formulas[cell[1:]] = replace(formula, text=self._with_places(formula.text, self.asked[cell]))
            except _ERRORS:
                wrong.add(group)
                book.sheets[cell[0]].formulas[cell[1:]] = replace(formula, text="NA()")
        values = Values(book, FUNCTIONS)
        for cell in self.asked:
            known, value = values.known(cell)
            if known and not alike(value, saved.get(cell)):
                wrong.add(self.asked[cell].group)
        for cell in asking:
            asked = self.asked.get(cell)
            if asked is None or asked.group in wrong:
                self.asked.pop(cell, None)
                self.workbook.type_in(cell)

    def _answer(self, call: str, at: At, values: Values) -> tuple[_Old, tuple[int, int] | None]:
        args = read(call).args
        if len(args) < 2 or len(args) % 2:
            raise NotKnown(STALE)
        place = values.value(args[1], at)
        if not isinstance(place, Area):
            raise NotKnown(STALE)
        old = next((old for old in self._good() if old.sheet == place.sheet and old.table.holds(place.row1, place.column1)), None)
        if old is None:
            raise NotKnown(ELSEWHERE)
        table = old.new or old.table
        given = [values.single(values.value(arg, at)) for arg in (args[0], *args[2:])]
        return old, table.find(given[0], list(zip(given[1::2], given[2::2])))

    def _with_places(self, text: str, asked: _Asked, names: Callable[[str], str] = str) -> str:
        """The same formula, with the cell in the place of each GETPIVOTDATA. For working it out only."""
        whole = _calls(text)
        for i, (old, place) in enumerate(asked.calls):
            whole[2 * i + 1] = "#REF!" if place is None else quote_sheet(names(self.workbook.parts[old.sheet].name)) + _fixed(*place)
        return "".join(whole)

    # --- names ------------------------------------------------------------------------------------------------------------

    @staticmethod
    def _captions(table: Table) -> set[str]:
        """The groups of a table that Excel named itself: 21-30, or Group1."""
        groups = [group for f in table.on_axis() if (group := table.cache.fields[f].group) and group.by in _GROUPS]
        return {caption for group in groups for caption in group.captions if _GROUPS[group.by].fullmatch(caption)}

    def captions(self) -> set[str]:
        """Those groups that stand in the cells of their own tables only. Anywhere else, 21-30 can be a reference."""
        found: set[str] = set()
        own: set[Cell] = set()
        sheets = self.workbook.book.sheets
        for old in self._good():
            captions = self._captions(old.table)
            found |= captions
            own |= {(old.sheet, *place) for place in self._spots(old.table) if captions and sheets[old.sheet].values.get(place) in captions}
        return found - {value for i, sheet in enumerate(sheets) for place, value in sheet.values.items() if isinstance(value, str) and value in found and (i, *place) not in own}

    def remembered(self) -> Iterator[tuple[str, str]]:
        """The head and the items of each column, also of a table that goes and of rows that were deleted. First those that a cell still shows."""
        shown = {value for sheet in self.workbook.book.sheets for value in sheet.values.values() if isinstance(value, str)}
        found: dict[tuple[str, str], None] = {}
        for old in self.olds:
            for one in _each(old.cache, "cacheFields/cacheField"):
                for item in _each(one, "sharedItems/s"):
                    found[one.get("name", ""), item.get("v", "")] = None
        yield from islice(sorted(found, key=lambda pair: pair[1] not in shown), max(_MOST_REMEMBERED, sum(value in shown for _, value in found)))

    def words(self) -> list[str]:
        """The texts that can go into the result and may stand in no cell as they are. Every other one is dropped, or is a cell too."""
        out: list[str] = []
        for old in self._good():
            out += [one.name for one in old.table.data] + [one.name for one in old.table.cache.fields if one.column is None]
        return [word for word in dict.fromkeys(out) if word.strip() and not says_nothing(word)]

    def usual(self) -> set[str]:
        """"Sum of Sales" says no more than the head of the column, so nobody has to look at it for names."""
        out = set()
        for old in self._good():
            for one in old.table.data:
                head = old.table.cache.fields[one.field].name
                if one.name.endswith(head) and _SUM_OF.fullmatch(one.name.removesuffix(head)):
                    out |= {one.name, f"Total {one.name}"}
        return out

    # --- the cleaned workbook ----------------------------------------------------------------------------------------------

    def install(self, result: Workbook, texts: Texts) -> None:
        """The same formulas again, over the cleaned cells."""
        self.result, self.texts = result, texts
        for old in self._good():
            name = texts.sheet(self.workbook.parts[old.table.cache.area.sheet].name)
            held = result.book.sheets[old.sheet]
            for place, shown in old.cells.items():
                held.values.pop(place, None)
                held.formulas[place] = Formula(shown.written(name, texts.clean))
        for cell, asked in self.asked.items():
            held = result.book.sheets[cell[0]]
            held.formulas[cell[1:]] = replace(held.formulas[cell[1:]], text=self._with_places(held.formulas[cell[1:]].text, asked, texts.sheet))
        result.book = _fresh(result.book)

    def write(self, package: Package, result: Workbook, values: Values, doubted: set[Cell]) -> None:
        """New pivot tables from the cleaned source. Where that is not possible, the numbers stay, and the pivot table goes."""
        def now(cell: Cell) -> object:
            known, value = values.known(cell)
            if not known or cell in doubted:
                raise NotKnown(SOURCE)
            return _as_item(value)

        caches: dict[int, list[_Old]] = defaultdict(list)
        for old in self._good():
            caches[id(old.table.cache)].append(old)
        written = tables = 0
        waiting = list(reversed(caches.values()))
        while waiting:
            olds = waiting.pop()
            try:
                cache, new_place = self._cleaned_cache(olds, now)
                source = self._new_source(olds[0].cache, olds[0].table.cache.area, result, values)
            except _ERRORS as error:
                if len(olds) > 1:  # what stops one of them may not stop the others
                    waiting += [[old] for old in reversed(olds)]
                else:
                    self._give_up_late(olds[0], str(error) if isinstance(error, NotKnown) else ALIKE)
                continue
            for old in olds:
                try:
                    old.new = self._cleaned_table(old, cache, new_place, now)
                except _ERRORS as error:
                    self._give_up_late(old, str(error) if isinstance(error, NotKnown) else ALIKE)
            olds = [old for old in olds if old.new]
            if not olds:
                continue
            written += 1
            self.amounts += sum(_has_typed_number(one) for one in cache.fields)
            self.unsorted += sum(self._stopped_sorting(old) for old in olds)
            part = _add(package, f"xl/pivotCache/pivotCacheDefinition{written}.xml", self._write_cache(olds, cache, source), "pivotCacheDefinition")
            _list_in_workbook(package, result.main, written, _link(package, result.main, part, "pivotCacheDefinition"))
            for old in olds:
                tables += 1
                old.name = f"PivotTable{tables}"
                name = _add(package, f"xl/pivotTables/pivotTable{tables}.xml", self._write_table(old, written, package), "pivotTable")
                _link(package, name, part, "pivotCacheDefinition")
                _link(package, old.owner, name, "pivotTable")
        self._drop_dead_questions(result, values)
        self._tell(tables)

    def names(self) -> dict[str, str]:
        """What each pivot table is called now, for the macros. One that is gone, or a name that two of them had, leads nowhere."""
        found: dict[str, str] = {}
        for old in self.olds:
            if name := (old.root.get("name") or "").casefold():
                found[name] = _GONE if name in found else old.name or _GONE
        return found

    def _give_up_late(self, old: _Old, why: str) -> None:
        """The numbers in its cells are right, so they stay."""
        table = old.table
        old.new = None
        self.left |= self._captions(table) & self.texts.captions
        self.gone[why].append((old.sheet, table.top, table.left, table.bottom, table.right))

    @staticmethod
    def _used(olds: list[_Old]) -> list[int]:
        """The fields whose items have to be listed: those that a table shows, and those that their groups are made of."""
        fields = olds[0].table.cache.fields
        used = {f for old in olds for f in old.table.on_axis()} | {i for i, one in enumerate(fields) if one.group}
        return sorted(used | {fields[f].base for f in used if fields[f].base is not None})

    def _cleaned_cache(self, olds: list[_Old], now: Callable[[Cell], object]) -> tuple[Cache, dict[int, dict[int, int]]]:
        """The same fields with the values that the source has now, and for each old item the place of its new one."""
        old = olds[0].table.cache
        used = self._used(olds)
        heads = [None if f.column is None else now((old.area.sheet, old.area.row1, f.column)) for f in old.fields]
        taken: set[str] = set()
        seen = set().union(*(one.seen for one in olds))
        names = [_one_of_a_kind(self._made_name(old, i, seen) if head is None else text(head), taken, 255, "") for i, head in enumerate(heads)]
        new = Cache([Field(name, f.column, parent=f.parent) for name, f in zip(names, old.fields)], old.area, old.lines[-1] if len(old.lines) else 0, lambda r, c: now((old.area.sheet, r, c)), old.starts_1904, Budget())
        new.lines = old.lines
        place: dict[int, dict[int, int]] = {}
        for f in used:
            place[f] = self._cleaned_items(old, new, f)
        for f in used:  # the values first, then what is made of them
            self._cleaned_groups(old, new, f, place, seen)
        for f in range(len(old.fields)):
            self._cleaned_formula(old, new, f)
        return new, place

    @staticmethod
    def _cleaned_items(old: Cache, new: Cache, f: int) -> dict[int, int]:
        """Lines that had the same item have to have the same one now, and the others another one."""
        if old.fields[f].column is None:
            return {}
        if old.fields[f].group and old.fields[f].group.by != "list" and not old.fields[f].items:
            return {}
        place: dict[int, int] = {}
        taken: dict[tuple, int] = {}
        one = new.fields[f]
        one.dates = old.fields[f].dates
        for line, item in zip(old.lines, old.places(f, False)):
            value = new.value(line, f)
            key = key_of(value, one.dates)
            if item not in place:
                if key in taken:
                    raise NotKnown(ALIKE)
                place[item] = taken[key] = len(one.items)
                one.items.append(value)
            elif taken.get(key) != place[item]:
                raise NotKnown(ALIKE)
        return place

    def _cleaned_groups(self, old: Cache, new: Cache, f: int, place: dict[int, dict[int, int]], seen: set[str]) -> None:
        group = old.fields[f].group
        new.fields[f].base = old.fields[f].base
        if group is None:
            return
        shown = old.places(f)
        base = f if old.fields[f].base is None else old.fields[f].base
        if group.by == "list":
            order = {item: i for i, item in enumerate(dict.fromkeys(shown))}
            members = [0] * len(place[base])
            for item, now in place[base].items():
                members[now] = order[group.members[item]]
            captions = [self.texts.clean(group.captions[item]) if group.captions[item] in seen else f"Group{i + 1}" for item, i in order.items()]
            new.fields[f].group = Grouping("list", captions, members)
        else:
            if any(old.value(line, base) != new.value(line, base) for line in old.lines):
                raise NotKnown(ALIKE)  # the numbers moved, and are in other groups now
            start, end = self._ends(group, [v for line in old.lines if is_number(v := old.value(line, base))])
            now = new.fields[f].group = replace(group, start=start, end=end)
            order = {item: item for item in range(len(group.captions))}
            if group.by == "years":
                order = self._cleaned_years(group, now, old.starts_1904)
            else:
                now.captions = [self.texts.clean(caption) if caption in seen else now.usual(i, old.starts_1904) for i, caption in enumerate(group.captions)]
        captions = new.fields[f].group.captions
        if len({caption.casefold() for caption in captions}) != len(captions) or new.places(f) != [order[item] for item in shown]:
            raise NotKnown(ALIKE)
        place[f] = order

    @staticmethod
    def _cleaned_years(old: Grouping, new: Grouping, starts_1904: bool) -> dict[int, int]:
        """The years from the first day to the last one. The old list can go back to lines that were deleted long ago."""
        years = _years(new.start, new.end, new.automatic[1], starts_1904)
        new.captions = ["", *years, ""]
        new.captions = [new.usual(0, starts_1904), *years, new.usual(len(years) + 1, starts_1904)]
        place = {year: i for i, year in enumerate(years, 1)}
        return {0: 0, len(old.captions) - 1: len(years) + 1} | {i: place[caption] for i, caption in enumerate(old.captions) if caption in place}

    @staticmethod
    def _ends(group: Grouping, numbers: list[float]) -> tuple[float, float]:
        """A group can still start at the lowest number of lines that were deleted long ago."""
        if not numbers:
            raise NotKnown(STALE)
        if group.by == "range":
            if (group.automatic[0] and group.start != min(numbers)) or (group.automatic[1] and group.end != max(numbers)):
                raise NotKnown(STALE)
            return group.start, group.end
        return (float(int(min(numbers))) if group.automatic[0] else group.start), (float(int(max(numbers)) + 1) if group.automatic[1] else group.end)

    def _made_name(self, cache: Cache, number: int, seen: set[str]) -> str:
        """The name of a field that is no column. When it stands nowhere in the table, only a usual one can stay."""
        name = cache.fields[number].name
        self.budget.spend("steps", len(seen))
        if any(name in shown for shown in seen) or plain(name) in _LEVELS_SAID:
            return self.texts.clean(name)
        return f"Field{number + 1}"

    def _data_name(self, old: _Old, one: Data, cache: Cache) -> str:
        """"Sum of Sales" stands above the numbers. If it does not, it is a leftover, and gets the name that Excel would give."""
        if any(one.name in shown for shown in old.seen):
            return self.texts.clean(one.name)
        return f"{one.function[0].upper()}{one.function[1:]} of {cache.fields[one.field].name}"

    def _cleaned_formula(self, old: Cache, new: Cache, f: int) -> None:
        if old.fields[f].formula is not None:
            new.fields[f].formula = "".join(word if g is None else "'" + new.fields[g].name.replace("'", "''") + "'" for word, g in old.words(f))

    def _cleaned_table(self, old: _Old, cache: Cache, place: dict[int, dict[int, int]], now: Callable[[Cell], object]) -> Table:
        table = old.table
        axes = set(table.on_axis())
        if any(f not in axes and items & set(table.cache.places(f)) for f, items in table.hidden.items()):
            raise NotKnown(UNSEEN)
        shown = {(f, item) for line in [*table.rows, *table.columns] for f, item in line.items if f != VALUES} | {(f, item) for f, item in table.pages.items() if item is not None}

        def line(one: Line) -> Line:
            return replace(one, items=tuple((f, item if f == VALUES else place[f][item]) for f, item in one.items))

        data = [replace(one, name=self._data_name(old, one, cache)) for one in table.data]
        names = {f: self.texts.clean(name) for f, name in table.names.items() if name in old.seen}
        called = [name.casefold() for name in [*(one.name for one in data), *(names.get(i, one.name) for i, one in enumerate(cache.fields))]]
        if len(set(called)) != len(called) or any(not one.name.strip() for one in data):
            raise NotKnown(ALIKE)
        captions = {(f, place[f][item]): self.texts.clean(caption) for (f, item), caption in table.captions.items() if (f, item) in shown}
        for f in {f for f, _ in captions}:  # two items cannot read the same
            read_as = [str(captions.get((f, i), text(item) if not isinstance(item, Error) else item.code)).casefold() for i, item in enumerate(cache.items(f))]
            if len(set(read_as)) != len(read_as):
                raise NotKnown(ALIKE)
        hidden = {f: {place[f][item] for item in items if item in place.get(f, {})} for f, items in table.hidden.items()}
        new = replace(
            table, cache=cache, rows=[line(one) for one in table.rows], columns=[line(one) for one in table.columns], data=data, names=names, captions=captions, hidden=hidden,
            pages={f: None if item is None else place[f][item] for f, item in table.pages.items()}, missing=self._caption(old, "missingCaption") or "",
            order={}, sorts={}, closed=set(),
        )
        old.place = place
        self._put_in_order(old, new, now)
        return new

    def _put_in_order(self, old: _Old, new: Table, now: Callable[[Cell], object]) -> None:
        """Every line stays where it is when Excel refreshes the table. It only goes on sorting when it would sort them the same way."""
        shown = {**runs(new.rows), **runs(new.columns)}
        size = sum(len(line.items) for line in [*new.rows, *new.columns])
        if any(a >= b for run in shown.get(VALUES, ()) for a, b in zip(run, run[1:])):
            raise NotKnown(KIND)
        fields = _each(old.root, "pivotFields/pivotField")
        for number in new.on_axis():
            places = {place: old.place[number][place] for item in _each(fields[number], "items/item") if item.get("t", "data") == "data" and (place := int(item.get("x"))) in old.place[number]}
            listed = list(places.values())
            how, by = fields[number].get("sortType"), _sorted_by(fields[number], len(new.data))
            self.budget.spend("steps", size if by else 0)
            if how in {"ascending", "descending"} and by is not False and self._sorts_the_same(old, new, number, by, places, how == "descending", now):
                new.order[number], new.sorts[number] = listed, (how, by)
                if by:
                    continue
            new.order[number] = as_shown(listed, shown.get(number, []))
            if new.order[number] != listed:
                new.sorts.pop(number, None)

    @staticmethod
    def _sorts_the_same(old: _Old, new: Table, number: int, by: int, places: dict[int, int], down: bool, now: Callable[[Cell], object]) -> bool:
        if by:
            cells = amounts_of(new, number, by - 1)
            return bool(cells) and all(values_in_order([None if cell is None else now((new.sheet, *cell)) for cell in run], down) for run in cells)
        labels, before = labels_of(new, number, list(places.values())), labels_of(old.table, number, list(places))
        return labels is not None and (labels_in_order(labels, down) or (new.cache.fields[number].group is None and labels == before))

    @staticmethod
    def _stopped_sorting(old: _Old) -> bool:
        fields = _each(old.root, "pivotFields/pivotField")
        return any(fields[f].get("sortType") in {"ascending", "descending"} and f not in old.new.sorts for f in old.new.on_axis())

    def _caption(self, old: _Old, key: str, element=None) -> str | None:
        """A caption stays when a reader sees it, and then it reads like the cell does. The others are leftovers."""
        found = (old.root if element is None else element).get(key)
        if found is None or not (found in old.seen or found.casefold().strip() in _HARMLESS):
            return None
        new = self.texts.clean(found)
        return None if self.texts.finder.leaks(new) else new

    def _new_source(self, root, area: Area, result: Workbook, values: Values) -> dict[str, str]:
        source = root.find(f"{MAIN}cacheSource/{MAIN}worksheetSource")
        out = {}
        if source.get("name"):
            out["name"] = self.texts.names.get(source.get("name").casefold(), source.get("name"))
        else:
            r1, c1, r2, c2 = read_range(source.get("ref"))
            out["ref"] = f"{address(r1, c1)}:{address(r2, c2)}"
        if source.get("sheet") and source.get("sheet").casefold() in self.workbook.book.by_name:
            out["sheet"] = self.texts.sheet(source.get("sheet"))
        if self._area(etree.Element("source", out), result, values) != area:
            raise NotKnown(ALIKE)
        return out

    # --- writing -----------------------------------------------------------------------------------------------------------

    def _write_cache(self, olds: list[_Old], cache: Cache, source: dict[str, str]) -> etree._Element:
        root = etree.Element(f"{MAIN}pivotCacheDefinition", {"saveData": "0", "refreshOnLoad": "1", **_LEAST}, nsmap={None: S, "r": R})
        etree.SubElement(etree.SubElement(root, f"{MAIN}cacheSource", type="worksheet"), f"{MAIN}worksheetSource", source)
        fields = etree.SubElement(root, f"{MAIN}cacheFields", count=str(len(cache.fields)))
        parents = _parents(cache.fields)
        for number, one in enumerate(cache.fields):
            element = etree.SubElement(fields, f"{MAIN}cacheField", name=_encoded(one.name), numFmtId="14" if one.dates else "0")
            if one.column is None:
                element.set("databaseField", "0")
                if one.formula is not None:
                    element.set("formula", one.formula)
                    continue
            else:
                self._write_items(etree.SubElement(element, f"{MAIN}sharedItems"), one, cache.starts_1904)
            if one.group or number in parents:
                self._write_group(etree.SubElement(element, f"{MAIN}fieldGroup"), number, one, parents, cache.starts_1904)
        return root

    @staticmethod
    def _write_items(shared, one: Field, starts_1904: bool) -> None:
        kinds = set()
        numbers = [item for item in one.items if is_number(item)]
        for item in one.items:
            if one.dates and is_number(item):
                kind, value = "d", day_of(item, starts_1904).isoformat()
            elif item is None:
                kind, value = "m", None
            elif isinstance(item, bool):
                kind, value = "b", str(int(item))
            elif isinstance(item, Error):
                kind, value = "e", item.code
            else:
                kind, value = ("s", _encoded(item)) if isinstance(item, str) else ("n", f"{item:.17g}" if float(f"{item:.15g}") != item else f"{item:.15g}")
            kinds.add(kind)
            etree.SubElement(shared, f"{MAIN}{kind}", {} if value is None else {"v": value})
        if not one.items:
            return
        words = bool(kinds & {"s", "b", "e"})
        said = {"containsSemiMixedTypes": "0" if not words and "m" not in kinds else None, "containsNonDate": "0" if "d" in kinds and not words else None, "containsDate": "1" if "d" in kinds else None}
        said |= {"containsString": "0" if not words else None, "containsBlank": "1" if "m" in kinds else None, "containsMixedTypes": "1" if words and kinds & {"n", "d"} else None}
        if "n" in kinds:
            said |= {"containsNumber": "1", "containsInteger": "1" if all(n == int(n) for n in numbers) else None, "minValue": f"{min(numbers):.15g}", "maxValue": f"{max(numbers):.15g}"}
        if "d" in kinds:
            said |= {"minDate": day_of(min(numbers), starts_1904).isoformat(), "maxDate": day_of(max(numbers), starts_1904).isoformat()}
        for key, value in said.items():
            if value is not None:
                shared.set(key, value)
        shared.set("count", str(len(one.items)))

    @staticmethod
    def _write_group(element, number: int, one: Field, parents: dict[int, int], starts_1904: bool) -> None:
        if number in parents:
            element.set("par", str(parents[number]))
        if one.group is None:
            return
        element.set("base", str(number if one.base is None else one.base))
        group = one.group
        if group.by == "list":
            members = etree.SubElement(element, f"{MAIN}discretePr", count=str(len(group.members)))
            for member in group.members:
                etree.SubElement(members, f"{MAIN}x", v=str(member))
        else:
            setting = etree.SubElement(element, f"{MAIN}rangePr")
            if group.by != "range":
                setting.set("groupBy", group.by)
            for key, automatic in zip(("autoStart", "autoEnd"), group.automatic):
                if not automatic:
                    setting.set(key, "0")
            for key, value in (("start", group.start), ("end", group.end)):
                setting.set(key + ("Num" if group.by == "range" else "Date"), f"{value:.15g}" if group.by == "range" else day_of(value, starts_1904).isoformat())
            if group.step != 1:
                setting.set("groupInterval", f"{group.step:.15g}")
        listed = etree.SubElement(element, f"{MAIN}groupItems", count=str(len(group.captions)))
        for caption in group.captions:
            etree.SubElement(listed, f"{MAIN}s", v=_encoded(caption))

    def _write_table(self, old: _Old, cache: int, package: Package) -> etree._Element:
        table, was = old.new, old.root
        root = etree.Element(f"{MAIN}pivotTableDefinition", {"name": old.name, "cacheId": str(cache), "dataCaption": self._caption(old, "dataCaption") or "Values", **_settings(was, _OF_TABLE)}, nsmap={None: S})
        for key in ("grandTotalCaption", "errorCaption", "missingCaption", "rowHeaderCaption", "colHeaderCaption"):
            if (caption := self._caption(old, key)) is not None:
                root.set(key, caption)
        place = was.find(f"{MAIN}location")
        etree.SubElement(root, f"{MAIN}location", {"ref": f"{address(table.top, table.left)}:{address(table.bottom, table.right)}", **_settings(place, {"firstHeaderRow", "firstDataRow", "firstDataCol", "rowPageCount", "colPageCount"})})
        places = self._write_fields(root, old)
        for kind, fields, lines in (("row", table.row_fields, table.rows), ("col", table.column_fields, table.columns)):
            if fields:
                _list(root, f"{kind}Fields", "field", [{"x": str(f)} for f in fields])
            if _each(was, f"{kind}Items/i"):
                self._write_lines(etree.SubElement(root, f"{MAIN}{kind}Items", count=str(len(lines))), lines, places)
            if kind == "col" and table.pages:
                _list(root, "pageFields", "pageField", [{"fld": str(f), **({} if item is None else {"item": str(places[f][item])}), "hier": "-1"} for f, item in table.pages.items()])
        formats = _number_formats(package)
        _list(root, "dataFields", "dataField", [
            {"name": one.name, "fld": str(one.field), **({"subtotal": one.function} if one.function != "sum" else {}), **({"showDataAs": one.share} if one.share else {}), "baseField": "0", "baseItem": "0", **_format(element, formats)}
            for one, element in zip(table.data, _each(was, "dataFields/dataField"))
        ])
        look = was.find(f"{MAIN}pivotTableStyleInfo")
        if look is not None:
            name = look.get("name", "") if _BUILT_IN.fullmatch(look.get("name", "")) else getattr(self.texts, "table_styles", {}).get(look.get("name"))
            etree.SubElement(root, f"{MAIN}pivotTableStyleInfo", {**({"name": name} if name else {}), **_settings(look, _OF_STYLE)})
        return root

    def _write_fields(self, root, old: _Old) -> dict[int, dict[int, int]]:
        """Returns the place of each item in its field."""
        table, places = old.new, {}
        axes = {**dict.fromkeys(table.row_fields, "axisRow"), **dict.fromkeys(table.column_fields, "axisCol"), **dict.fromkeys(table.pages, "axisPage")}
        data = {one.field for one in table.data}
        fields = etree.SubElement(root, f"{MAIN}pivotFields", count=str(len(table.cache.fields)))
        formats = _number_formats(self.result.package)
        for number, was in enumerate(_each(old.root, "pivotFields/pivotField")):
            element = etree.SubElement(fields, f"{MAIN}pivotField", {**_settings(was, _OF_FIELD), **_format(was, formats)})
            if number in table.names:
                element.set("name", table.names[number])
            if number in data:
                element.set("dataField", "1")
            if number not in axes:
                continue
            element.set("axis", axes[number])
            if (caption := self._caption(old, "subtotalCaption", was)) is not None:
                element.set("subtotalCaption", caption)
            how, best = table.sorts.get(number, (None, 0))
            if how:
                element.set("sortType", how)
            places[number] = self._write_choices(etree.SubElement(element, f"{MAIN}items"), old, number, was)
            if best:
                element.append(_sort_by(best - 1))
            if any(e.get("fillDownLabels") in {"1", "true"} for e in was.iter(f"{{{X14}}}pivotField")):
                extension = etree.SubElement(etree.SubElement(element, f"{MAIN}extLst"), f"{MAIN}ext", uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}", nsmap={"x14": X14})
                etree.SubElement(extension, f"{{{X14}}}pivotField", fillDownLabels="1")
        return places

    @staticmethod
    def _write_choices(listed, old: _Old, number: int, was) -> dict[int, int]:
        """The items of a field. Those that nothing in the source has any more are left out. Returns the place of each."""
        table, places = old.new, {}
        items = _each(was, "items/item")
        olds = {old.place[number].get(int(item.get("x"))): item for item in items if item.get("t", "data") == "data"}
        for now in table.order[number]:
            places[now] = len(listed)
            new = etree.SubElement(listed, f"{MAIN}item", {**_settings(olds[now], _OF_ITEM), "x": str(now)})
            new.attrib.pop("h", None)
            if now in table.hidden.get(number, ()):
                new.set("h", "1")
            if (number, now) in table.captions:
                new.set("n", table.captions[number, now])
        for item in items:  # the subtotals stand after them
            if item.get("t", "data") != "data":
                etree.SubElement(listed, f"{MAIN}item", t=item.get("t"))
        listed.set("count", str(len(listed)))
        return places

    @staticmethod
    def _write_lines(listed, lines: list[Line], places: dict[int, dict[int, int]]) -> None:
        before: list[int] = []
        for line in lines:
            element = etree.SubElement(listed, f"{MAIN}i")
            if line.kind != "data":
                element.set("t", line.kind)
            now = [item if f == VALUES else places[f][item] for f, item in line.items]
            same = 0
            while same < min(len(before), len(now) - 1) and before[same] == now[same]:
                same += 1
            if same:
                element.set("r", str(same))
            if line.data:
                element.set("i", str(line.data))
            for place in now[same:] if line.kind not in {"grand", "blank"} else [0]:
                etree.SubElement(element, f"{MAIN}x", {"v": str(place)} if place else {})
            if line.kind not in {"grand", "blank"}:
                before = now

    # --- the end ----------------------------------------------------------------------------------------------------------

    def _drop_dead_questions(self, result: Workbook, values: Values) -> None:
        """GETPIVOTDATA looks for names. Where it would not find the same cell any more, the number stays and the formula goes."""
        dead = set()
        shared = _shared_formulas(result) if self.asked else {}
        for cell, asked in self.asked.items():
            element = result.parts[cell[0]].cells[cell[1:]].find(f"{MAIN}f")
            written = element.text or shared.get((cell[0], element.get("si")), "")
            try:
                found = [self._answer(call, At(*cell, result.book.sheets[cell[0]].formulas[cell[1:]].moved), values) for call in _calls(written)[1::2]]
                if any(old.new is None for old, _ in found) or found != asked.calls:
                    dead.add(asked.group)
            except _ERRORS:
                dead.add(asked.group)
        count = 0
        for cell, asked in self.asked.items():
            if asked.group in dead:
                element = result.parts[cell[0]].cells[cell[1:]]
                element.remove(element.find(f"{MAIN}f"))
                count += 1
        self.dead = count

    def _tell(self, tables: int) -> None:
        report = self.report
        names = [self.texts.sheet(part.name) for part in self.workbook.parts]
        for why, places in sorted(self.gone.items()):
            shown = ", ".join(f"{names[sheet]}!{address(r1, c1)}:{address(r2, c2)}" for sheet, r1, c1, r2, c2 in places[:8]) + (f" and {len(places) - 8} more places" if len(places) > 8 else "")
            report.add(report.to_review, f"Pivot tables that were taken out, because {why}: {shown}. Their cells are still there.")
        if tables:
            report.checked.append(f"{tables} pivot tables were built again from the cleaned cells, and what they show was worked out again")
            report.add(report.limits, "Pivot tables are refreshed when Excel opens the file. The cells show the same numbers before and after.")
        if self.unsorted:
            report.add(report.to_review, f"{self.unsorted} pivot tables do not sort by themselves any more. The new names and numbers would give another order, and formulas and charts beside them would read other lines.")
        if self.left:
            report.add(report.to_review, f"{len(self.left)} names of groups, like 21-30, stay in the cells of pivot tables that were taken out. Check that none says too much.")
        if self.filtered and tables:
            report.add(report.to_review, f"Filters with a limit or a word in them, in {self.filtered} pivot tables, are now a plain choice of the same items.")
        if self.amounts:
            report.add(report.to_review, f"{self.amounts} calculated fields of pivot tables have a typed number in their formula, and it stays.")
        if self.dead:
            report.add(report.to_review, f"{self.dead} formulas with GETPIVOTDATA became the number that they show.")


# --- small helpers ------------------------------------------------------------------------------------------------------------


def _as_item(value: object) -> object:
    return decoded(value) if isinstance(value, str) else value


def alike(a: object, b: object) -> bool:
    if is_number(a) and is_number(b):
        return abs(a - b) <= max(1e-6, 1e-9 * max(abs(a), abs(b)))
    return type(a) is type(b) and a == b


def _fixed(row: int, column: int) -> str:
    """$B$5 is the same cell in every copy of a formula."""
    return f"${column_letters(column)}${row}"


def _empty(cell) -> None:
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)


def _fresh(book: Book) -> Book:
    """The same cells. A book writes down once which cells are filled."""
    new = Book(book.sheets, None, list(book.tables.values()), book.starts_1904)
    new.names = book.names
    return new


def _is_called(name: str, head: object) -> bool:
    """A second column with the head "Sales" is called Sales2."""
    if head is None or isinstance(head, Error):
        return False
    a, b = (re.sub(r"\s+", " ", word).strip().casefold() for word in (name, text(head)))
    return a == b or bool(b and re.fullmatch(re.escape(b) + r"_?\d{1,4}", a))


def _day(value: str, starts_1904: bool) -> float:
    moment = datetime.datetime.fromisoformat(value.rstrip("Z"))
    gone = moment - (datetime.datetime(1904, 1, 1) if starts_1904 else datetime.datetime(1899, 12, 30))
    return gone.days + gone.seconds / 86_400


def _item(element, starts_1904: bool) -> object:
    kind, value = local(element), element.get("v")
    if kind == "m":
        return None
    if value is None or kind not in {"s", "n", "d", "b", "e"}:
        raise NotKnown(KIND)
    if kind == "s":
        return decoded(value)
    return finite(value) if kind == "n" else _day(value, starts_1904) if kind == "d" else Error(value) if kind == "e" else value in {"1", "true"}


def _encoded(value: str) -> str:
    """Excel writes signs that XML cannot keep in an attribute as _x000a_."""
    return re.sub(r"[\x00-\x1f]", lambda m: f"_x{ord(m[0]):04x}_", re.sub(r"_(?=x[0-9A-Fa-f]{4}_)", "_x005f_", value))


def _calls(text: str) -> list[str]:
    """A formula cut at each GETPIVOTDATA(...). Those stand at the odd places."""
    out, depth, inside = [""], 0, 0
    for piece in pieces(text):
        if piece.function == "GETPIVOTDATA":
            if inside:
                raise NotKnown(KIND)
            out.append("")
            inside = depth + 1
        out[-1] += piece.text
        if piece.kind == "function" or piece.text == "(":
            depth += 1
        elif piece.text == ")":
            if inside and depth == inside:
                out.append("")
                inside = 0
            depth -= 1
    if inside:
        raise NotKnown(KIND)
    return out


def _shared_formulas(workbook: Workbook) -> dict[tuple[int, str | None], str]:
    """A formula that several cells share is written down in the first of them only."""
    found = {}
    for number, part in enumerate(workbook.parts):
        for formula in workbook.package.xml[part.part].iter(f"{MAIN}f"):
            if formula.get("t") == "shared" and formula.text:
                found[number, formula.get("si")] = formula.text
    return found


def _names_an_item(call: str) -> bool:
    """GETPIVOTDATA("Sales",A3,"Client","Quill"), and not one that takes the customer from a cell."""
    return not all(isinstance(item, Place) for item in read(call).args[3::2])


def _has_typed_number(one: Field) -> bool:
    """Sales-4825, but also Sales-99*50 and Sales*.0725. The names of fields stand between quotes."""
    without_names = re.sub(r"'(?:[^']|'')*'", " ", one.formula or "")
    return any(float(number) not in _SAY_NOTHING for number in re.findall(r"(?<![\w.])(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", without_names))


def _years(start: float, end: float, automatic: bool, starts_1904: bool) -> list[str]:
    """An end that comes from the source is the day after its last one."""
    return [str(year) for year in range(day_of(start, starts_1904).year, day_of(end - automatic, starts_1904).year + 1)]


def _parents(fields: list[Field]) -> dict[int, int]:
    """For each field with groups above it, the largest ones. For dates, those are the years."""
    made: dict[int, list[int]] = defaultdict(list)
    for i, one in enumerate(fields):
        if one.base is not None and one.group:
            made[one.base].append(i)
    out = {base: groups[-1] for base, groups in made.items()}
    for i, one in enumerate(fields):
        if one.parent != i and one.parent in made.get(i if one.base is None else one.base, ()):
            out[i] = one.parent
    return out


def _sorted_by(element, count: int) -> int | bool | None:
    """0 when the items stand in the order of their names, 1 and more for the data field that they are sorted by, False for anything else."""
    scope = element.find(f"{MAIN}autoSortScope")
    if scope is None:
        return 0
    references = [e for e in scope.iter(f"{MAIN}reference")]
    places = [e for e in scope.iter(f"{MAIN}x")]
    if len(references) != 1 or references[0].get("field") != "4294967294" or len(places) != 1:
        return False
    number = int(places[0].get("v", "0"))
    return number + 1 if 0 <= number < count else False


def _sort_by(number: int) -> etree._Element:
    return etree.fromstring(
        f'<autoSortScope xmlns="{S}"><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="{number}"/></reference></references></pivotArea></autoSortScope>'
    )


def _number_formats(package: Package) -> set[str]:
    return {e.get("numFmtId") for name, root in package.xml.items() if package.role(name) == "styles" for e in root.iter(f"{MAIN}numFmt")}


def _format(element, known: set[str]) -> dict[str, str]:
    number = element.get("numFmtId", "")
    return {"numFmtId": number} if re.fullmatch(r"\d{1,5}", number) and (int(number) < 164 or number in known) else {}


def _list(root, name: str, kind: str, items: list[dict[str, str]]) -> None:
    listed = etree.SubElement(root, f"{MAIN}{name}", count=str(len(items)))
    for item in items:
        etree.SubElement(listed, f"{MAIN}{kind}", item)


def _add(package: Package, name: str, root: etree._Element, kind: str) -> str:
    package.raw[name], package.xml[name] = b"", root
    types = package.xml["[Content_Types].xml"]
    etree.SubElement(types, f"{{{TYPES}}}Override", PartName=f"/{name}", ContentType=f"{_TYPE}{kind}+xml")
    return name


def _link(package: Package, owner: str, target: str, kind: str) -> str:
    name = package.rels_name(owner)
    if name not in package.xml:
        package.raw[name] = b""
        package.xml[name] = etree.Element("{http://schemas.openxmlformats.org/package/2006/relationships}Relationships", nsmap={None: "http://schemas.openxmlformats.org/package/2006/relationships"})
    root = package.xml[name]
    taken = {rel.get("Id") for rel in root}
    number = next(i for i in range(1, len(taken) + 2) if f"rId{i}" not in taken)
    etree.SubElement(root, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship", Id=f"rId{number}", Type=_LINK + kind, Target=f"/{target}")
    return f"rId{number}"


_BEFORE_CACHES = set("workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews".split())


def _list_in_workbook(package: Package, main: str, number: int, link: str) -> None:
    root = package.xml[main]
    listed = root.find(f"{MAIN}pivotCaches")
    if listed is None:
        listed = etree.Element(f"{MAIN}pivotCaches")
        [e for e in root if local(e) in _BEFORE_CACHES][-1].addnext(listed)
    etree.SubElement(listed, f"{MAIN}pivotCache", {"cacheId": str(number), f"{{{R}}}id": link})


# --- the last look ---------------------------------------------------------------------------------------------------------------

_KNOWN = {
    "pivotCacheDefinition": "saveData refreshOnLoad createdVersion refreshedVersion minRefreshableVersion", "cacheSource": "type", "worksheetSource": "ref name sheet", "cacheFields": "count",
    "cacheField": "name numFmtId databaseField formula", "fieldGroup": "par base", "discretePr": "count", "x": "v", "rangePr": "groupBy autoStart autoEnd startNum endNum startDate endDate groupInterval", "groupItems": "count",
    "sharedItems": "containsSemiMixedTypes containsNonDate containsDate containsString containsBlank containsMixedTypes containsNumber containsInteger minValue maxValue minDate maxDate count",
    "s": "v", "n": "v", "d": "v", "b": "v", "e": "v", "m": "", "pivotTableDefinition": "name cacheId dataCaption grandTotalCaption errorCaption missingCaption rowHeaderCaption colHeaderCaption " + " ".join(_OF_TABLE),
    "location": "ref firstHeaderRow firstDataRow firstDataCol rowPageCount colPageCount", "pivotFields": "count", "pivotField": "name dataField axis subtotalCaption sortType numFmtId fillDownLabels " + " ".join(_OF_FIELD),
    "items": "count", "item": "t x n " + " ".join(_OF_ITEM), "rowFields": "count", "colFields": "count", "field": "x", "rowItems": "count", "colItems": "count", "i": "t r i", "pageFields": "count", "pageField": "fld item hier",
    "dataFields": "count", "dataField": "name fld subtotal showDataAs baseField baseItem numFmtId", "pivotTableStyleInfo": "name " + " ".join(_OF_STYLE), "extLst": "", "ext": "uri",
    "autoSortScope": "", "pivotArea": "dataOnly outline fieldPosition", "references": "count", "reference": "field count selected",
}
_WORDS = {"name", "sheet", "formula", "n", "subtotalCaption", "dataCaption", "grandTotalCaption", "errorCaption", "missingCaption", "rowHeaderCaption", "colHeaderCaption"}


def _parts(package: Package, kind: str) -> Iterator[tuple[str, etree._Element]]:
    return ((name, root) for name, root in package.xml.items() if package.role(name) == kind)


def readable(package: Package) -> Iterator[tuple[str, str]]:
    """Every word in the pivot tables of a file."""
    for kind in ("pivotCacheDefinition", "pivotTable"):
        for name, root in _parts(package, kind):
            words = [value for e in root.iter() for key, value in e.attrib.items() if key in _WORDS or (local(e) == "s" and key == "v")]
            yield name, "\n\ufffc\n".join(words)


def check(package: Package) -> None:
    """Nothing that this program did not write, and no value that the source does not have."""
    found = [*_parts(package, "pivotCacheDefinition"), *_parts(package, "pivotTable")]
    if not found:
        return
    workbook = Reader(package).read()
    values = Values(workbook.book, FUNCTIONS, changed=workbook.saved)
    for _, root in found:
        for element in root.iter():
            if set(element.attrib) - set(_KNOWN.get(local(element), "").split()) or (element.text or "").strip() or local(element) not in _KNOWN:
                raise AnonymizitError("a pivot table of the result holds something that was not meant. Nothing was written.")
    for _, root in _parts(package, "pivotCacheDefinition"):
        area = Pivots._area(root.find(f"{MAIN}cacheSource/{MAIN}worksheetSource"), workbook, values)
        fields, columns = _each(root, "cacheFields/cacheField"), iter(range(area.column1, area.column2 + 1))
        column_of = [None if one.get("databaseField") == "0" else next(columns) for one in fields]

        @functools.cache
        def there(number: int, area: Area = area, column_of: list = column_of) -> list:
            """The values of a field in the source."""
            column = column_of[number]
            return [_as_item(values.cell(cell)) for cell in workbook.book.cells(Area(area.sheet, area.row1 + 1, column, area.row2, column))]

        if any(_remembers(one, fields, there, number, workbook.book.starts_1904) for number, one in enumerate(fields)):
            raise AnonymizitError("a pivot table of the result remembers something that is not in its source. Nothing was written.")


def _remembers(one, fields: list, there: Callable[[int], list], number: int, starts_1904: bool) -> bool:
    """Whether a field holds an item, a limit or a group that no line of the source has."""
    shared, group = one.find(f"{MAIN}sharedItems"), one.find(f"{MAIN}fieldGroup")
    if shared is not None and len(shared):
        dates = any(local(e) == "d" for e in shared)
        known = {key_of(value, dates) for value in there(number)} | {key_of(None, dates)}
        items = [_item(e, starts_1904) for e in shared]
        ends = [finite(shared.get(key)) for key in ("minValue", "maxValue") if shared.get(key)]
        if {key_of(item, dates) for item in [*items, *([] if dates else ends)]} - known:
            return True
    if group is None or group.find(f"{MAIN}groupItems") is None:
        return False
    base = _whole(group, "base", len(fields))
    captions = [e.get("v", "") for e in _each(group, "groupItems/s")]
    ranges = group.find(f"{MAIN}rangePr")
    if ranges is None:  # each group has a member, and each member is in the source, as seen above
        members = [_whole(e, "v", len(captions)) for e in _each(group, "discretePr/x")]
        return set(members) != set(range(len(captions))) or len(members) != len(fields[base].find(f"{MAIN}sharedItems"))
    return _remembers_a_range(ranges, captions, [value for value in there(base) if is_number(value)], starts_1904)


def _remembers_a_range(ranges, captions: list[str], numbers: list[float], starts_1904: bool) -> bool:
    """The first and the last number or day, and the years between them, where they come from the source."""
    automatic = _on(ranges, "autoStart", True), _on(ranges, "autoEnd", True)
    if not numbers:
        return True
    if ranges.get("startNum") is not None:
        ends = finite(ranges.get("startNum")), finite(ranges.get("endNum"))
        real = min(numbers), max(numbers)
    else:
        ends = _day(ranges.get("startDate"), starts_1904), _day(ranges.get("endDate"), starts_1904)
        real = float(int(min(numbers))), float(int(max(numbers)) + 1)
    if any(usual and abs(a - b) > 1e-9 * max(1, abs(b)) for usual, a, b in zip(automatic, ends, real)):
        return True
    return ranges.get("groupBy") == "years" and captions[1:-1] != _years(*ends, automatic[1], starts_1904)
