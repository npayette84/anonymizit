"""Makes workbooks with pivot tables the way Excel writes them, because no library here can. It works out what a table shows
with its own few lines, so a mistake in anonymizit's arithmetic does not hide itself. All data is invented."""

from __future__ import annotations

import datetime
import re
import zipfile
from dataclasses import dataclass, field
from html import escape
from pathlib import Path
from statistics import mean, stdev

import xlsxwriter

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml"
WORK_OUT = {
    "sum": sum, "count": len, "average": mean, "max": max, "min": min, "countNums": len, "stdDev": stdev,
    "product": lambda values: values[0] * (WORK_OUT["product"](values[1:]) if len(values) > 1 else 1),
}
CAPTION = {"sum": "Sum", "count": "Count", "average": "Average", "max": "Max", "min": "Min", "product": "Product", "countNums": "Count", "stdDev": "StdDev"}
LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"


class Wrong(str):
    """A cell with an error in it, like #N/A."""


@dataclass
class Made:
    """A field that Excel makes out of another one: groups of its values, or a formula over the sums of some fields."""

    base: str  # the same field for a range of numbers
    captions: list[str] = field(default_factory=list)
    of: object = None  # which caption a value has, or what the formula gives for some records
    inside: str = ""  # the xml that says how
    formula: str = ""


@dataclass
class Pivot:
    rows: list[str]
    data: list[tuple]  # field, function, and a name if it has one
    columns: list[str] = field(default_factory=list)
    pages: dict[str, object] = field(default_factory=dict)  # field, and the chosen item or None
    hidden: dict[str, list] = field(default_factory=dict)
    layout: str = "compact"  # or outline or tabular
    at: tuple[int, int] = (3, 0)  # row and column, counted from 0
    names: dict[str, str] = field(default_factory=dict)  # other captions of fields
    old: dict[str, list] = field(default_factory=dict)  # items that the source has no more, and Excel still remembers
    share: str = ""
    attributes: str = ""
    source: str = ""  # instead of the range
    made: dict[str, Made] = field(default_factory=dict)
    days: list[str] = field(default_factory=list)  # fields with dates in them
    order: dict[str, list] = field(default_factory=dict)  # of the items, where it is not that of the alphabet
    grand: bool = True  # with a line for all of them
    listed: list[str] = field(default_factory=list)  # fields that another table with the same cache shows
    over: Pivot | None = None  # the pivot table whose cells are the source of this one


def _place(row: int, column: int) -> str:
    return f"{LETTERS[column]}{row + 1}"


def day(number: float) -> str:
    return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=number)).isoformat()


def _said(key: str, value: object) -> str:
    """An attribute, or nothing where the format has a usual value."""
    return f' {key}="{int(value) if isinstance(value, bool) else value}"' if value else ""


def _order(value: object) -> tuple:
    """Numbers, texts, FALSE and TRUE, errors, empty cells."""
    kind = 4 if value is None else 3 if isinstance(value, Wrong) else 1 if isinstance(value, str) else 2 if isinstance(value, bool) else 0
    return kind, value.casefold() if isinstance(value, str) else value or 0


def _said_item(value: object) -> str:
    """An item in the list of a field."""
    if value is None:
        return "<m/>"
    if isinstance(value, bool):
        return f'<b v="{int(value)}"/>'
    if isinstance(value, str):
        return f'<{"e" if isinstance(value, Wrong) else "s"} v="{escape(value).replace(chr(10), "_x000a_")}"/>'
    return f'<n v="{value}"/>'


class Shown:
    """The cells and the parts of one pivot table."""

    def __init__(self, pivot: Pivot, table: list[list], sheet: str) -> None:
        self.pivot, self.heads, self.sheet, self.height = pivot, table[0], sheet, len(table)
        self.records = [dict(zip(self.heads, row)) for row in table[1:]]
        for f in self.heads:  # Excel makes one item of Quill and QUILL, and calls it like the first of them
            first: dict[str, str] = {}
            for one in self.records:
                one[f] = first.setdefault(one[f].casefold(), one[f]) if isinstance(one[f], str) else one[f]
        self.columns = list(self.heads)
        self.values = {f: list(dict.fromkeys(r[f] for r in self.records)) for f in self.heads}
        self.heads = self.heads + [f for f in pivot.made if f not in self.heads]
        for name, made in pivot.made.items():
            for r, value in [(r, r[made.base]) for r in self.records] if made.captions else ():
                r[name] = made.of(value)
        axes = [*pivot.rows, *pivot.columns, *pivot.pages]
        self.shared = {f: pivot.made[f].captions if f in pivot.made else list(dict.fromkeys([r[f] for r in self.records])) + pivot.old.get(f, []) for f in [*axes, *pivot.listed]}
        self.items = {f: pivot.order.get(f) or (self.shared[f] if f in pivot.made else sorted(self.shared[f], key=_order)) for f in axes}
        self.visible = [r for r in self.records if all(r[f] not in items for f, items in pivot.hidden.items()) and all(item is None or r[f] == item for f, item in pivot.pages.items())]
        self.data = [(f, function, *(name or [f"{CAPTION[function]} of {f}"])) for f, function, *name in pivot.data]
        self.cells: dict[tuple[int, int], object] = {}
        self.row_lines = self.lines(pivot.rows, pivot.layout != "tabular", 1)
        self.column_lines = self.lines(pivot.columns, False, len(self.data))
        self.draw()

    def lines(self, fields: list[str], open_: bool, wide: int) -> list[tuple[str, tuple, int]]:
        """Each line as its kind, its items and its data field."""
        found = []

        def walk(prefix: tuple) -> None:
            depth = len(prefix)
            for item in self.items[fields[depth]]:
                key = (*prefix, item)
                if not any(all(r[f] == i for f, i in zip(fields, key)) for r in self.visible):
                    continue
                if depth + 1 == len(fields):
                    found.extend(("data", key, d) for d in range(wide))
                    continue
                if open_:
                    found.append(("data", key, 0))
                walk(key)
                if not open_:
                    found.extend(("default", key, d) for d in range(wide))

        if fields:
            walk(())
            found += [("grand", (), d) for d in range(wide)] if self.pivot.grand else []
        else:
            found += [("data", (), d) for d in range(wide)]
        return found

    def draw(self) -> None:
        p, many = self.pivot, len(self.data) > 1
        self.head = 1 if not p.columns else 1 + len(p.columns) + many
        self.width = 0 if not p.rows else 1 if p.layout == "compact" else len(p.rows)
        top, left = p.at
        for i, (f, item) in enumerate(p.pages.items()):
            row = top - 1 - len(p.pages) + i
            self.cells[row, left], self.cells[row, left + 1] = p.names.get(f, f), item if item is not None else "(Multiple Items)" if p.hidden.get(f) else "(All)"
        if p.rows:
            for i, name in enumerate(["Row Labels"] if p.layout == "compact" else [p.names.get(f, f) for f in p.rows]):
                self.cells[top + self.head - 1, left + i] = name
        if p.columns:
            self.cells[top, left] = "" if many else self.data[0][2]
            self.cells[top, left + self.width] = "Column Labels" if p.layout == "compact" else p.names.get(p.columns[0], p.columns[0])
        before: tuple = ()
        for j, (kind, key, d) in enumerate(self.column_lines):
            column = left + self.width + j
            if not p.columns:
                self.cells[top, column] = self.data[d][2]
                continue
            if kind == "grand":
                self.cells[top + 1, column] = f"Total {self.data[d][2]}" if many else "Grand Total"
            elif kind == "default":
                self.cells[top + len(key), column] = f"{key[-1]} {self.data[d][2] if many else 'Total'}"
            else:
                for depth, item in enumerate(key):
                    if key[: depth + 1] != before[: depth + 1]:
                        self.cells[top + 1 + depth, column] = "(blank)" if item is None else item
                if many:
                    self.cells[top + 1 + len(key), column] = self.data[d][2]
            before = key
        before = ()
        for i, (kind, key, _) in enumerate(self.row_lines):
            row = top + self.head + i
            if kind == "grand":
                self.cells[row, left] = "Grand Total"
            elif kind == "default":
                self.cells[row, left + len(key) - 1] = f"{key[-1]} Total"
            else:
                for depth, item in enumerate(key):
                    if key[: depth + 1] != before[: depth + 1]:
                        self.cells[row, left + (0 if p.layout == "compact" else depth)] = "(blank)" if item is None else item
            before = key
            for j, (_, other, d) in enumerate(self.column_lines):
                value = self.value(key, other, d)
                if value is not None:
                    self.cells[row, left + self.width + j] = value
        self.area = f"{_place(top, left)}:{_place(top + self.head + len(self.row_lines) - 1, left + self.width + len(self.column_lines) - 1)}"

    def value(self, row: tuple, column: tuple, d: int) -> object:
        f, function, _ = self.data[d]

        def some(row: tuple, column: tuple) -> object:
            records = [r for r in self.visible if all(r[g] == i for g, i in [*zip(self.pivot.rows, row), *zip(self.pivot.columns, column)])]
            if f in self.pivot.made:
                return self.pivot.made[f].of(records) if records else None
            values = [r[f] for r in records if r[f] is not None]
            return WORK_OUT[function](values) if values else None

        part = some(row, column)
        if part is None or not self.pivot.share:
            return part
        return part / some(row if self.pivot.share == "percentOfRow" else (), column if self.pivot.share == "percentOfCol" else ())

    # --- the parts ---------------------------------------------------------------------------------------------

    def _items(self, f: str) -> str:
        values = self.values[f] if f in self.pivot.made else self.shared[f]
        numbers = [v for v in values if isinstance(v, int | float) and not isinstance(v, bool)]
        out = "".join(map(_said_item, values))
        said = f' containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="{min(numbers)}" maxValue="{max(numbers)}"' if len(numbers) == len(values) else ""
        return f'<sharedItems{said} count="{len(values)}">{out}</sharedItems>'

    def _listed(self, f: str) -> str:
        """The dates below groups of dates."""
        values = [v for v in self.values[f] if v is not None]
        if isinstance(values[0], str):
            return f'<sharedItems count="{len(values)}">' + "".join(f'<s v="{escape(v)}"/>' for v in values) + "</sharedItems>"
        days = [day(v) for v in values]
        return f'<sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="{min(days)}" maxDate="{max(days)}" count="{len(days)}">' + "".join(f'<d v="{d}"/>' for d in days) + "</sharedItems>"

    def cache(self) -> str:
        fields = ""
        bases = {made.base: f for f, made in self.pivot.made.items() if made.captions}
        for f in self.heads:
            made = self.pivot.made.get(f)
            if made and made.formula:
                fields += f'<cacheField name="{escape(f)}" numFmtId="0" formula="{escape(made.formula)}" databaseField="0"/>'
                continue
            group = _said("par", self.heads.index(bases[f])) if f in bases and bases[f] != f else ""
            if made:
                captions = "".join(f'<s v="{escape(caption)}"/>' for caption in made.captions)
                group = f'<fieldGroup{group} base="{self.heads.index(made.base)}">{made.inside}<groupItems count="{len(made.captions)}">{captions}</groupItems></fieldGroup>'
            elif group:
                group = f'<fieldGroup{group} base="{self.heads.index(f)}"/>'
            if made and made.base != f:
                fields += f'<cacheField name="{escape(f)}" numFmtId="0" databaseField="0">{group}</cacheField>'
                continue
            if f in bases:
                fields += f'<cacheField name="{escape(f)}" numFmtId="0">{self._items(f) if f in self.shared or bases[f] == f else self._listed(f)}{group}</cacheField>'
                continue
            if f in self.shared:
                inside = self._listed(f) if f in self.pivot.days else self._items(f)
            else:
                values = [r[f] for r in self.records if isinstance(r[f], int | float)]
                inside = f'<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="{min(values)}" maxValue="{max(values)}"/>' if values else "<sharedItems/>"
            fields += f'<cacheField name="{escape(f)}" numFmtId="0">{inside}</cacheField>'
        source = self.pivot.source or f'ref="A1:{_place(self.height - 1, len(self.columns) - 1)}" sheet="{escape(self.sheet)}"'
        return (
            f'<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{OFFICE}" r:id="rId1" refreshedBy="Odile Vasseur" refreshedDate="45678.5" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(self.records)}">'
            f'<cacheSource type="worksheet"><worksheetSource {source}/></cacheSource><cacheFields count="{len(self.heads)}">{fields}</cacheFields></pivotCacheDefinition>'
        )

    def stored(self) -> str:
        rows = "".join("<r>" + "".join(f'<x v="{self.shared[f].index(r[f])}"/>' if f in self.shared else "<m/>" if r[f] is None else f'<n v="{r[f]}"/>' if isinstance(r[f], int | float) else f'<s v="{escape(r[f])}"/>' for f in self.columns) + "</r>" for r in self.records)
        return f'<pivotCacheRecords xmlns="{MAIN}" count="{len(self.records)}">{rows}</pivotCacheRecords>'

    def definition(self, number: int) -> str:
        p, many = self.pivot, len(self.data) > 1
        loose = {"compact": "", "outline": ' compact="0"', "tabular": ' compact="0" outline="0"'}[p.layout]
        fields = ""
        for f in self.heads:
            axis = "axisRow" if f in p.rows else "axisCol" if f in p.columns else "axisPage" if f in p.pages else ""
            named = _said("name", escape(p.names.get(f, "")))
            if not axis:  # not even an item of a field that only another table shows
                fields += f'<pivotField{_said("dataField", any(d[0] == f for d in self.data))}{named}{loose} showAll="0"/>'
                continue
            items = "".join(f'<item{_said("h", v in p.hidden.get(f, []))}{_said("m", v in p.old.get(f, []))} x="{self.shared[f].index(v)}"/>' for v in self.items[f])
            fields += f'<pivotField axis="{axis}"{named}{loose} showAll="0"><items count="{len(self.items[f]) + 1}">{items}<item t="default"/></items></pivotField>'

        def numbers(names: list[str]) -> str:
            return "".join(f'<field x="{self.heads.index(f)}"/>' for f in names)

        def lines(found: list, names: list[str], wide: bool) -> str:
            out, before = "", ()
            for kind, key, d in found:
                now = tuple(self.items[f].index(i) for f, i in zip(names, key)) + ((d,) if wide and kind == "data" else ())
                same = 0
                while kind != "grand" and same < min(len(before), len(now) - 1) and before[same] == now[same]:
                    same += 1
                shown = "".join(f"<x{_said('v', n)}/>" for n in (now[same:] if kind != "grand" else (0,)))
                out += f"<i{_said('t', kind if kind != 'data' else '')}{_said('r', same)}{_said('i', d)}>{shown}</i>"
                before = now if kind != "grand" else ()
            return out

        columns = numbers(p.columns) + ('<field x="-2"/>' if many else "")
        pages = "".join(f'<pageField fld="{self.heads.index(f)}"{"" if item is None else _said("item", str(self.items[f].index(item)))} hier="-1"/>' for f, item in p.pages.items())
        data = "".join(
            f'<dataField name="{escape(name)}" fld="{self.heads.index(f)}"{_said("subtotal", function if function != "sum" else "")}{_said("showDataAs", p.share)} baseField="0" baseItem="0"/>' for f, function, name in self.data
        )
        count = f' rowPageCount="{len(p.pages)}" colPageCount="1"' if p.pages else ""
        compact = "" if p.layout == "compact" else ' compact="0" compactData="0"'
        return (
            f'<pivotTableDefinition xmlns="{MAIN}" name="PivotTable of Odile {number}" cacheId="{number}" applyNumberFormats="0" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0"'
            f'{compact} outline="1" outlineData="1" multipleFieldFilters="0"{p.attributes}>'
            f'<location ref="{self.area}" firstHeaderRow="{0 if many and not p.columns else 1}" firstDataRow="{self.head}" firstDataCol="{self.width}"{count}/><pivotFields count="{len(self.heads)}">{fields}</pivotFields>'
            + (f'<rowFields count="{len(p.rows)}">{numbers(p.rows)}</rowFields>' if p.rows else "") + f'<rowItems count="{len(self.row_lines)}">{lines(self.row_lines, p.rows, False)}</rowItems>'
            + (f'<colFields count="{len(p.columns) + many}">{columns}</colFields>' if columns else "") + f'<colItems count="{len(self.column_lines)}">{lines(self.column_lines, p.columns, many)}</colItems>'
            + (f'<pageFields count="{len(p.pages)}">{pages}</pageFields>' if pages else "") + f'<dataFields count="{len(self.data)}">{data}</dataFields>'
            '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>'
        )


def add_part(held: dict, name: str, data: str, kind: str, owner: str, link: str) -> str:
    """Returns the id of the link."""
    held[name] = data.encode()
    held["[Content_Types].xml"] = held["[Content_Types].xml"].replace(b"</Types>", f'<Override PartName="/{name}" ContentType="{kind}"/></Types>'.encode())
    folder, base = owner.rsplit("/", 1)
    rels = f"{folder}/_rels/{base}.rels"
    empty = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    known = held.get(rels, empty)
    number = f"rId{known.count(b'<Relationship ') + 1}"
    address = link if ":" in link else f"{OFFICE}/{link}"
    held[rels] = known.replace(b"</Relationships>", f'<Relationship Id="{number}" Type="{address}" Target="/{name}"/></Relationships>'.encode())
    return number


def parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def pack(path: Path, held: dict[str, bytes]) -> Path:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in held.items():
            z.writestr(name, data)
    return path


def _put(sheet, row: int, column: int, value: object, look=None) -> None:
    if isinstance(value, Wrong):
        sheet.write_formula(row, column, "=NA()", look, value)  # only the error is left of it, see make
    elif isinstance(value, tuple):
        sheet.write_formula(row, column, value[0], look, value[1])
    elif isinstance(value, bool):
        sheet.write_boolean(row, column, value, look)
    else:
        sheet.write(row, column, value, look)


def _grid(one: Shown) -> list[list]:
    """The cells of a pivot table as the source of another one."""
    (top, left), (bottom, right) = min(one.cells), max(one.cells)
    return [[one.cells.get((r, c)) for c in range(left, right + 1)] for r in range(top, bottom + 1)]


def make(path: Path, table: list[list], *pivots: Pivot, beside: dict[str, object] | None = None, more=None, change=None, sheet: str = "Data", looks: dict[int, str] | None = None) -> Path:
    """The table on one sheet and the pivot tables on the next one. beside holds other cells of that one. A formula comes as (text, result). looks holds the number format of a column."""
    book = xlsxwriter.Workbook(path, {"in_memory": True})
    book.set_properties({"created": datetime.datetime(2025, 1, 2)})  # the same file, so the same shifts, every time
    data, front = book.add_worksheet(sheet), book.add_worksheet("Report")
    formats = {c: book.add_format({"num_format": look}) for c, look in (looks or {}).items()}
    for r, row in enumerate(table):
        for c, value in enumerate(row):
            if value is not None:
                _put(data, r, c, value, formats.get(c) if r or isinstance(value, tuple) else None)
    table = [[value[1] if isinstance(value, tuple) else value for value in row] for row in table]
    shown = [Shown(pivot, _grid(Shown(pivot.over, table, sheet)) if pivot.over else table, sheet) for pivot in pivots]
    for one in shown:
        for (r, c), value in one.cells.items():
            _put(front, r, c, value)
    for place, value in (beside or {}).items():
        front.write_formula(place, value[0], None, value[1]) if isinstance(value, tuple) else front.write(place, value)
    if more:
        more(book, data, front)
    book.close()
    held = {name: data.replace(b"<f>NA()</f>", b"") for name, data in parts(path).items()}
    caches = ""
    for n, one in enumerate(shown, 1):
        cache, link = f"xl/pivotCache/pivotCacheDefinition{n}.xml", None
        link = add_part(held, cache, one.cache(), f"{TYPE}.pivotCacheDefinition+xml", "xl/workbook.xml", "pivotCacheDefinition")
        caches += f'<pivotCache cacheId="{n}" r:id="{link}"/>'
        add_part(held, f"xl/pivotCache/pivotCacheRecords{n}.xml", one.stored(), f"{TYPE}.pivotCacheRecords+xml", cache, "pivotCacheRecords")
        name = f"xl/pivotTables/pivotTable{n}.xml"
        add_part(held, name, one.definition(n), f"{TYPE}.pivotTable+xml", "xl/worksheets/sheet2.xml", "pivotTable")
        add_part(held, f"xl/pivotCache/pivotCacheDefinition{n}.xml", one.cache(), f"{TYPE}.pivotCacheDefinition+xml", name, "pivotCacheDefinition")
    held["[Content_Types].xml"] = re.sub(rb"(<Override [^>]*/>)(?=.*?\1)", b"", held["[Content_Types].xml"])
    held["xl/workbook.xml"] = held["xl/workbook.xml"].replace(b"</workbook>", f"<pivotCaches>{caches}</pivotCaches></workbook>".encode())
    if change:
        change(held)
    return pack(path, held)


# --- reading a result back ---------------------------------------------------------------------------------------------


def table_of(path: Path, sheet: int = 0) -> list[list]:
    """The source as it reads now."""
    import openpyxl
    from openpyxl.utils.datetime import to_excel

    rows = [[to_excel(cell.value) if isinstance(cell.value, datetime.datetime) else cell.value for cell in row] for row in openpyxl.load_workbook(path, data_only=True).worksheets[sheet].iter_rows()]
    return [[int(v) if isinstance(v, float) and v == int(v) else v for v in row] for row in rows]


def expected(before: list[list], after: list[list], pivot: Pivot, sheet: str = "Data") -> dict[tuple[int, int], object]:
    """What the pivot table has to show over the cleaned source: every number worked out anew, every item in its old place."""
    old = Shown(pivot, before, sheet)
    new_of = {f: {a[c]: b[c] for a, b in zip(before[1:], after[1:])} for c, f in enumerate(before[0])}
    new_of |= {f: {caption: caption for caption in made.captions} for f, made in pivot.made.items()}
    heads = {**{f: f for f in pivot.made}, **dict(zip(before[0], after[0]))}

    def names(fields: list[str]) -> list[str]:
        return [heads[f] for f in fields]

    items = {f: [new_of[f][i] for i in old.items[f] if i in new_of[f]] for f in old.items}
    new = Pivot(
        names(pivot.rows), [(heads[f], *rest) for f, *rest in pivot.data], names(pivot.columns), {heads[f]: None if i is None else new_of[f][i] for f, i in pivot.pages.items()},
        {heads[f]: [new_of[f][i] for i in hidden if i in new_of[f]] for f, hidden in pivot.hidden.items()}, pivot.layout, pivot.at, pivot.names, share=pivot.share, order={heads[f]: found for f, found in items.items()}, made={heads[f]: made if made.formula else Made(heads[made.base], made.captions, made.of) for f, made in pivot.made.items()},
    )
    return Shown(new, after, sheet).cells


def wrong_cells(path: Path, before: list[list], pivot: Pivot, sheet: int = 1) -> list[str]:
    import openpyxl

    shown = openpyxl.load_workbook(path, data_only=True).worksheets[sheet]
    out = []
    for (r, c), value in expected(before, table_of(path), pivot).items():
        now = shown.cell(r + 1, c + 1).value
        same = abs(now - value) <= max(1e-6, 1e-9 * abs(value)) if isinstance(now, int | float) and isinstance(value, int | float) else (now or "") == value
        if not same:
            out.append(f"{_place(r, c)} shows {now!r} and not {value!r}")
    return out
