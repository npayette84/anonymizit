"""Excel. Names go as in any other file. The numbers move, and the gaps between them and the formulas stay."""

from __future__ import annotations

import hashlib
import re
from collections import Counter
from collections.abc import Iterator
from decimal import Decimal
from pathlib import Path

from lxml import etree

from ..errors import AnonymizitError
from ..finders import Finder
from ..finders.patterns import contact_left
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings
from ..sheets.book import Cell, Problem, Unknown, Values
from ..sheets.formula import Call, Error, NotReadable, Sum, Value, address, pieces, read
from ..sheets.functions import FUNCTIONS
from ..sheets.plan import RESULT, Gap, Plan, Planner, is_code, is_number, tree_nodes
from ..sheets.words import name_head
from ..spelling import in_words
from . import office
from . import office_hidden as hidden
from .ooxml import Package, local, open_clean
from .sheet_charts import write_charts
from .sheet_hidden import clean_structure
from .sheet_read import MAIN, Reader, Workbook, is_sheet_part
from .sheet_text import Texts, formula_places, write_formulas, write_texts

_SHOWN = 8  # places that the report names before it only counts


# --- numbers that name something -------------------------------------------------------------------------


def _codes(workbook: Workbook, texts: Texts) -> dict[Cell, float]:
    """Invoice, account and phone numbers that are typed as numbers. Short ones say little and stay."""
    out = {}
    for i, sheet in enumerate(workbook.book.sheets):
        for (row, column), value in sheet.values.items():
            cell = (i, row, column)
            if is_number(value) and value >= 10_000 and is_code(cell, value, workbook.shapes.get(cell, "plain"), texts.labels):
                out[cell] = value
    return out


def _new_codes(values: set[float], planner: Planner) -> dict[float, float]:
    """Other numbers of the same length, in the same order, so that lookups still find their row."""
    out = {}
    by_length: dict[int, list[int]] = {}
    for value in values:
        by_length.setdefault(len(str(int(value))), []).append(int(value))
    for length, group in sorted(by_length.items()):
        first, last = 10 ** (length - 1), 10**length - 1
        new = sorted(planner.random.sample(range(first, last + 1), len(group)))
        out.update({float(old): float(other) for old, other in zip(sorted(group), new)})
    return out


# --- writing ---------------------------------------------------------------------------------------------------


def _plain(value: Decimal | float) -> str:
    text = format(value, "f") if isinstance(value, Decimal) else repr(value)
    return text.rstrip("0").rstrip(".") if "." in text and "e" not in text else text


def _put(cell, value: object) -> None:
    """Writes what a cell shows. None takes it out, and Excel works it out again."""
    held = cell.find(f"{MAIN}v")
    if value is None:
        if held is not None:
            cell.remove(held)
        cell.attrib.pop("t", None)
        return
    if held is None:
        held = etree.SubElement(cell, f"{MAIN}v")
    if isinstance(value, bool):
        kind, held.text = "b", str(int(value))
    elif isinstance(value, Error):
        kind, held.text = "e", value.code
    elif isinstance(value, str):
        kind, held.text = "str", value
    else:
        kind, held.text = None, _plain(value)
    if kind:
        cell.set("t", kind)
    else:
        cell.attrib.pop("t", None)


def _write_numbers(workbook: Workbook, plan: Plan) -> None:
    for (number, row, column), value in plan.new.items():
        cell = workbook.parts[number].cells[row, column]
        written = cell.find(f"{MAIN}f")
        if written is not None:  # =1200+300: the first of its numbers takes the whole change
            first = re.search(r"\d+(?:\.\d*)?", written.text)
            change = value - Decimal(repr(workbook.book.sheets[number].values[row, column]))
            new = Decimal(first.group()) + change
            written.text = f"{_plain(new)}{written.text[first.end():]}"
        cell.attrib.pop("t", None)
        cell.find(f"{MAIN}v").text = _plain(value)


def _alike(a: object, b: object) -> bool:
    if is_number(a) and is_number(b):
        return abs(a - b) <= max(1e-6, 1e-9 * max(abs(a), abs(b)))
    return type(a) is type(b) and a == b


def _write_results(workbook: Workbook, doubted: set[Cell]) -> tuple[Values, int]:
    """What the formulas show now. Those that nobody here can work out stay empty until Excel opens the file."""
    values = Values(workbook.book, FUNCTIONS)
    values.run()
    empty = 0
    places = {(i, *place) for i, sheet in enumerate(workbook.book.sheets) for place in sheet.formulas} | set(workbook.book._spilled)
    for number, row, column in places:
        cell = workbook.parts[number].cells.get((row, column))
        if cell is None:
            continue
        known, value = values.known((number, row, column))
        if not known or (number, row, column) in doubted:
            empty += 1
            value = None
        _put(cell, value)
    return values, empty


def _doubted(workbook: Workbook, before: Values) -> set[Cell]:
    """Formulas whose result here is not the one that Excel saved. Nothing here may write a result for them."""
    out = set()
    for cell, saved in workbook.saved.items():
        known, value = before.known(cell)
        if known and not _alike(value, saved) and not (saved == "" and value is None):
            out.add(cell)
    for cell in before.order():
        if cell not in out and out and any(other in out for area in before.areas_read(cell) for other in before.book.cells(area)):
            out.add(cell)
    return out


def _recalculate_on_opening(package: Package, main: str) -> None:
    root = package.xml[main]
    setting = root.find(f"{MAIN}calcPr")
    if setting is None:
        setting = etree.Element(f"{MAIN}calcPr")
        names = root.find(f"{MAIN}definedNames")
        (names if names is not None else root.find(f"{MAIN}sheets")).addnext(setting)
    setting.attrib.pop("calcId", None)
    setting.set("fullCalcOnLoad", "1")


# --- what the report says ------------------------------------------------------------------------------------------


class _Places:
    def __init__(self, workbook: Workbook, texts: Texts) -> None:
        self.names = [texts.sheet(part.name) for part in workbook.parts]

    def __call__(self, cells) -> str:
        """Cells below or beside each other as one range: Budget!D5:D12."""
        rows = _runs(set(cells))
        shown = ", ".join(f"{self.names[n]}!{address(*first)}" + (f":{address(*last)}" if last != first else "") for n, first, last in rows[:_SHOWN])
        return shown + (f" and {len(rows) - _SHOWN} more places" if len(rows) > _SHOWN else "")


def _runs(cells: set[Cell]) -> list[tuple[int, tuple[int, int], tuple[int, int]]]:
    out: list[list] = []
    for number, column, row in sorted((n, c, r) for n, r, c in cells):
        if out and out[-1][0] == number and out[-1][2] == (row - 1, column):
            out[-1][2] = (row, column)
        else:
            out.append([number, (row, column), (row, column)])
    return sorted((n, first, last) for n, first, last in out)


def _amount_of_gap(values: Values, gap: Gap) -> float | None:
    try:
        value = values.single(values.value(Sum("-", gap.left, gap.right), gap.at))
    except (Unknown, Problem, NotReadable, ArithmeticError, ValueError, RecursionError):
        return None
    return float(value) if is_number(value) else None


def _report_gaps(plan: Plan, places: _Places, report: Report) -> None:
    exact, moved, results = 0, [], []
    for gap in plan.gaps:
        if gap.rule or isinstance(gap.left, Value) or isinstance(gap.right, Value):
            continue
        a, b = _amount_of_gap(plan.before, gap), _amount_of_gap(plan.after, gap)
        if a is None or b is None:
            continue
        same = abs(a - b) <= max(1e-6, 1e-9 * abs(a))
        exact += same
        if not same:
            (results if gap.kind == RESULT else moved).append(gap.cell)
    if exact:
        report.checked.append(f"{exact} differences that the workbook works out are exactly as they were")
    if moved:
        report.add(report.to_review, f"Differences that are not the same any more: {places(moved)}.")
    if results:
        report.add(report.to_review, f"Profits, balances and other results moved on purpose: {places(results)}. With --gaps all they stay, and then the real ones are in the file.")
    if exact and plan.new:
        report.add(report.limits, "Differences are real. Somebody who knows one real number of a table can work out the others in it.")


def _report_rules(planner: Planner, plan: Plan, places: _Places, report: Report) -> None:
    turned = [cell for cell, kept in planner.decisions.items() if plan.after.decisions.get(cell) != kept]
    if turned:
        report.add(report.to_review, f"Rules with a fixed limit in them that now decide another way: {places(turned)}.")
    ratios = 0
    for cell in planner.trees:
        (known, a), (still, b) = plan.before.known(cell), plan.after.known(cell)
        if known and still and planner.shapes.get(cell) == "percent" and is_number(a) and is_number(b) and not _alike(a, b):
            ratios += 1
    if ratios:
        report.add(report.to_review, f"{ratios} percentages changed, because a gap and a percentage cannot both stay.")


def _report_left(workbook: Workbook, plan: Plan, places: _Places, report: Report) -> None:
    for what, cells in sorted(plan.left_alone.items()):
        cells = [cell for cell in cells if cell not in plan.new]
        if cells:
            report.add(report.to_review, f"Left as they were, {what}: {len(cells)}, in {places(cells)}.")
    if plan.kept_real:
        report.add(report.to_review, f"Real numbers that had to stay, because a difference with nothing on its other side is the number itself: {places(plan.kept_real)}.")
    typed = _typed_amounts(workbook)
    if typed:
        report.add(report.to_review, f"Amounts typed into formulas stay, because formulas are not changed: {places(typed)}.")
    others = sum(1 for element, _ in formula_places(workbook.package) if any(p.kind == "number" and float(p.text) >= 1000 for p in _pieces(element.text)))
    others += sum(1 for name, root in workbook.package.xml.items() if is_sheet_part(workbook.package, name) for e in root.iter(f"{MAIN}cfvo") if re.fullmatch(r"-?\d{4,}(?:\.\d+)?", e.get("val", "")))
    if others:
        report.add(report.to_review, f"{others} rules for colours, for what may be typed, or named values have an amount in them, and it stays.")


def _pieces(text: str) -> tuple:
    try:
        return pieces(text)
    except NotReadable:
        return ()


def _typed_amounts(workbook: Workbook) -> list[Cell]:
    """=B2+5000 and =IF(C2>100000,...). A number that something is multiplied or divided by is no amount."""
    out = []
    for i, sheet in enumerate(workbook.book.sheets):
        for place, formula in sheet.formulas.items():
            try:
                nodes = list(tree_nodes(read(formula.text)))
            except (NotReadable, RecursionError):
                continue
            for node in nodes:
                sides = (node.left, node.right) if isinstance(node, Sum) and node.sign not in "*/^&" else node.args if isinstance(node, Call) and node.name in {"SUM", "MAX", "MIN", "IF"} else ()
                if any(isinstance(side, Value) and is_number(side.value) and abs(side.value) >= 100 and not 1900 <= side.value <= 2100 for side in sides):
                    out.append((i, *place))
                    break
    return out


def _report_hidden(workbook: Workbook, report: Report) -> None:
    sheets = sum(part.hidden for part in workbook.parts)
    rows = sum(len(sheet.hidden_rows) for sheet in workbook.book.sheets)
    columns = 0
    for part in workbook.parts:
        for column in workbook.package.xml[part.part].iterfind(f"{MAIN}cols/{MAIN}col"):
            if column.get("hidden") in {"1", "true"}:
                columns += min(int(column.get("max", "1")), 16_384) - int(column.get("min", "1")) + 1
    if sheets or rows or columns:
        report.add(report.to_review, f"Hidden sheets, rows and columns are cleaned like the others, and they are still in the file: {sheets} sheets, {rows} rows, {columns} columns.")


# --- the whole file ----------------------------------------------------------------------------------------------------


def _is_sheet(package: Package):
    return lambda name: is_sheet_part(package, name)


def _readable(package: Package) -> Iterator[tuple[str, str]]:
    """Every text of the sheets. Plain numbers are left out: they were counted one by one."""
    for name, root in package.xml.items():
        if not is_sheet_part(package, name):
            continue
        texts = []
        for element in root.iter():
            kind = local(element)
            text = element.text or ""
            if kind in {"f", "formula", "formula1", "formula2", "definedName", "calculatedColumnFormula", "totalsRowFormula"}:
                texts += [in_words(p.text) if p.kind in {"name", "table"} else p.text for p in _pieces(text) if p.kind in {"string", "sheet", "name", "table"}]
            elif kind == "si" or kind == "is":
                texts.append("".join(t.text or "" for t in element.iter(f"{MAIN}t")))
            elif kind == "v" and element.getparent().get("t") == "str" or kind.endswith(("Header", "Footer")):
                texts.append(text)
            texts += [in_words(value) if kind in {"definedName", "table"} else value for key, value in element.attrib.items() if _is_words(kind, key, value)]
        yield name, "\n\ufffc\n".join(texts)


_WORD_ATTRIBUTES = {
    "sheet": {"name"}, "definedName": {"name"}, "table": {"name", "displayName", "totalsRowLabel"}, "tableColumn": {"name", "totalsRowLabel"}, "cellStyle": {"name"}, "tableStyle": {"name"},
    "name": {"val"}, "rFont": {"val"}, "numFmt": {"formatCode"}, "filter": {"val"}, "hyperlink": {"location"}, "cfRule": {"text"},
}
_SHORT = re.compile(r"[\w.:$!{}#, -]*")


def _is_words(kind: str, key: str, value: str) -> bool:
    """Attributes that hold words, and any other one that looks unlike the format."""
    if not any(c.isalpha() for c in value):
        return False
    return key in _WORD_ATTRIBUTES.get(kind, ()) or key in {"prompt", "promptTitle", "error", "errorTitle"} or not _SHORT.fullmatch(value)


def check(target: Path, finder: Finder, plan: Plan | None) -> None:
    """Open the result again, and look for what was found, and for typed numbers that should have moved."""
    again = open_clean(target, ".xlsx", Report())
    if set(again.raw) != set(Package(target).raw):
        raise AnonymizitError("a part of the result cannot be read again. Nothing was written.")
    for part, text in [*_readable(again), *office.everything_readable(again, _is_sheet(again))]:
        where = "a sheet" if is_sheet_part(again, part) else "a drawing, a chart or another part of the file"
        stop_on_leaks(finder.leaks(text), where)
        stop_on_leaks(contact_left(text.replace(hidden.DEAD_LINK, "")), where)
    for name in again.raw:
        stop_on_leaks(finder.leaks(name), "the name of a part")
    if plan is not None:
        result = Reader(again).read()
        for (number, row, column), value in plan.new.items():
            if result.book.sheets[number].values.get((row, column)) != float(value):
                raise AnonymizitError("a number of the result is not the one that was meant. Nothing was written.")


def _drawings(package: Package) -> list[str]:
    return [name for name in package.xml if not is_sheet_part(package, name) and not name.endswith(".rels") and name != "[Content_Types].xml"]


def _clean_links_of_shapes(package: Package, texts: Texts) -> None:
    """A text box can show a cell, and a button can start a macro."""
    for name in _drawings(package):
        for element in package.xml[name].iter():
            if not isinstance(element.tag, str):
                continue
            if element.get("macro"):
                element.set("macro", "")
            if element.get("textlink"):
                try:
                    element.set("textlink", texts.formula(element.get("textlink")))
                except NotReadable:
                    del element.attrib["textlink"]


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    package = open_clean(source, ".xlsx", report)
    hidden.clean_properties(package, report)
    package.tidy()
    clean_structure(package, report)
    hidden.drop_notes(package, report, _is_sheet(package))
    hidden.rename_things(package)
    hidden.clean_links(package, report)
    office.drop_embedded(package)
    package.tidy()
    workbook = Reader(package).read()
    if workbook.turned:
        report.add(report.to_review, f"{workbook.turned} formulas read another file, or are written in a way that is not known. What they showed is now a typed value.")

    texts = Texts(workbook, finder, settings, report)
    shown = office.Texts(package, _is_sheet(package))
    texts.learn_names()
    finder.learn([*texts.blocks(), *shown.blocks()])
    texts.rename()

    planner = Planner(workbook.book, workbook.shapes, settings.gaps == "all", hashlib.sha256(source.read_bytes()).digest())
    codes = _codes(workbook, texts)
    texts.codes = _new_codes(set(codes.values()), planner)
    plan = planner.make(move=settings.hide_details)
    plan.new.update({cell: Decimal(int(texts.codes[value])) for cell, value in codes.items()})
    doubted = _doubted(workbook, planner.before)

    _write_numbers(workbook, plan)
    write_texts(workbook, texts)
    texts.clean_loose()
    write_formulas(workbook, texts)
    _clean_links_of_shapes(package, texts)
    result = Reader(package).read()
    values, empty = _write_results(result, doubted)
    write_charts(package, values, texts, settings, report)
    office.change_text(office.Texts(package, _is_sheet(package)), finder, settings, report)
    office.sweep_codes(package, finder, _is_sheet(package))
    office.clean_pictures(package, finder, settings, report)
    _recalculate_on_opening(package, workbook.main)

    _tell(workbook, planner, plan, values, texts, empty, codes, settings, report)
    package.tidy()
    package.write(target)
    check(target, finder, plan)
    report.checked.append("The result was opened again, and what was found is in none of its parts")


def _tell(workbook: Workbook, planner: Planner, plan: Plan, values: Values, texts: Texts, empty: int, codes: dict, settings: Settings, report: Report) -> None:
    places = _Places(workbook, texts)
    if plan.new:
        report.replaced.update({"NUMBER_MOVED": len(plan.new) - len(codes)} if len(plan.new) > len(codes) else {})
        report.replaced.update({"REFERENCE": len(codes)} if codes else {})
    if settings.hide_details:
        _report_gaps(plan, places, report)
        _report_rules(planner, plan, places, report)
        _report_left(workbook, plan, places, report)
    else:
        report.add(report.limits, "Amounts, dates and other numbers are the real ones, because details were kept.")
    changed = [cell for cell in planner.trees if _differs(plan.after.known(cell), values.known(cell))]
    if changed:
        report.add(report.to_review, f"Formulas that find something else, because two names read the same now: {places(changed)}.")
    if empty:
        report.add(report.to_review, f"{empty} formulas have no saved result, because nobody here can work them out. Excel does it when it opens the file. Until then their differences are not checked.")
    _report_hidden(workbook, report)
    names, numbers = Counter(), Counter()
    for part, sheet in zip(workbook.parts, workbook.book.sheets):
        for value in dict.fromkeys(v for v in sheet.values.values() if isinstance(v, str) and v.strip()):
            if value not in texts.named and not name_head(value):
                names[texts.sheet(part.name)] += len(texts.finder.maybe_names(value, cell=True))
                numbers[texts.sheet(part.name)] += texts.finder.numbers_left(value, cell=True) if settings.hide_details else 0
    if +names:
        report.add(report.to_review, f"Capitalized words that could be names nobody recognized: {office.places(names)}. The review folder lists them.")
    if +numbers:
        report.add(report.to_review, f"Numbers left in texts: {office.places(numbers)}. Check that none points to a person or a deal.")


def _differs(a: tuple[bool, object], b: tuple[bool, object]) -> bool:
    return a[0] and b[0] and is_number(a[1]) and is_number(b[1]) and not _alike(a[1], b[1])
