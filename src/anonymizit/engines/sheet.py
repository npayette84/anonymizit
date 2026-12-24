"""Excel. Names go as in any other file. The numbers move, and the gaps between them and the formulas stay."""

from __future__ import annotations

import hashlib
import random
import re
from collections import Counter
from collections.abc import Iterator
from decimal import Decimal
from pathlib import Path

from lxml import etree

from ..errors import AnonymizitError
from ..finders import Block, Finder
from ..finders.keep import identifies
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings
from ..sheets import words
from ..sheets.words import DAY
from ..sheets.book import Cell, Values
from ..sheets.formula import Error, NotReadable, address, pieces
from ..sheets.functions import FUNCTIONS
from ..sheets.plan import RESULT, Plan, Planner, is_code, is_number
from ..spelling import in_words
from . import office, sheet_macros, vba_clean
from . import office_hidden as hidden
from . import sheet_pivots
from .ooxml import Package, drop, local, open_clean
from .sheet_charts import write_charts
from .sheet_hidden import SETTING, WORDS, clean_structure
from .sheet_read import FORMULAS, MAIN, Reader, Workbook, is_sheet_part, spell_out, spelled
from .sheet_text import Texts, formula_places, looks_like_format, write_formulas, write_texts

_SHOWN = 8  # places that the report names before it only counts
_AMOUNT = 100  # a number in a formula that is as large as this can be an amount
_NO_AMOUNT = {100, 360, 365, 366, 1000, 1_000_000}


# --- numbers that name something -------------------------------------------------------------------------


def _codes(workbook: Workbook, texts: Texts) -> dict[Cell, float]:
    """Invoice, account and phone numbers that are typed as numbers. Short ones say little and stay."""
    out = {}
    chosen = texts.settings.keep and texts.settings.hide_details  # otherwise other numbers move, or all of them stay
    for i, sheet in enumerate(workbook.book.sheets):
        for (row, column), value in sheet.values.items():
            cell = (i, row, column)
            shape = workbook.shapes.get(cell, "plain")
            if is_number(value) and value >= 10_000 and is_code(cell, value, shape, texts.labels):
                out[cell] = value
            elif chosen and is_number(value) and value >= 1000 and value == int(value) and shape in {"plain", "text"} and any(map(identifies, (texts.labels.heading(cell), texts.labels.left(cell)))):
                out[cell] = value
    return out


def _birthdays(workbook: Workbook, texts: Texts, planner: Planner) -> dict[Cell, float]:
    """Other dates stay, because formulas count with them. A day of birth points to one person, so it moves by up to two years."""
    out: dict[Cell, float] = {}
    new: dict[float, float] = {}  # the same day on two sheets stays the same day
    for i, sheet in enumerate(workbook.book.sheets):
        for place, value in sheet.values.items():
            cell = (i, *place)
            if not is_number(value) or not 1 <= value <= 80_000:
                continue
            columns, line = (texts.labels.above(cell), texts.labels.heading(cell)), texts.labels.left(cell)
            born = any(words.says(words.BIRTH, text) for text in columns)
            shape = workbook.shapes.get(cell, "plain")
            if shape == "plain" and 1900 <= value <= 2100 and value == int(value):
                year = born or words.says(words.BIRTH_YEAR, line)  # a line of a budget can be called "Birthday parties"
            else:
                year = False
            if not year and not (shape == "date" and (born or words.says(words.BIRTH, line))):
                continue
            if value not in new:
                new[value] = value + planner.random.choice((-1, 1)) * (planner.random.randint(1, 3) if year else planner.random.randint(30, 700))
            out[cell] = new[value]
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


def _new_sum(text: str, total: Decimal, chance: random.Random) -> str:
    """=1200+300 with other numbers in it, and with the new total."""
    old = [Decimal(term.replace(" ", "")) for term in re.findall(r"[+-]?\s*[\d.]+", text)]
    for _ in range(20):
        new = []
        for term in old[:-1]:
            size = term.normalize()
            grain = Decimal(1).scaleb(max(min(size.as_tuple().exponent, size.adjusted() - 1), -2))  # 100,000 becomes 73,000, and not 100,000 again
            new.append((term * Decimal(repr(round(chance.uniform(0.5, 1.6), 3)))).quantize(grain))
        new.append(total - sum(new))
        if not any(a == b and a for a, b in zip(old, new)) and (new[-1] < 0) == (old[-1] < 0):
            break
    return "".join(("+" if i and term >= 0 else "") + _plain(term) for i, term in enumerate(new))


def _write_numbers(workbook: Workbook, plan: Plan, chance: random.Random) -> None:
    for (number, row, column), value in plan.new.items():
        cell = workbook.parts[number].cells[row, column]
        written = cell.find(f"{MAIN}f")
        if written is not None:
            written.text = _new_sum(written.text, value, chance)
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
    return before.readers(out)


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


def _report_gaps(planner: Planner, plan: Plan, places: _Places, report: Report) -> None:
    exact, moved, results = 0, [], []
    for gap in plan.gaps:
        if gap.rule or not gap.moves:
            continue
        a, b = gap.amount(plan.before), gap.amount(plan.after)
        if a is None or b is None:
            continue
        same = abs(a - b) <= max(1e-6, 1e-9 * abs(a))
        exact += same
        if not same:
            typed = gap.cell in planner.inferred and not any(words.says(words.GAP, text) for text in (planner.labels.above(gap.cell), planner.labels.left(gap.cell)))
            (results if gap.kind == RESULT or typed else moved).append(gap.cell)
    if exact:
        report.checked.append(f"{exact} differences that the workbook works out are exactly as they were")
    if moved:
        report.add(report.to_review, f"Differences that are not the same any more: {places(moved)}.")
    if results:
        report.add(report.to_review, f"Profits, balances and other results moved on purpose: {places(results)}. With --gaps all they stay, and then the real ones are in the file.")
    if plan.new:
        report.add(report.limits, "Numbers that stand together move together, so differences between them are real. Somebody who knows one real number of a table can work out the others in it.")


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
    if plan.given_away:
        report.add(report.to_review, f"Differences that are the same share of every amount, like a raise of 3% for everybody. From these the real amounts can be worked out: {places(plan.given_away)}.")
    if plan.same_results:
        report.add(report.to_review, f"Results that are still the real ones, because the differences around them are exact: {places(plan.same_results)}.")
    if plan.beside_zero:
        report.add(report.to_review, f"Real numbers that can still be read, because the other side of a difference is 0 or empty: {places(plan.beside_zero)}.")
    if plan.kept_real:
        report.add(report.to_review, f"Real numbers that had to stay, because a difference with nothing on its other side is the number itself: {places(plan.kept_real)}.")
    typed = _typed_amounts(workbook)
    if typed:
        report.add(report.to_review, f"Amounts typed into formulas stay, because formulas are not changed: {places(typed)}.")
    others = sum(1 for element, _ in formula_places(workbook.package) if _has_amount(element.text))
    for name, root in workbook.package.xml.items():
        if is_sheet_part(workbook.package, name):
            others += sum(1 for e in root.iter() if local(e) == "cfvo" and re.fullmatch(r"-?[\d.]+(?:[eE][-+]?\d+)?", e.get("val", "")) and abs(float(e.get("val"))) >= _AMOUNT)
            others += sum(1 for e in root.iter(f"{MAIN}numFmt") if any(float(n) >= _AMOUNT for n in re.findall(r"\[[<>=]+\s*-?(\d+(?:\.\d+)?)\]", e.get("formatCode", ""))))
    if others:
        report.add(report.to_review, f"{others} rules for colours, for how a number looks or for what may be typed, or named values, have an amount in them, and it stays.")


def _pieces(text: str) -> tuple:
    try:
        return pieces(text)
    except NotReadable:
        return ()


def _has_amount(text: str) -> bool:
    """=B2+5000, =IF(C2>100000,...) and "<250000". Dividing by 365 days or by 1,000 says nothing, and neither does a year."""
    shown = [piece for piece in _pieces(text) if piece.kind != "space"]
    days = any(p.function in {"DATE", "YEAR", "TODAY", "NOW", "EDATE", "EOMONTH", "YEARFRAC", "MONTH"} for p in shown)
    for i, piece in enumerate(shown):
        around = {shown[i - 1].text if i else "", shown[i + 1].text if i + 1 < len(shown) else ""}
        if piece.kind == "number" and ((around & {"*", "/"} and float(piece.text) in _NO_AMOUNT) or (1900 <= float(piece.text) <= 2100 and (days or around & {"=", "<>"}))):
            continue
        if piece.kind == "number" and i and shown[i - 1].function in {"SUBTOTAL", "AGGREGATE"}:
            continue
        if piece.kind == "string" and DAY.fullmatch(re.sub(r"^\W*", "", piece.text[1:-1])):
            continue
        numbers = [piece.text] if piece.kind == "number" else re.findall(r"\d+(?:\.\d+)?", piece.text.replace(",", "")) if piece.kind == "string" and not looks_like_format(piece.text[1:-1]) else []
        if any(float(n) >= _AMOUNT and not (piece.kind == "string" and 1900 <= float(n) <= 2100) for n in numbers):
            return True
    return False


def _typed_amounts(workbook: Workbook) -> list[Cell]:
    return [(i, *place) for i, sheet in enumerate(workbook.book.sheets) for place, formula in sheet.formulas.items() if _has_amount(formula.text)]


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
            if kind in FORMULAS:
                texts += [in_words(p.text) if p.kind in {"name", "table", "function"} else p.text for p in _pieces(text) if p.kind in {"string", "sheet", "name", "table"} or p.kind == "function" and p.function not in FUNCTIONS]
            elif kind == "si" or kind == "is":
                texts.append("".join(t.text or "" for t in element.iter(f"{MAIN}t")))
            elif kind == "v" and element.getparent().get("t") == "str" or kind.endswith(("Header", "Footer")):
                texts.append(text)
            texts += [in_words(value) if key in {"name", "displayName"} else value for key, value in element.attrib.items() if any(c.isalpha() for c in value) and not _is_setting(key, value)]
            texts += [address for prefix, address in element.nsmap.items() if not address.startswith(_OFFICE)]
        texts += [plain for text in texts if "_x" in text and (plain := spelled(text)) != text]
        yield name, "\n\ufffc\n".join(texts)


_OFFICE = ("http://schemas.openxmlformats.org/", "http://schemas.microsoft.com/")


def _is_setting(key: str, value: str) -> bool:
    """solid, A2:B40 and rId3: words of the format. Names and messages are in other attributes."""
    return key not in WORDS and (key.startswith("{") or all(SETTING.fullmatch(word) for word in value.split()))


def check(target: Path, finder: Finder, plan: Plan | None) -> None:
    """Open the result again, and look for what was found, and for typed numbers that should have moved."""
    again = open_clean(target, target.suffix.lower(), Report())
    if {*again.raw, *again.aside} != set(Package(target).raw):
        raise AnonymizitError("a part of the result cannot be read again. Nothing was written.")
    for part, text in [*_readable(again), *sheet_pivots.readable(again), *office.everything_readable(again, _is_sheet(again))]:
        where = "a sheet" if is_sheet_part(again, part) else "a drawing, a chart or another part of the file"
        stop_on_leaks(finder.leaks(text), where)
        stop_on_leaks(finder.contact_left(text.replace(hidden.DEAD_LINK, "")), where)
    for name in again.raw:
        stop_on_leaks(finder.leaks(name), "the name of a part")
    for data in again.aside.values():  # nothing but the macros can be here
        vba_clean.check(data, finder)
    sheet_pivots.check(again)
    if plan is not None:
        result = Reader(again).read()
        for (number, row, column), value in plan.new.items():
            if result.book.sheets[number].values.get((row, column)) != float(value):
                raise AnonymizitError("a number of the result is not the one that was meant. Nothing was written.")


def _drawings(package: Package) -> list[str]:
    return [name for name in package.xml if not is_sheet_part(package, name) and not name.endswith(".rels") and name != "[Content_Types].xml"]


def _clean_links_of_shapes(package: Package, texts: Texts, macros: sheet_macros.WorkbookMacros | None) -> None:
    """A text box can show a cell, and a button can start a macro."""
    slicers = []
    for name in _drawings(package):
        for element in package.xml[name].iter():
            if not isinstance(element.tag, str):
                continue
            if local(element) == "graphicData" and re.search(r"slicer|timeslicer", element.get("uri", "")):
                slicers.append(element)
            if element.get("macro"):
                if macros:
                    macros.keep_button(element)  # it gets its macro back when the macros have their new names and numbers
                element.set("macro", "")
            if element.get("textlink"):
                try:
                    element.set("textlink", texts.formula(element.get("textlink")))
                except NotReadable:
                    del element.attrib["textlink"]
    for element in slicers:  # the part behind them is gone
        anchor = next((e for e in element.iterancestors() if local(e).endswith("Anchor")), None)
        if anchor is not None and anchor.getparent() is not None:
            drop(anchor)


def _seed(package: Package) -> bytes:
    """The same workbook gets the same shifts, also when it was packed again at another time."""
    found = hashlib.sha256()
    for name in sorted(package.raw):
        found.update(name.encode() + b"\0" + package.raw[name] + b"\0")
    return found.digest()


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report, seed: bytes | None = None) -> None:
    package = open_clean(source, ".xlsm" if source.suffix.lower() == ".xlsm" else ".xlsx", report)  # an .xls can be an .xlsx with the wrong name
    spell_out(package)
    macros = sheet_macros.take(package, finder, settings, report)
    pivots = sheet_pivots.Pivots(package, report)
    hidden.clean_properties(package, report)
    package.tidy()
    clean_structure(package, report)
    hidden.drop_notes(package, report, _is_sheet(package))
    hidden.rename_things(package)
    hidden.clean_links(package, report)
    office.drop_embedded(package)
    package.tidy()
    workbook = Reader(package).read()
    pivots.prove(workbook)
    if workbook.turned:
        report.add(report.to_review, f"{workbook.turned} formulas read another file, or are written in a way that is not known. What they showed is now a typed value.")

    texts = Texts(workbook, finder, settings, report, pivots.captions(), pivots.remembered(), pivots.usual())
    shown = office.Texts(package, _is_sheet(package))
    texts.learn_names()
    finder.learn([*texts.blocks(), *shown.blocks(), *(Block(word, cell=True) for word in pivots.words()), *(macros.blocks() if macros else ())])
    if macros:
        macros.settle(texts, pivots.names())
        texts.reserved = macros.reserved()
    texts.settle([*(block.text for block in shown.blocks()), *pivots.words()])
    texts.rename()
    if macros:
        macros.rename(texts)

    planner = Planner(workbook.book, workbook.shapes, settings.gaps == "all", seed or _seed(package))
    codes = _codes(workbook, texts)
    texts.renumber(_new_codes(set(codes.values()), planner))
    if settings.hides("cell-numbers"):
        texts.move_numbers(planner.random)
    others = {cell: texts.codes[value] for cell, value in codes.items()}
    others.update(texts.new_numbers())
    birthdays = _birthdays(workbook, texts, planner) if settings.hides("dates") else {}
    others.update(birthdays)
    plan = planner.make(settings.hides("cell-numbers"), others)
    plan.new.update({cell: Decimal(int(texts.codes[value])) for cell, value in codes.items()})
    plan.new.update({cell: Decimal(repr(value)) for cell, value in birthdays.items()})
    doubted = _doubted(workbook, planner.before)

    _write_numbers(workbook, plan, planner.random)
    write_texts(workbook, texts)
    outside = texts.outside()
    texts.clean_loose()
    write_formulas(workbook, texts)
    _clean_links_of_shapes(package, texts, macros)
    result = Reader(package).read()
    pivots.install(result, texts)
    values, empty = _write_results(result, doubted)
    office.change_text(shown, finder, settings, report)
    write_charts(package, values, texts, settings, report)
    pivots.write(package, result, values, doubted)
    office.sweep_codes(package, finder, _is_sheet(package))
    office.clean_pictures(package, finder, settings, report)
    _recalculate_on_opening(package, workbook.main)

    _tell(workbook, planner, plan, values, texts, empty, codes, pivots.usual(), settings, report)
    _tell_outside(texts, outside, settings, report)
    if workbook.names_gone + texts.rules_gone:
        report.add(report.to_review, f"{workbook.names_gone + texts.rules_gone} rules or named values read another file, or are written in a way that is not known, and are gone.")
    if macros:
        macros.write(texts, workbook, plan, pivots.names())
    package.tidy()
    package.write(target)
    check(target, finder, plan)
    report.checked.append("The result was opened again, and what was found is in none of its parts")


def _tell(workbook: Workbook, planner: Planner, plan: Plan, values: Values, texts: Texts, empty: int, codes: dict, usual: set[str], settings: Settings, report: Report) -> None:
    places = _Places(workbook, texts)
    if plan.new:
        report.replaced.update({"NUMBER_MOVED": len(plan.new) - len(codes)} if len(plan.new) > len(codes) else {})
        report.replaced.update({"REFERENCE": len(codes)} if codes else {})
    if settings.hides("cell-numbers"):
        _report_gaps(planner, plan, places, report)
        _report_rules(planner, plan, places, report)
        _report_left(workbook, plan, places, report)
    else:
        report.add(report.limits, "Numbers in cells are the real ones, because they were kept.")
    if not settings.hides("dates") and _birthdays(workbook, texts, planner):
        report.add(report.to_review, "Days of birth in cells are the real ones, because dates were kept. A day of birth points to one person.")
    changed = [cell for cell in planner.trees if _differs(plan.after.known(cell), values.known(cell))]
    if changed:
        report.add(report.to_review, f"Formulas that find something else, because two names read the same now: {places(changed)}.")
    if empty:
        report.add(report.to_review, f"{empty} formulas have no saved result, because nobody here can work them out. Excel does it when it opens the file. Until then their differences are not checked.")
    if planner.inferred and plan.new:
        report.checked.append(f"{len(planner.inferred)} totals, differences and percentages that were typed fit their new numbers")
    _report_hidden(workbook, report)
    names, numbers = Counter(), Counter()
    for part, sheet in zip(workbook.parts, workbook.book.sheets):
        for value in dict.fromkeys(v for v in sheet.values.values() if isinstance(v, str) and v.strip()):
            if value not in texts.named and value not in usual and not texts.says_nothing(value):
                found = texts.spans(value)
                names[texts.sheet(part.name)] += len(texts.finder.maybe_names(value, found=found))
                numbers[texts.sheet(part.name)] += texts.finder.numbers_left(value, found=found) if settings.hide_details else 0
    if +names:
        report.add(report.to_review, f"Capitalized words that could be names nobody recognized: {office.places(names)}. The review folder lists them.")
    if +numbers:
        report.add(report.to_review, f"Numbers left in texts: {office.places(numbers)}. Check that none points to a person or a deal.")


def _tell_outside(texts: Texts, outside: list[str], settings: Settings, report: Report) -> None:
    labels = texts.finder.labels
    known = dict(labels.originals)
    names = sum(len(texts.finder.maybe_names(text, cell=True)) for text in outside)
    numbers = sum(texts.finder.numbers_left(text, cell=True) for text in outside) if settings.hide_details else 0
    halves = sum(texts.is_half_a_name(text) for text in outside)
    labels.originals = known  # looking is not finding: what is only counted here got no label in the file
    if names:
        report.add(report.to_review, f"Capitalized words that could be names, in formulas, lists, rules, messages or names of ranges: {names}. The review folder lists them.")
    if numbers:
        report.add(report.to_review, f"Numbers left in formulas, lists, rules or messages: {numbers}. Check that none points to a person or a deal.")
    if texts.long_lists:
        report.add(report.to_review, f"{texts.long_lists} lists to choose from were taken out: with the labels in them they are longer than Excel allows.")
    if halves:
        report.add(report.to_review, f"{halves} words in formulas are a part of a name that was replaced, like the first letters of a customer.")


def _differs(a: tuple[bool, object], b: tuple[bool, object]) -> bool:
    if not a[0] or not b[0]:
        return False
    if isinstance(a[1], bool) or isinstance(b[1], bool):
        return a[1] is not b[1]
    if not is_number(a[1]):
        return False
    return isinstance(b[1], Error) or (is_number(b[1]) and not _alike(a[1], b[1]))
