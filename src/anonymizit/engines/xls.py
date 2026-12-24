"""Excel 97 to 2003. LibreOffice turns the file into .xlsx in a private folder, and the engine for .xlsx cleans that.

LibreOffice is only trusted with what can be checked: every cell is compared with the old file, and what the formulas
showed is taken from there. Nothing of the old file itself reaches the result.
"""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import signal
import subprocess
import tempfile
from pathlib import Path

from lxml import etree

from ..errors import Unsupported
from ..finders import Finder
from ..report import Report
from ..settings import Settings
from ..sheets.book import Cell, Values
from ..sheets.formula import Error, NotReadable, address, pieces, read_address, read_range
from ..sheets.functions import FUNCTIONS
from . import sheet
from .cfb import write
from .ole import MAGIC, Container
from .ooxml import C, Package, R, local
from .sheet_read import DATA_TABLE, MAIN, Reader, decoded, plain_text, reads_elsewhere, strings_part, take_out
from .sheet_text import formula_places, owner_of
from .xls_copy import safe_copy
from .xls_read import Name, OldBook, OldSheet, Place, has_macros, read_book

TIMEOUT = 600  # seconds. A large file needs one or two minutes on a slow computer
_ON_A_MAC = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
_NOT_IN_XML = re.compile("[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")
# LibreOffice has these, and Excel does not know them. Some versions put its own name in front.
_ONLY_THERE = re.compile(r"DDE|TABLE|MULTIPLE\.OPERATIONS|(?:ORG|COM)\..*")
_FORMULA_ERRORS = {"#REF!", "#N/A"}  # that a formula can hold. Any other one stands for something that could not be read
# These give something else each time, or on each computer. The last two read cells that the formula does not name.
_MOVING = {"NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "CELL", "INFO", "WEBSERVICE", "RTD"}
_ANYWHERE = {"INDIRECT", "OFFSET"}
_LONGEST = 32_767  # letters in a cell
_SHOWN = 8  # places that the report names before it only counts
# No macros, no other files, and always the same language, whatever the settings of this computer are.
# DisableActiveContent is not here: it takes out the charts too.
_SETTINGS = (
    ("Office.Common/Security/Scripting", "DisableMacrosExecution", "true"),
    ("Office.Common/Security/Scripting", "MacroSecurityLevel", "3"),
    ("Office.Common/Security/Scripting", "BlockUntrustedRefererLinks", "true"),
    ("Office.Calc/Filter/Import/VBA", "Load", "false"),
    ("Office.Calc/Filter/Import/VBA", "Executable", "false"),
    ("Office.Calc/Content/Update", "Link", "2"),
    ("Setup/L10N", "ooSetupSystemLocale", "en-US"),
)


# --- LibreOffice -------------------------------------------------------------------------------------------


def program() -> str | None:
    # Not from the folder that somebody happens to stand in: a file there can have any name.
    folders = os.pathsep.join(folder for folder in os.environ.get("PATH", os.defpath).split(os.pathsep) if os.path.isabs(folder))
    found = next((path for name in ("soffice", "libreoffice") if (path := shutil.which(name, path=folders)) and os.path.isabs(path)), None)
    return found or (_ON_A_MAC if os.access(_ON_A_MAC, os.X_OK) else None)


def _program() -> str:
    found = program()
    if found is None:
        raise Unsupported(".xls files need LibreOffice, and it is not installed. Get it from libreoffice.org, or open the workbook in Excel and save it as .xlsx")
    return found


def _profile(folder: Path) -> None:
    rows = "".join(f'<item oor:path="/org.openoffice.{path}"><prop oor:name="{name}" oor:op="fuse"><value>{value}</value></prop></item>' for path, name, value in _SETTINGS)
    (folder / "user").mkdir(parents=True)
    (folder / "user" / "registrymodifications.xcu").write_text(f'<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry">{rows}</oor:items>', encoding="utf-8")


def _convert(data: bytes, folder: Path) -> Path:
    """The folder is private. Everything that LibreOffice writes stays in it, its settings and temporary files too."""
    program = _program()
    source, result, spare = folder / "in.xls", folder / "out" / "in.xlsx", folder / "spare"
    source.write_bytes(data)
    spare.mkdir()
    _profile(folder / "profile")
    command = [
        program, f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless", "--norestore", "--nologo", "--nodefault", "--nolockcheck", "--nofirststartwizard",
        "--infilter=MS Excel 97", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(result.parent), str(source),
    ]
    # A group of its own, because the program starts others, and all of them have to end.
    process = subprocess.Popen(
        command, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, cwd=folder, start_new_session=True,
        env={**os.environ, "TMPDIR": str(spare), "TMP": str(spare), "TEMP": str(spare)},
    )
    try:
        process.communicate(timeout=TIMEOUT)
    except subprocess.TimeoutExpired as error:
        raise Unsupported(f"LibreOffice did not finish with this file in {TIMEOUT // 60} minutes. Nothing was written") from error
    finally:
        if process.returncode is None:
            if hasattr(os, "killpg"):
                os.killpg(process.pid, signal.SIGKILL)
            else:
                process.kill()
            process.communicate()  # ends when the last one of them has ended
    if process.returncode or not result.is_file():
        raise Unsupported("LibreOffice cannot read this file. It may be damaged")
    return result


# --- comparing and putting right ----------------------------------------------------------------------------


def _letters(text: str) -> str:
    """For comparing only. Old files end a line in three ways, and hold signs that .xlsx has no place for."""
    return _NOT_IN_XML.sub("", text.replace("\r\n", "\n").replace("\r", "\n"))[:_LONGEST]


def _written(text: str) -> str:
    """The way .xlsx writes such signs, and a text that only looks like one of them."""
    text = re.sub(r"_(?=x[0-9A-Fa-f]{4}_)", "_x005F_", text.replace("\r\n", "\n").replace("\r", "\n"))
    return _NOT_IN_XML.sub(lambda m: f"_x{ord(m[0]):04x}_", text)


def _alike(new: object, old: object, lines: bool = True) -> bool:
    """LibreOffice 26 forgets the ends of the lines in what a formula shows. With lines=False they do not count."""
    if isinstance(old, bool):
        old = float(old)
    if isinstance(new, float) and isinstance(old, float):
        return abs(new - old) <= 1e-9 * max(abs(new), abs(old))
    if isinstance(old, str):
        if not isinstance(new, str | None):
            return False
        now, before = _letters(decoded(new or "")), _letters(old)
        return new == old or now == before or (not lines and now.replace("\n", "") == before.replace("\n", ""))
    return type(new) is type(old) and new == old


def _shown(cell, strings: list[str]) -> object:
    """A number or a text, for comparing. A yes or no can be written as a number."""
    text, kind = cell.findtext(f"{MAIN}v"), cell.get("t", "n")
    if kind == "e":
        return Error(text or "")
    if kind == "s":
        return strings[int(text)]
    return float(text) if kind in {"n", "b"} and text else text


def _show(cell, value: object) -> None:
    held = cell.find(f"{MAIN}v")
    if held is None:
        held = etree.SubElement(cell, f"{MAIN}v")
    cell.attrib.pop("t", None)
    if isinstance(value, bool):
        cell.set("t", "b")
        held.text = str(int(value))
    elif isinstance(value, Error):
        cell.set("t", "e")
        held.text = value.code
    elif isinstance(value, str):
        cell.set("t", "str")
        held.text = _written(value)
    else:
        held.text = repr(value).removesuffix(".0")


def _excel_text(text: str | None) -> str | None:
    """LibreOffice writes ~ between two areas that Excel joins with a comma. None for a formula that it could not read."""
    if not text:
        return None
    text = re.sub(r"\"[^\"]*\"|'[^']*'|~", lambda m: "," if m[0] == "~" else m[0], text)
    try:
        # #NAME!() and the like: Excel only has a # behind a cell, and not in old files.
        only_there = any(p.text == "#" or p.kind == "error" and p.text not in _FORMULA_ERRORS or _ONLY_THERE.fullmatch(p.function) for p in pieces(text))
    except NotReadable:
        return None
    return None if only_there else text


def _broken(text: str) -> bool:
    """LibreOffice 26 also writes #REF! for a cell of another file, and for what it could not read."""
    return any(p.text == "#REF!" for p in pieces(text))


def _some(cells: list[Cell]) -> str:
    places = [f"sheet {number + 1}, {address(*place)}" for number, *place in sorted(cells)[:_SHOWN]]
    return "; ".join(places) + (f" and {len(cells) - _SHOWN} more places" if len(cells) > _SHOWN else "")


class _Differs(Unsupported):
    def __init__(self) -> None:
        super().__init__("LibreOffice reads other cells in this file than it holds. It may be damaged. Open it in Excel, save it as .xlsx and try again")


def _what_ifs(cells: dict[Place, etree._Element], old: OldSheet) -> None:
    """LibreOffice has a function of its own for what-if tables, and Excel does not know it."""
    for place, lead in old.leads.items():
        if lead in old.what_ifs and place in cells:
            for written in cells[place].findall(f"{MAIN}f"):
                cells[place].remove(written)
    for table in old.what_ifs.values():
        if table.first not in cells:
            raise _Differs
        written = etree.Element(f"{MAIN}f", t="dataTable", ref=f"{address(*table.first)}:{address(*table.last)}", dt2D=str(int(table.both)), dtr=str(int(table.by_row or table.both)), r1=address(*table.inputs[0]))
        if table.both:
            written.set("r2", address(*table.inputs[1]))
        cells[table.first].insert(0, written)


def _freeze(root, old: OldSheet) -> None:
    """LibreOffice forgets this for most sheets when nobody looks at them."""
    view = root.find(f"{MAIN}sheetViews/{MAIN}sheetView")
    if old.frozen and view is not None and view.find(f"{MAIN}pane") is None:
        across, down, first = old.frozen
        active = "bottomRight" if across and down else "topRight" if across else "bottomLeft"
        view.insert(0, etree.Element(f"{MAIN}pane", xSplit=str(across), ySplit=str(down), topLeftCell=address(*first), activePane=active, state="frozen"))


def _number_axes(package: Package) -> None:
    """LibreOffice draws a number for each axis, another one each time. The same file has to give the same result."""
    for name in package.xml:
        if package.role(name) == "chart":
            new: dict[str, str] = {}
            for element in package.xml[name].iter(f"{{{C}}}axId", f"{{{C}}}crossAx"):
                element.set("val", new.setdefault(element.get("val", ""), str(len(new) + 1)))


class _Checked:
    """What the comparison found, for the report."""

    def __init__(self, strings: list[str]) -> None:
        self.strings = strings
        self.empty: list[Cell] = []
        self.lost: list[Cell] = []
        self.other: list[Cell] = []
        self.unknown: list[Cell] = []  # the formula is there, but LibreOffice cannot work it out
        self.charts = 0  # how many are missing
        self.rules = 0  # and how many rules and names

    def sheet(self, number: int, root, old: OldSheet) -> None:
        cells = {read_address(cell.get("r", "")): cell for cell in root.iterfind(f"{MAIN}sheetData/{MAIN}row/{MAIN}c")}
        _what_ifs(cells, old)
        _freeze(root, old)
        self.empty += [(number, *place) for place, value in old.typed.items() if value == ""]
        for place, value in old.typed.items():
            if value != "":
                self._typed(cells.get(place), value)
        for place, value in old.results.items():
            if place not in cells:
                raise _Differs
            now = _shown(cells[place], self.strings)
            if not self._formula(cells[place], old, place):
                self.lost.append((number, *place))
            elif now == Error("#NAME?"):
                self.unknown.append((number, *place))
            elif value is not None and not _alike(now, value, lines=False):
                self.other.append((number, *place))
            if value is not None:
                _show(cells[place], value)

    def _typed(self, cell, value: object) -> None:
        now = None if cell is None else _shown(cell, self.strings)
        if cell is not None and isinstance(value, str) and now == value and decoded(now) != value:
            _show(cell, value)  # LibreOffice forgets that this text only looks like a sign that .xlsx cannot hold
        elif cell is None or not _alike(now, value):
            raise _Differs
        if isinstance(value, bool | Error):  # it can come as a number, or as a formula like =TRUE()
            for written in cell.findall(f"{MAIN}f"):
                cell.remove(written)
            _show(cell, value)
        elif cell.find(f"{MAIN}f") is not None:
            raise _Differs

    @staticmethod
    def _formula(cell, old: OldSheet, place: Place) -> bool:
        """Whether the formula is still there. One that LibreOffice could not read goes, and its cell keeps what it showed."""
        written = cell.find(f"{MAIN}f")
        if written is None:
            return old.filled(place)
        if written.get("t") == "dataTable":
            return True
        written.text = None if place in old.with_errors else _excel_text(written.text)
        elsewhere = place in old.to_files
        if written.text and (elsewhere or place not in old.to_nowhere) and (_broken(written.text) or (elsewhere and "!" not in written.text)):
            written.text = None
        if written.text is None:
            cell.remove(written)
        return written.text is not None


def _names_in(text: str, number: int | None, names: dict[Name, str]) -> set[Name]:
    used = {p.text.casefold() for p in pieces(text) if p.kind == "name"} - {"true", "false"}
    return {(number, name) if (number, name) in names else (None, name) for name in used}


def _moving_names(names: dict[Name, str]) -> set[Name]:
    """Names that stand for something like the day of today, also through another name."""
    inside = {name: _names_in(text, name[0], names) for name, text in names.items()}
    moving, before = {name for name, text in names.items() if {p.function for p in pieces(text)} & _MOVING}, None
    while moving != before:
        before, moving = moving, moving | {name for name, used in inside.items() if used & moving}
    return moving


def _sure(path: Path, found: _Checked, old: OldBook) -> list[Cell]:
    """The differences that say something. A formula with the time, a random number or another file in it cannot give the
    same result again, one that could not be read has none, and neither can those that read them."""
    package = Package(path)
    package.read_all()
    workbook = Reader(package).read()
    book, values = workbook.book, Values(workbook.book, FUNCTIONS)
    formulas = {(number, *place): formula.text for number, one in enumerate(book.sheets) for place, formula in one.formulas.items()}
    moving = _moving_names(book.names)
    gone = {(number, *place) for number, one in enumerate(old.sheets) for place in one.results} - set(formulas) - set(book._spilled) - workbook.literals
    unsure, anywhere = {*found.lost, *found.unknown, *gone}, set()
    for cell, text in formulas.items():
        used = _names_in(text, cell[0], book.names)
        functions = {p.function for p in pieces(text)}
        if functions & _MOVING or used & moving or used - set(book.names) or reads_elsewhere(text):
            unsure.add(cell)
        elif functions & _ANYWHERE or text == DATA_TABLE:
            anywhere.add(cell)
    unsure = values.readers(unsure | anywhere if unsure else unsure)
    return [cell for cell in found.other if cell not in unsure and book._spilled.get(cell) not in unsure]


def _says_nothing(rule) -> bool:
    """A rule whose formula LibreOffice could not read is written without it."""
    formulas = [e.text for e in rule if local(e) in {"formula", "formula1"}]
    return not all(formulas) or (not formulas and rule.get("type", "none") in {"expression", "cellIs", "whole", "decimal", "list", "date", "time", "textLength", "custom"})


def _rules(package: Package, parts: list, old: OldBook) -> int:
    """Takes out the rules and names that LibreOffice could not read, and counts them with those that it left out itself."""
    for element, _ in list(formula_places(package)):
        number = element.get("localSheetId")
        name = (int(number) if number else None, element.get("name", "").casefold()) if local(element) == "definedName" else None
        text = _excel_text(element.text)
        if name in old.macros or (name and text and _broken(text) and name not in old.to_nowhere):
            element.text = None  # a function of a macro, or a cell of another file. The engine for .xlsx takes out what needs it
            continue
        element.text = text
        # A rule that reads deleted cells never did anything.
        if text is None or (local(owner_of(element)) in {"cfRule", "dataValidation"} and _broken(text)):
            take_out(owner_of(element))
    for rule in [e for root in parts for e in root.iter(f"{MAIN}cfRule", f"{MAIN}dataValidation") if _says_nothing(e)]:
        take_out(rule)
    main = package.xml[package.main_part() or ""]
    missing = max(0, old.names - sum(bool(e.text) and not e.get("name", "").startswith("_xl") for e in main.iter(f"{MAIN}definedName")))
    for root, before in zip(parts, old.sheets):
        # One rule can be written twice, for old and for new programs, and then the first one points to the second.
        colours = sum(local(e) == "cfRule" and not (e.tag.startswith(MAIN) and e.find(f"{MAIN}extLst") is not None) for e in root.iter())
        missing += max(0, before.colour_rules - colours)
        # LibreOffice makes one rule of two that say the same, so these are looked for by their place.
        areas = [read_range(area) for e in root.iter() if local(e) == "dataValidation" for area in _where(e).split()]
        missing += sum(not any(r1 <= row <= r2 and c1 <= column <= c2 for r1, c1, r2, c2 in areas) for row, column in before.input_rules)
    return missing


def _where(rule) -> str:
    return rule.get("sqref") or next((e.text or "" for e in rule if local(e) == "sqref"), "")


def _compare(path: Path, old: OldBook, report: Report) -> None:
    """The new file against the old one, cell by cell. What the formulas showed comes from the old one."""
    package = Package(path)
    for name in package.raw:  # the copies of other files are not needed, and LibreOffice does not always write them as proper XML
        if "externalLinks/" in name and name.endswith(".xml"):
            package.raw[name] = b"<gone/>"
    package.read_all()
    root = package.xml[package.main_part() or ""]
    targets = {rel.get("Id"): package.resolve(owner, rel.get("Target", "")) for _, owner, rel in package.relationships() if owner == package.main_part()}
    parts = [package.xml[targets[e.get(f"{{{R}}}id")]] for e in root.iterfind(f"{MAIN}sheets/{MAIN}sheet")]
    if len(parts) != len(old.sheets):
        raise _Differs
    listed = strings_part(package, package.main_part() or "")
    found = _Checked([plain_text(item) for item in package.xml[listed].iter(f"{MAIN}si")] if listed else [])
    for number, (part, sheet_before) in enumerate(zip(parts, old.sheets)):
        found.sheet(number, part, sheet_before)
    found.rules = _rules(package, parts, old)
    if old.as_shown:
        for setting in root.iterfind(f"{MAIN}calcPr"):
            setting.set("fullPrecision", "0")
    found.charts = sum(one.charts for one in old.sheets) - sum(package.role(name) == "chart" for name in package.raw)
    _number_axes(package)
    # They say when this was done.
    for name in [n for n in package.raw if n.startswith("docProps/")]:
        package.remove_part(name)
    package.tidy()
    package.write(path)
    if found.other:
        found.other = _sure(path, found, old)
    _tell(found, old, report)


def _tell(found: _Checked, old: OldBook, report: Report) -> None:
    report.add(report.limits, "LibreOffice wrote this .xls file anew as .xlsx. Charts, shapes, colours and widths can look a little different: compare it with the source once.")
    if found.lost:
        report.add(report.to_review, f"{len(found.lost)} formulas could not be read. What they showed is now a typed value: {_some(found.lost)}.")
    if found.other:
        report.add(report.to_review, f"{len(found.other)} formulas show something else in LibreOffice than they did in the old file. Compare them with the source: {_some(found.other)}.")
    if found.empty:
        report.add(report.to_review, f"{len(found.empty)} cells held a text without any letters, and hold nothing now. Formulas that count texts can show something else: {_some(found.empty)}.")
    if found.rules:
        report.add(report.to_review, f"{found.rules} rules for colours or for what may be typed, or named values, could not be read and are gone.")
    if found.charts > 0:
        report.add(report.to_review, f"{found.charts} charts could not be read and are gone.")
    turned = sum(one.is_chart for one in old.sheets)
    if turned:
        report.add(report.to_review, f"{turned} sheets that were only a chart are now ordinary sheets with a chart on them.")


# --- the whole file ------------------------------------------------------------------------------------------


def _refuse_others(data: bytes) -> None:
    """Many programs write a web page or a plain list, and call it .xls."""
    start = data[:4096].replace(b"\0", b"").lstrip(b"\xef\xbb\xbf\xff\xfe \t\r\n").lower()
    if start.startswith(b"<"):
        raise Unsupported("this file is called .xls, but it is a web page or an XML file. Open it in Excel, save it as .xlsx and try again")
    if data[:1] == b"\x09" and data[1:2] in {b"\0", b"\2", b"\4", b"\x08"}:
        raise Unsupported("this workbook was saved by Excel 95 or older. Open it in Excel, save it as .xlsx and try again")
    raise Unsupported("this file is called .xls, but it is not an Excel workbook. It may be damaged, or a plain list like CSV. Open it in Excel, save it as .xlsx and try again")


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    data = source.read_bytes()
    if data[:4] == b"PK\3\4":  # .xlsx with the wrong name. The engine for .xlsx refuses anything else
        report.add(report.checked, "The file is called .xls, but it is an .xlsx file, and was read as one")
        sheet.run(source, target, finder, settings, report)
        return
    if data[:8] != MAGIC:
        _refuse_others(data)
    held = Container(data)
    old = read_book(held)
    if has_macros(held):
        report.add(report.hidden_parts, "Macros")
        report.add(report.to_review, "This workbook had macros. They were taken out, so buttons and functions that need them no longer work.")
    copy = safe_copy(held.read("workbook"))
    if copy.linked:
        report.add(report.to_review, f"{copy.linked} pictures stand in other files, and this one only says where. They are gone.")
    if copy.lost:
        report.add(report.to_review, f"{copy.lost} drawings with shapes, pictures or charts could not be read and are gone.")
    if copy.covered:
        report.add(report.to_review, f"{copy.covered} pictures are drawings like WMF or EMF, which can hold more files. They are covered, and cannot be kept.")
    if copy.plain_rows:
        report.add(report.to_review, "Many whole rows had a colour or format of their own. Only the cells that hold something still have it.")
    # Nothing else goes along: not the files that somebody put into the workbook, and not a second workbook for Excel 95.
    totals = {name.rpartition("/")[2].upper(): held.read(name) for name in held.names if re.fullmatch("_sx_db_cur/[0-9a-f]{4}", name) and held.has_stream(name)}
    given = write({"Workbook": copy.data, "_SX_DB_CUR": totals} if totals else {"Workbook": copy.data})
    with tempfile.TemporaryDirectory(prefix="anonymizit-") as folder:
        converted = _convert(given, Path(folder))
        try:
            _compare(converted, old, report)
        except (NotReadable, KeyError, ValueError) as error:
            raise _Differs from error
        # Every version of LibreOffice gives the same shifts this way. Two results with other shifts would say more than one.
        sheet.run(converted, target, finder, settings, report, hashlib.sha256(data).digest())
