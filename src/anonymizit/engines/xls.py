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
from ..sheets.formula import Error, NotReadable, address, read_address
from . import sheet
from .ole import MAGIC, Container
from .ooxml import C, Package, R
from .sheet_read import MAIN, plain_text, strings_part
from .xls_read import OldBook, OldSheet, Place, has_macros, read_book

TIMEOUT = 600  # seconds. A large file needs one or two minutes on a slow computer
_ON_A_MAC = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
_NOT_IN_XML = re.compile("[^\t\n\r\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")
# LibreOffice has these, and Excel does not know them.
_ONLY_THERE = re.compile(r"#NAME!|(?<![\w.])(?:DDE|TABLE|MULTIPLE\.OPERATIONS)\(")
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


def _program() -> str:
    found = shutil.which("soffice") or shutil.which("libreoffice") or (_ON_A_MAC if os.access(_ON_A_MAC, os.X_OK) else None)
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


def _alike(new: object, old: object) -> bool:
    if isinstance(old, bool):
        old = float(old)
    if isinstance(new, float) and isinstance(old, float):
        return abs(new - old) <= 1e-9 * max(abs(new), abs(old))
    if isinstance(old, str):
        return _NOT_IN_XML.sub("", new or "")[:_LONGEST] == _NOT_IN_XML.sub("", old)[:_LONGEST] if isinstance(new, str | None) else False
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
        held.text = _NOT_IN_XML.sub("", value)
    else:
        held.text = repr(value).removesuffix(".0")


def _excel_text(text: str | None) -> str | None:
    """LibreOffice writes ~ between two areas that Excel joins with a comma. None for a formula that it could not read."""
    if not text or _ONLY_THERE.search(text):
        return None
    return re.sub(r"\"[^\"]*\"|'[^']*'|~", lambda m: "," if m[0] == "~" else m[0], text)


def _places(number: int, places) -> list[str]:
    return [f"sheet {number}, {address(*place)}" for place in sorted(places)]


def _some(places: list[str]) -> str:
    return "; ".join(places[:_SHOWN]) + (f" and {len(places) - _SHOWN} more places" if len(places) > _SHOWN else "")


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
        self.empty: list[str] = []
        self.lost: list[str] = []
        self.other: list[str] = []
        self.charts = 0  # how many are missing

    def sheet(self, number: int, root, old: OldSheet) -> None:
        cells = {read_address(cell.get("r", "")): cell for cell in root.iterfind(f"{MAIN}sheetData/{MAIN}row/{MAIN}c")}
        _what_ifs(cells, old)
        _freeze(root, old)
        self.empty += _places(number, [place for place, value in old.typed.items() if value == ""])
        for place, value in old.typed.items():
            if value != "":
                self._typed(cells.get(place), value)
        lost, other = [], []
        for place, value in old.results.items():
            if place not in cells:
                raise _Differs
            now = _shown(cells[place], self.strings)
            if not self._formula(cells[place], old, place):
                lost.append(place)
            elif value is not None and not isinstance(value, Error) and now != Error("#NAME?") and not _alike(now, value):
                other.append(place)
            if value is not None:
                _show(cells[place], value)
        self.lost += _places(number, lost)
        self.other += _places(number, other)

    def _typed(self, cell, value: object) -> None:
        if cell is None or not _alike(_shown(cell, self.strings), value):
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
        if written.text is None:
            cell.remove(written)
        return written.text is not None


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
    for number, (part, sheet_before) in enumerate(zip(parts, old.sheets), 1):
        found.sheet(number, part, sheet_before)
    for element in [e for part in (root, *parts) for e in part.iter(f"{MAIN}definedName", f"{MAIN}formula", f"{MAIN}formula1", f"{MAIN}formula2")]:
        if element.text:
            element.text = _excel_text(element.text) or (None if element.tag == f"{MAIN}definedName" else "#REF!")
    if old.as_shown:
        for setting in root.iterfind(f"{MAIN}calcPr"):
            setting.set("fullPrecision", "0")
    # A formula with the time, a random number or another file in it cannot give the same result again, and neither can those that read it.
    moving = any(e.get("aca") in {"1", "true"} for part in parts for e in part.iter(f"{MAIN}f")) or any("externalLinks/" in name for name in package.raw)
    if moving or found.lost:
        found.other.clear()
    found.charts = sum(one.charts for one in old.sheets) - sum(package.role(name) == "chart" for name in package.raw)
    _tell(found, old, report)
    _number_axes(package)
    # They say when this was done.
    for name in [n for n in package.raw if n.startswith("docProps/")]:
        package.remove_part(name)
    package.tidy()
    package.write(path)


def _tell(found: _Checked, old: OldBook, report: Report) -> None:
    report.add(report.limits, "LibreOffice wrote this .xls file anew as .xlsx. Charts, shapes, colours and widths can look a little different: compare it with the source once.")
    if found.lost:
        report.add(report.to_review, f"{len(found.lost)} formulas could not be read. What they showed is now a typed value: {_some(found.lost)}.")
    if found.other:
        report.add(report.to_review, f"{len(found.other)} formulas show something else in LibreOffice than they did in the old file. Compare them with the source: {_some(found.other)}.")
    if found.empty:
        report.add(report.to_review, f"{len(found.empty)} cells held a text without any letters, and hold nothing now. Formulas that count texts can show something else: {_some(found.empty)}.")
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
    with tempfile.TemporaryDirectory(prefix="anonymizit-") as folder:
        converted = _convert(data, Path(folder))
        try:
            _compare(converted, old, report)
        except (NotReadable, KeyError, ValueError) as error:
            raise _Differs from error
        # Every version of LibreOffice gives the same shifts this way. Two results with other shifts would say more than one.
        sheet.run(converted, target, finder, settings, report, hashlib.sha256(data).digest())
