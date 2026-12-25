"""Charts of a workbook. They keep pointing to their cells, and the copies of those cells inside the chart are written anew."""

from __future__ import annotations

import re
from collections.abc import Callable

from lxml import etree

from ..report import Report
from ..settings import Settings
from ..sheets.book import At, Problem, Unknown, Values, text
from ..sheets.formula import Error, NotReadable, read
from ..sheets.plan import is_number
from .office import hide_chart_numbers
from .ooxml import CX, A, C, Package, drop, local
from .sheet_read import reads_elsewhere
from .sheet_text import Texts

_COPIES = {"numCache", "strCache", "multiLvlStrCache"}
_MAY_GO = {"tx", "cat", "val", "xVal", "yVal", "bubbleSize"}
_OF_PIVOT = {"pivotSource", "pivotFmts", "pivotOptions", "pivotOptions16"}
_MAX_POINTS = 50_000


def _cells(formula: str, values: Values) -> list[object] | None:
    try:
        found = values.value(read(formula), At(0, 1, 1))
        lists = found if isinstance(found, list) else [found]
        out = [item for one in lists for row in values.rows(one) for item in row]
    except (Unknown, Problem, NotReadable, RecursionError):
        return None
    return out if len(out) <= _MAX_POINTS else None


def _write_copy(copy, cells: list[object] | None) -> None:
    kind = local(copy)
    if cells is None or kind == "multiLvlStrCache":
        drop(copy)
        return
    for point in list(copy.iterfind(f"{{{C}}}pt")):
        copy.remove(point)
    count = copy.find(f"{{{C}}}ptCount")
    if count is None:
        count = etree.SubElement(copy, f"{{{C}}}ptCount")
    count.set("val", str(len(cells)))
    for i, value in enumerate(cells):
        if value is None or isinstance(value, Error) or (kind == "numCache" and not is_number(value)):
            continue
        point = etree.SubElement(copy, f"{{{C}}}pt", idx=str(i))
        etree.SubElement(point, f"{{{C}}}v").text = repr(float(value)) if kind == "numCache" else text(value)


def _write_new_copy(size, cells: list[object] | None) -> None:
    """The newer kinds of charts, like waterfall and treemap, keep their copies in another way."""
    levels = size.findall(f"{{{CX}}}lvl")
    if cells is None or len(levels) != 1:
        for level in levels:
            size.remove(level)
        return
    level = levels[0]
    level.attrib.pop("name", None)
    level.set("ptCount", str(len(cells)))
    for point in list(level):
        level.remove(point)
    for i, value in enumerate(cells):
        if value is None or isinstance(value, Error) or (local(size) == "numDim" and not is_number(value)):
            continue
        etree.SubElement(level, f"{{{CX}}}pt", idx=str(i)).text = repr(float(value)) if local(size) == "numDim" else text(value)


def write_charts(package: Package, values: Values, texts: Texts, settings: Settings, report: Report) -> None:
    for name, root in package.xml.items():
        if not package.type_of(name).endswith(("chart+xml", "chartex+xml")):
            continue
        for element in [e for e in root.iter() if local(e) in _OF_PIVOT]:
            # It names the file. The chart keeps pointing to the same cells.
            drop(element.getparent() if local(element.getparent()) == "ext" else element)
        for formula in list(root.iter(f"{{{C}}}f", f"{{{CX}}}f")):
            holder = formula.getparent()
            if reads_elsewhere(formula.text or "") or texts.workbook.uses_gone(formula.text or ""):  # cells of another file
                gone = holder.getparent() if local(holder.getparent()) in _MAY_GO else holder
                drop(gone)
                continue
            try:
                formula.text = texts.formula(formula.text or "")
                cells = _cells(formula.text, values)
            except NotReadable:
                formula.text, cells = "", None
            for copy in [e for e in holder if local(e) in _COPIES]:
                _write_copy(copy, cells)
            if local(holder) in {"numDim", "strDim"}:
                _write_new_copy(holder, cells)
            elif formula.tag == f"{{{CX}}}f":
                for shown in holder.iterfind(f"{{{CX}}}v"):
                    shown.text = text(cells[0]) if cells and not isinstance(cells[0], Error) else ""
        for copy in [e for e in root.iter() if local(e) in _COPIES and e.getparent().find(f"{{{C}}}f") is None]:
            drop(copy)  # nothing says which cells these come from
        if settings.hide_details:
            _without_real_numbers(root, report)


def forget_cells(root, formula: Callable[[str], str], settings: Settings, report: Report) -> None:
    """A chart or a drawing without any copy of a cell, for workbooks whose cells are not worked out here. Excel reads the cells again when it opens the file.

    formula gives back a formula with the new names of the sheets in it.
    """
    for element in [e for e in root.iter() if local(e) in _OF_PIVOT]:
        drop(element.getparent() if local(element.getparent()) == "ext" else element)
    for element in [e for e in root.iter() if local(e) == "externalData"]:  # the file it points to is gone
        drop(element)
    for place in [e for e in root.iter() if local(e) in {"f", "sqref"}]:
        holder = place.getparent()
        if reads_elsewhere(place.text or ""):
            drop(holder.getparent() if local(holder.getparent()) in _MAY_GO else holder)
            continue
        place.text = formula(place.text or "")
        for level in holder.findall(f"{{{CX}}}lvl"):
            holder.remove(level)
        for shown in holder.iterfind(f"{{{CX}}}v"):
            shown.text = ""
    for copy in [e for e in root.iter() if local(e).endswith("Cache")]:
        drop(copy)
    for shape in [e for e in root.iter() if isinstance(e.tag, str) and e.get("textlink")]:  # a text box that shows a cell
        shape.set("textlink", "" if reads_elsewhere(shape.get("textlink")) else formula(shape.get("textlink")))
        for shown in shape.iter(f"{{{A}}}t"):
            shown.text = ""
    for field in root.iter(f"{{{A}}}fld"):  # a label that shows a cell or a value
        for shown in field.iter(f"{{{A}}}t"):
            shown.text = ""
    if settings.hide_details:
        _without_real_numbers(root, report)


def _without_real_numbers(root, report: Report) -> None:
    """Numbers that are typed into the chart itself, and the ends of its axes."""
    typed = list(root.iter(f"{{{C}}}numLit"))
    if typed:
        copy = etree.Element("copy")
        for one in typed:
            place = one.getparent(), one.getparent().index(one)
            copy.append(one)
            hide_chart_numbers(copy)
            place[0].insert(place[1], one)
        report.add(report.to_review, "A chart has numbers of its own, not taken from cells. They now read as parts of the largest one.")
    for bars in list(root.iter(f"{{{C}}}errBars")):
        kind = bars.find(f"{{{C}}}errValType")
        if kind is None or kind.get("val") in {"fixedVal", "cust"}:
            drop(bars)
    for element in root.iter():
        if isinstance(element.tag, str) and element.tag.startswith(f"{{{CX}}}"):
            for key in ("max", "min", "majorUnit", "minorUnit", "underflow", "overflow"):
                element.attrib.pop(key, None)
    for element in root.iter():
        for code in [element.get("formatCode")] if element.get("formatCode") else [element.text] if local(element) == "formatCode" else []:
            if re.search(r"\"[^\"]*\w{2}[^\"]*\"|\\\w|\[[<>=]", code or ""):  # words or limits in it
                if local(element) == "formatCode":
                    element.text = "General"
                else:
                    element.set("formatCode", "General")
    for size in list(root.iter(f"{{{CX}}}binSize")):
        drop(size)
    for part in ("max", "min", "majorUnit", "minorUnit", "crossesAt", "intercept"):
        for setting in list(root.iter(f"{{{C}}}{part}")):
            drop(setting)
