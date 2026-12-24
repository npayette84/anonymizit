"""The macros of a workbook: takes them out before anything else is read, and puts clean ones back at the end.

What ties them to the cells is here: names of sheets, tables and shapes, texts and amounts that stand in both, and buttons.
"""

from __future__ import annotations

import re
from collections import defaultdict
from collections.abc import Iterable, Iterator
from decimal import Decimal

from lxml import etree

from ..errors import Unsupported
from ..finders import Block, Finder
from ..report import Report
from ..settings import Settings
from ..sheets.formula import NotReadable
from ..sheets.plan import Plan, is_number
from . import cfb, vba_clean
from .ooxml import MACRO_WORKBOOK, MACROS, TYPES, WORKBOOK, A, Package, R, link_kind, local
from .sheet_read import MAIN, Workbook
from .sheet_text import Texts

_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
_VML = "{urn:schemas-microsoft-com:vml}"
_OLD_EXCEL = "{urn:schemas-microsoft-com:office:excel}"
_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
_LINK = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
_PART = "xl/vbaProject.bin"
_MAX_OLD_DRAWING = 10_000_000
_PIXEL = 9525  # the unit that new drawings count in

_LOST = (
    (re.compile(r"activeX", re.I), "ActiveX controls were taken out of the sheets. Macros that belong to them stay, and nothing starts them."),
    (re.compile(r"customUI", re.I), "Buttons that this file adds to the ribbon were taken out. Their macros stay."),
    (re.compile(r"vbaProjectSignature", re.I), "The digital signature of the macros is gone, because their text changed. Excel shows its usual warning for macros without one."),
)


def take(package: Package, finder: Finder, settings: Settings, report: Report) -> WorkbookMacros | None:
    """Runs first, while the file still knows which sheet a button belongs to. None when the result has no macros."""
    if package.type_of(package.main_part() or "") == MACRO_WORKBOOK and settings.macros == "remove":
        _set_type(package, package.main_part(), WORKBOOK)
    linked = {package.resolve(owner, rel.get("Target", "")) for _, owner, rel in package.relationships() if link_kind(rel) == "vbaProject" and rel.get("TargetMode") != "External"}
    found = [name for name in package.aside if name in linked or name.casefold().endswith("vbaproject.bin")]
    if not found:
        return None
    if len(found) == 1 and package.aside[found[0]][:8] == cfb.MAGIC and not cfb.read(package.aside[found[0]]):
        return None  # LibreOffice writes this into a workbook that has no macros
    if settings.macros == "remove":
        report.add(report.to_review, "The macros were taken out. Buttons and functions of your own that need them do not work any more.")
        return None
    if len(found) > 1:
        raise Unsupported("this file holds more than one set of macros")
    for pattern, line in _LOST:
        if any(pattern.search(name) for name in package.aside):
            report.add(report.to_review, line)
    return WorkbookMacros(package, found[0], finder, settings, report)


class WorkbookMacros:
    def __init__(self, package: Package, part: str, finder: Finder, settings: Settings, report: Report) -> None:
        self.package = package
        self._macros = vba_clean.Macros(package.aside[part], finder, settings, report)
        self._macros.file = package.name
        self._code_names = [(name, element.tag, element.get("codeName")) for name, root in package.xml.items() for element in root.iterfind("*") if local(element) in {"workbookPr", "sheetPr"} and element.get("codeName")]
        _keep_buttons(package, report)
        self._shapes, self._drawn = _shape_names(package)
        self._report = report
        self._buttons: list[tuple] = []

    def reserved(self) -> set[str]:
        return self._macros.taken()

    def blocks(self) -> Iterator[Block]:
        return self._macros.blocks()

    def settle(self, texts: Texts, pivots: Iterable[str] = ()) -> None:
        self._macros.outside = _Before(texts, {*self._shapes, *pivots})
        self._macros.settle()

    def rename(self, texts: Texts) -> None:
        """A function that somebody made has one name, in the macros and in the formulas of the cells."""
        self._macros.rename(texts.taken, texts.names)

    def keep_button(self, element) -> None:
        """What a shape starts when somebody clicks on it."""
        self._buttons.append((element, element.get("macro")))
        self._macros.started[element.get("macro")] = None

    def write(self, texts: Texts, workbook: Workbook, plan: Plan, pivots: dict[str, str] | None = None) -> None:
        self._macros.outside = _Cells(texts, self._shapes, pivots or {}, _typed_numbers(workbook, plan))
        self.package.raw[_PART] = self._macros.write()
        for name, tag, old in self._code_names:
            element = self.package.xml[name].find(tag) if name in self.package.xml else None
            if element is not None:
                element.set("codeName", self._macros.new.get(old.casefold(), old))
        for element, name in self._drawn:  # Excel only finds a shape by the name that its macros say
            element.set("name", name)
        for element, old in self._buttons:
            new = self._macros.started[old]
            element.set("macro", f"[0]!{new}" if new else "")
        lost = sum(not self._macros.started[old] for _, old in self._buttons)
        if lost:
            self._report.add(self._report.to_review, f"{lost} buttons or shapes do nothing any more, because their macro is not in this file.")
        main = self.package.main_part()
        _set_type(self.package, main, MACRO_WORKBOOK)
        _set_type(self.package, _PART, MACROS)
        _link(self.package, main, _LINK, f"/{_PART}")


class _Before(vba_clean.Outside):
    """The workbook as it was. The names of its sheets and the texts of its cells are read there, not here."""

    def __init__(self, texts: Texts, others: set[str]) -> None:
        super().__init__(texts.finder)
        self._texts = texts
        columns = (column for _, table in texts.workbook.tables for column in table.columns)
        self._names = {name.casefold() for name in (*(part.name for part in texts.workbook.parts), *texts.own_names(), *columns)} | others

    def name(self, text: str, call: str) -> str | None:
        return text if text.casefold() in self._names else None

    def holds(self, text: str) -> bool:
        return self._texts.holds(text)

    def word(self, text: str) -> str:
        return text if self.holds(text) else super().word(text)


class _Cells(vba_clean.Outside):
    def __init__(self, texts: Texts, shapes: dict[str, str], pivots: dict[str, str], numbers: dict[Decimal, Decimal]) -> None:
        super().__init__(texts.finder)
        self._texts, self._shapes, self._pivots, self._numbers = texts, shapes, pivots, numbers
        self._columns = {old: new for columns in texts.columns.values() for old, new in columns.items()}
        self._own = {name.casefold(): texts.names.get(name.casefold(), name) for name in texts.own_names()}

    def name(self, text: str, call: str) -> str | None:
        key = text.casefold()
        if call in {"shapes", "chartobjects", "buttons", "pictures", "drawingobjects", "textboxes", "rectangles", "ovals", "groupobjects"}:
            return self._shapes.get(key)
        if call == "pivottables":
            return self._pivots.get(key)
        if call == "listcolumns":
            return self._columns.get(key)
        if call in {"range", "names", "listobjects", "goto"} and key in self._own:
            return self._own[key]
        if key in self._texts.sheets:
            return self._texts.sheets[key]
        if key in self._own:
            return self._own[key]
        return None if self.holds(text) else self._pivots.get(key) or self._columns.get(key)

    def holds(self, text: str) -> bool:
        return self._texts.holds(text)

    def word(self, text: str) -> str:
        return self._texts.word(text)

    def formula(self, text: str) -> str | None:
        try:
            return self._texts.formula(text)
        except NotReadable:
            return None

    def number(self, value: Decimal) -> Decimal | None:
        return self._numbers.get(value)


def _typed_numbers(workbook: Workbook, plan: Plan) -> dict[Decimal, Decimal]:
    """What became of each typed number, where all cells that held it agree."""
    found: dict[Decimal, set[Decimal]] = defaultdict(set)
    for i, sheet in enumerate(workbook.book.sheets):
        for place, value in sheet.values.items():
            if is_number(value):
                old = Decimal(repr(value))
                new = plan.new.get((i, *place), old)
                found[abs(old)].add(-new if old < 0 else new)
    return {old: new for old, held in found.items() if len(held) == 1 and (new := next(iter(held))) >= 0}


# --- parts of the file ----------------------------------------------------------------------------------------------------


def _set_type(package: Package, name: str, kind: str) -> None:
    types = package.xml["[Content_Types].xml"]
    for entry in types:
        if local(entry) == "Override" and entry.get("PartName", "").lstrip("/").casefold() == name.casefold():
            entry.set("ContentType", kind)
            return
    etree.SubElement(types, f"{{{TYPES}}}Override", PartName=f"/{name}", ContentType=kind)


def _link(package: Package, owner: str, kind: str, target: str) -> str:
    """Points from one part to another, and gives back the name of that pointer."""
    name = package.rels_name(owner)
    if name not in package.xml:
        package.replace_part(name, f'<Relationships xmlns="{_RELS}"/>'.encode())
    root = package.xml[name]
    used = {rel.get("Id") for rel in root}
    number = 1
    while f"rId{number}" in used:
        number += 1
    etree.SubElement(root, f"{{{_RELS}}}Relationship", Id=f"rId{number}", Type=kind, Target=target)
    return f"rId{number}"


# --- buttons ------------------------------------------------------------------------------------------------------------------


def _keep_buttons(package: Package, report: Report) -> None:
    """A button is kept in an old kind of drawing that nobody here cleans. A plain shape with its text, its place and its macro takes over."""
    kept = lost = 0
    for name in [n for n in package.xml if n in package.raw and not n.endswith(".rels")]:
        root = package.xml[name]
        if local(root) == "wsDr":  # Excel keeps an invisible copy of each control here
            for child in [c for c in root if any(local(e) == "compatExt" for e in c.iter())]:
                root.remove(child)
    for _, owner, rel in list(package.relationships()):
        name = package.resolve(owner, rel.get("Target", ""))
        if link_kind(rel) != "vmlDrawing" or name not in package.aside or package.role(owner) != "worksheet" or owner not in package.xml:
            continue
        buttons, others = _old_buttons(package.aside[name])
        lost += others
        if buttons:
            drawing = _drawing_of(package, owner, rel.get("Id"))
            last = max((int(e.get("id")) for e in drawing.iter() if local(e) == "cNvPr" and re.fullmatch(r"\d{1,9}", e.get("id", ""), re.ASCII)), default=0)
            for number, button in enumerate(buttons, last + 1):
                drawing.append(_as_shape(button, number))
            kept += len(buttons)
    if kept:
        report.add(report.to_review, f"{kept} buttons are plain shapes now, with the same text.")
    if lost:
        report.add(report.to_review, f"{lost} lists, tick boxes and other form controls were taken out of the sheets.")


def _old_buttons(data: bytes) -> tuple[list[dict], int]:
    """The buttons of an old drawing, and how many other controls it holds."""
    if len(data) > _MAX_OLD_DRAWING:
        raise Unsupported("a drawing of this file is too large")
    root = etree.fromstring(data, etree.XMLParser(recover=True, resolve_entities=False, no_network=True, huge_tree=False))
    buttons, others = [], 0
    for shape in root.iter(f"{_VML}shape") if root is not None else ():
        settings = shape.find(f"{_OLD_EXCEL}ClientData")
        kind = settings.get("ObjectType", "") if settings is not None else ""
        if kind != "Button":
            others += kind not in {"", "Note", "Pict"}
            continue
        place = [int(n) for n in re.findall(r"\d{1,7}", settings.findtext(f"{_OLD_EXCEL}Anchor") or "")]
        if len(place) != 8:
            others += 1
            continue
        name = shape.get("id", "").replace("_x0020_", " ")
        name = f"Button {len(buttons) + 1}" if name.startswith("_x0000_") or not name else name
        text = " ".join(" ".join(box.itertext()) for box in shape.iter(f"{_VML}textbox"))
        buttons.append({"name": name, "text": " ".join(text.split()), "macro": (settings.findtext(f"{_OLD_EXCEL}FmlaMacro") or "").strip(), "place": place})
    return buttons, others


def _drawing_of(package: Package, sheet: str, old: str | None):
    """The drawing of a sheet, or a new one where the old one was."""
    root = package.xml[sheet]
    pointer = root.find(f"{MAIN}drawing")
    if pointer is not None:
        for _, owner, rel in package.relationships():
            target = package.resolve(owner, rel.get("Target", ""))
            if owner == sheet and rel.get("Id") == pointer.get(f"{{{R}}}id") and target in package.xml:
                return package.xml[target]
        root.remove(pointer)
    number = 1
    while f"xl/drawings/drawing{number}.xml" in package.raw:
        number += 1
    name = f"xl/drawings/drawing{number}.xml"
    package.replace_part(name, f'<xdr:wsDr xmlns:xdr="{_XDR}" xmlns:a="{A}"/>'.encode())
    _set_type(package, name, _DRAWING)
    pointer = etree.Element(f"{MAIN}drawing")
    pointer.set(f"{{{R}}}id", _link(package, sheet, f"{R}/drawing", f"/{name}"))
    before = next((e for e in root if local(e) == "legacyDrawing" and e.get(f"{{{R}}}id") == old), None)
    if before is not None:
        before.addprevious(pointer)
    else:
        root.append(pointer)
    return package.xml[name]


def _as_shape(button: dict, number: int):
    a, b, c, d, e, f, g, h = button["place"]
    corner = "<xdr:{0}><xdr:col>{1}</xdr:col><xdr:colOff>{2}</xdr:colOff><xdr:row>{3}</xdr:row><xdr:rowOff>{4}</xdr:rowOff></xdr:{0}>"
    shape = etree.fromstring(
        f'<xdr:twoCellAnchor xmlns:xdr="{_XDR}" xmlns:a="{A}">{corner.format("from", a, b * _PIXEL, c, d * _PIXEL)}{corner.format("to", e, f * _PIXEL, g, h * _PIXEL)}'
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{number}" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="F0F0F0"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></xdr:spPr>'
        '<xdr:txBody><a:bodyPr vertOverflow="clip" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1000"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t/></a:r></a:p></xdr:txBody></xdr:sp>'
        "<xdr:clientData/></xdr:twoCellAnchor>"
    )
    shape.find(f"{{{_XDR}}}sp").set("macro", button["macro"])
    next(shape.iter(f"{{{_XDR}}}cNvPr")).set("name", button["name"])
    next(shape.iter(f"{{{A}}}t")).text = button["text"]
    return shape


def _shape_names(package: Package) -> tuple[dict[str, str], list[tuple]]:
    """Shapes, charts and buttons lose their names in every file. Macros call them by these, so one old name gets one new name on all sheets."""
    out: dict[str, str] = {}
    drawn = []
    for root in package.xml.values():
        for element in root.iter():
            if local(element) == "cNvPr" and element.get("name"):
                drawn.append((element, out.setdefault(element.get("name").casefold(), f"Object {len(out) + 1}")))
    return out, drawn
