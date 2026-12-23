"""What a workbook knows and does not show. Only elements that are known here stay."""

from __future__ import annotations

import re

from lxml import etree

from ..report import Report
from .ooxml import Package, R, S, local
from .sheet_read import MAIN, is_sheet_part

X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
_ROW_HEIGHTS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"

# The children of each root that stay. All others hold copies, names of people, or the traces of a program.
_KEPT = {
    "workbook": "workbookPr workbookProtection bookViews sheets definedNames calcPr",
    "worksheet": "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection autoFilter sortState mergeCells conditionalFormatting dataValidations hyperlinks"
                 " printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks ignoredErrors drawing picture tableParts extLst",
    "chartsheet": "sheetPr sheetViews sheetProtection pageMargins pageSetup headerFooter drawing picture",
    "styleSheet": "numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors",
    "table": "autoFilter sortState tableColumns tableStyleInfo",
    "sst": "si",
    "metadata": "metadataTypes futureMetadata cellMetadata",
}
# Small charts in a cell, and rules that newer programs keep apart.
_EXTENSIONS = {f"{{{X14}}}{n}" for n in ("conditionalFormattings", "dataValidations", "sparklineGroups")}
_ATTRIBUTES_OUT = {
    "codeName", "password", "algorithmName", "hashValue", "saltValue", "spinCount", "workbookPassword", "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount",
    "revisionsPassword", "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount", "tooltip", "comment", "description", "help", "statusBar", "customMenu", "shortcutKey",
    "vm", "uniqueName", "queryTableFieldId", "connectionId", "insertRow", "published", "ph", "display",
}
_HOLDS_TEXT = {"f", "v", "t", "formula", "formula1", "formula2", "definedName", "calculatedColumnFormula", "totalsRowFormula", "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter", "sqref"}


def _keep_known(root) -> None:
    kept = set(_KEPT[local(root)].split())
    for child in list(root):
        if not isinstance(child.tag, str) or not child.tag.startswith(MAIN) or local(child) not in kept:
            root.remove(child)


def _extensions(root) -> None:
    for extension in root.iterfind(f"{MAIN}extLst"):
        for one in list(extension):
            inside = [e for e in one if e.tag in _EXTENSIONS]
            if len(inside) != 1 or len(one) != 1:
                extension.remove(one)
        if not len(extension):
            root.remove(extension)


def _attributes(element) -> None:
    for key in list(element.attrib):
        name = etree.QName(key)
        if name.namespace in {None, R, "http://www.w3.org/XML/1998/namespace"}:
            if name.localname in _ATTRIBUTES_OUT:
                del element.attrib[key]
        elif not (name.namespace == _ROW_HEIGHTS and name.localname == "dyDescent"):
            del element.attrib[key]


def _is_dynamic_only(root) -> bool:
    """The note that a formula grows by itself. Anything else in this part belongs to linked data, like shares."""
    types = [e.get("name") for e in root.iter(f"{MAIN}metadataType")]
    return types == ["XLDAPR"]


def clean_structure(package: Package, report: Report) -> None:
    """Runs before the cells are read, so nothing that goes here is ever looked at."""
    dynamic = False
    for name in [n for n in package.xml if is_sheet_part(package, n)]:
        root = package.xml[name]
        kind = local(root)
        if kind not in _KEPT or (kind == "metadata" and not _is_dynamic_only(root)):
            package.remove_part(name)
            continue
        dynamic = dynamic or kind == "metadata"
        if kind != "metadata":
            _keep_known(root)
            _extensions(root)
        for element in list(root.iter()):
            if not isinstance(element.tag, str):
                parent = element.getparent()
                if parent is not None:
                    parent.remove(element)
                continue
            if local(element) in {"rPh", "phoneticPr", "extLst"} and element.getparent() is not None and element.getparent() is not root:
                element.getparent().remove(element)
                continue
            space = etree.QName(element).namespace
            if space not in {S, X14, XM} and kind != "metadata":
                element.getparent().remove(element)
                continue
            _attributes(element)
            element.tail = None
            if local(element) not in _HOLDS_TEXT:
                element.text = None
    for name in [n for n in package.xml if is_sheet_part(package, n)]:
        root = package.xml[name]
        if not dynamic:
            for cell in root.iter(f"{MAIN}c"):
                cell.attrib.pop("cm", None)
        for setup in root.iter(f"{MAIN}pageSetup"):
            setup.attrib.pop(f"{{{R}}}id", None)
        for filters in list(root.iter(f"{MAIN}filterColumn")):
            _filter(filters)
    report.add(report.hidden_parts, "Paths, passwords, scenarios, views of single people and other notes that Excel keeps behind the sheets")


def _filter(column) -> None:
    """A filter lists the values it shows. Its rows stay hidden without it."""
    values = [e.get("val", "") for e in column.iter(f"{MAIN}filter")]
    if any(local(e) in {"customFilter", "dynamicFilter", "top10", "dateGroupItem"} for e in column.iter()) or any(re.fullmatch(r"[\s\d.,$€£%()-]+", value) for value in values):
        column.getparent().remove(column)
