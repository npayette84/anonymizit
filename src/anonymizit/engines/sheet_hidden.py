"""What a workbook knows and does not show. Only elements that are known here stay."""

from __future__ import annotations

import re

from lxml import etree

from ..report import Report
from .ooxml import Package, R, S, drop, local
from .sheet_read import MAIN, by_kind, day_or_text, is_sheet_part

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
# Settings of the format. An attribute with any other name goes, because nobody here knows what it can hold.
_SETTINGS = set(
    """date1904 defaultThemeVersion showObjects lockStructure lockWindows visibility minimized showHorizontalScroll showVerticalScroll showSheetTabs xWindow yWindow windowWidth windowHeight tabRatio
    firstSheet activeTab autoFilterDateGrouping sheetId state localSheetId hidden function xlm calcMode fullCalcOnLoad refMode iterate iterateCount iterateDelta fullPrecision
    syncHorizontal syncVertical syncRef transitionEvaluation transitionEntry filterMode enableFormatConditionsCalculation auto indexed rgb theme tint applyStyles summaryBelow summaryRight showOutlineSymbols
    autoPageBreaks fitToPage ref windowProtection showFormulas showGridLines showRowColHeaders showZeros rightToLeft tabSelected showRuler defaultGridColor showWhiteSpace view topLeftCell colorId
    zoomScale zoomScaleNormal zoomScaleSheetLayoutView zoomScalePageLayoutView workbookViewId zoomToFit xSplit ySplit activePane pane activeCell activeCellId sqref baseColWidth defaultColWidth
    defaultRowHeight customHeight zeroHeight thickTop thickBottom thickBot outlineLevelRow outlineLevelCol min max width style bestFit customWidth outlineLevel collapsed r spans s customFormat ht t cm aca
    dt2D dtr del1 del2 r1 r2 ca si bx sheet objects scenarios formatCells formatColumns formatRows insertColumns insertRows insertHyperlinks deleteColumns deleteRows selectLockedCells sort autoFilter
    pivotTables selectUnlockedCells content colId hiddenButton showButton blank calendarType iconSet iconId dxfId cellColor columnSort caseSensitive sortMethod descending sortBy count pivot type priority
    stopIfTrue aboveAverage percent bottom operator timePeriod rank stdDev equalAverage id gte minLength maxLength showValue border gradient reverse custom direction axisPosition
    negativeBarColorSameAsPositive negativeBarBorderColorSameAsPositive disablePrompts errorStyle imeMode allowBlank showDropDown showInputMessage showErrorMessage horizontalCentered verticalCentered
    headings gridLines gridLinesSet left right top bottom header footer paperSize scale firstPageNumber fitToWidth fitToHeight pageOrder orientation usePrinterDefaults blackAndWhite draft cellComments
    useFirstPageNumber errors horizontalDpi verticalDpi copies paperHeight paperWidth differentOddEven differentFirst scaleWithDoc alignWithMargins man manualBreakCount evalError twoDigitTextYear
    numberStoredAsText formula formulaRange unlockedFormula emptyCellReference listDataValidation calculatedColumn numFmtId patternType degree diagonalUp diagonalDown outline fontId fillId borderId xfId
    quotePrefix applyNumberFormat applyFont applyFill applyBorder applyAlignment applyProtection horizontal vertical textRotation wrapText indent relativeIndent justifyLastLine shrinkToFit readingOrder
    locked builtinId iLevel customBuiltin table size position headerRowCount insertRowShift totalsRowCount totalsRowShown headerRowDxfId dataDxfId totalsRowDxfId headerRowBorderDxfId tableBorderDxfId
    totalsRowBorderDxfId totalsRowFunction array showFirstColumn showLastColumn showRowStripes showColumnStripes uniqueCount lineWeight dateAxis displayEmptyCellsAs markers high low first last negative
    displayXAxis displayHidden minAxisType maxAxisType dyDescent""".split()
)
# These can hold words, and each of them is read and cleaned later.
WORDS = {"name", "displayName", "totalsRowLabel", "prompt", "promptTitle", "error", "errorTitle", "text", "val", "formatCode", "location", "defaultTableStyle", "defaultPivotStyle", "uri", "space"}
_PLACE = r"\$?[A-Z]{0,3}\$?\d{0,7}"
SETTING = re.compile(rf"-?\d*\.?\d+(?:[eE][-+]?\d+)?|[a-z][A-Za-z0-9]*|\d[A-Z][A-Za-z]*|[0-9A-Fa-f]{{6,8}}|{_PLACE}(?::{_PLACE})?|\{{[0-9A-Fa-f-]+\}}")
_XML = "http://www.w3.org/XML/1998/namespace"
_ERROR = re.compile(r"#[A-Z/0-9_]+[!?]?")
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
    for key, value in list(element.attrib.items()):
        name = etree.QName(key)
        known = name.localname in WORDS or (name.localname in _SETTINGS and all(SETTING.fullmatch(word) for word in value.split()))
        if name.namespace == R or (known and name.namespace in {None, _XML}) or (name.namespace == _ROW_HEIGHTS and name.localname == "dyDescent" and known):
            continue
        del element.attrib[key]


def _one_content(cell) -> None:
    """A cell shows one thing. A second one is a leftover that no program shows."""
    kind = cell.get("t", "n")
    wanted = {"f", "is"} if kind == "inlineStr" else {"f", "v"}
    seen: set[str] = set()
    for child in list(cell):
        name = local(child)
        if name not in wanted or name in seen:
            cell.remove(child)
        seen.add(name)
    held = cell.find(f"{MAIN}v")
    if held is not None and kind == "b":
        held.text = "1" if (held.text or "").strip() in {"1", "true"} else "0"
    if held is not None and kind == "e" and not _ERROR.fullmatch(held.text or ""):
        held.text = "#N/A"
    if held is not None and kind == "d" and not isinstance(day_or_text(held.text or "", False), float | int):
        cell.set("t", "str")  # no date, so it is read like any other text


def _drop_unread(package: Package) -> None:
    """Sheets that the workbook does not list, and second lists of texts. Excel shows none of them."""
    main = package.main_part() or ""
    listed = {e.get(f"{{{R}}}id") for e in package.xml[main].iterfind(f"{MAIN}sheets/{MAIN}sheet")}
    sheets = {package.resolve(owner, rel.get("Target", "")) for _, owner, rel in package.relationships() if owner == main and rel.get("Id") in listed}
    single = {kind: by_kind(package, main, kind) for kind in ("sharedStrings", "styles")}
    for name in list(package.xml):
        role = package.role(name)
        if (role in {"worksheet", "chartsheet"} and name not in sheets) or (role in single and name != single[role]):
            package.remove_part(name)
    package.tidy()
    package.drop_unreachable()


def _names_of_slicers(root) -> None:
    """Excel gives each slicer a name of its own, with the head of its column in it. It stands for no cell, and the slicers go."""
    for name in list(root.iterfind(f"{MAIN}definedNames/{MAIN}definedName")):
        if re.match(r"Slicer_|NativeTimeline_", name.get("name", ""), re.I) and (name.text or "#").lstrip("= ").startswith("#"):
            drop(name)
    for names in root.findall(f"{MAIN}definedNames"):
        if not len(names):
            root.remove(names)


def _use_of_metadata(root) -> None:
    """The one kind that stays says the same in every workbook, so it is written anew."""
    for child in list(root):
        root.remove(child)
    root.attrib.clear()
    new = etree.fromstring(
        f'<metadata xmlns="{S}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1"'
        ' pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>'
        '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'
    )
    root.extend(list(new))


def _is_dynamic_only(root) -> bool:
    """The note that a formula grows by itself. Anything else in this part belongs to linked data, like shares."""
    types = [e.get("name") for e in root.iter(f"{MAIN}metadataType")]
    return types == ["XLDAPR"]


def clean_structure(package: Package, report: Report) -> None:
    """Runs before the cells are read, so nothing that goes here is ever looked at."""
    _drop_unread(package)
    dynamic = False
    for name in [n for n in package.xml if is_sheet_part(package, n)]:
        root = package.xml[name]
        kind = local(root)
        if kind not in _KEPT or (kind == "metadata" and not _is_dynamic_only(root)):
            package.remove_part(name)
            continue
        dynamic = dynamic or kind == "metadata"
        if kind == "metadata":
            _use_of_metadata(root)
            continue
        _keep_known(root)
        if kind == "workbook":
            _names_of_slicers(root)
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
            if space not in {S, X14, XM}:
                element.getparent().remove(element)
                continue
            _attributes(element)
            element.tail = None
            if local(element) not in _HOLDS_TEXT:
                element.text = None
            if element.tag == f"{MAIN}c":
                _one_content(element)
            if local(element) == "sparklineGroup":  # the ends of its axis were amounts
                for end in ("minAxisType", "maxAxisType"):
                    if element.get(end) == "custom":
                        element.set(end, "individual")
    for name in [n for n in package.xml if is_sheet_part(package, n)]:
        root = package.xml[name]
        if not dynamic:
            for cell in root.iter(f"{MAIN}c"):
                cell.attrib.pop("cm", None)
        else:
            for cell in root.iter(f"{MAIN}c"):
                if "cm" in cell.attrib:
                    cell.set("cm", "1")
        etree.cleanup_namespaces(root, keep_ns_prefixes=["r"])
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
