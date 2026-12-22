"""What a Word or PowerPoint file knows and does not show: old wording, hidden text, field codes, form controls, names of things."""

from __future__ import annotations

import re

from lxml import etree

from ..report import Report
from .ooxml import P, W, W14, A, Package, drop, link_kind, local, unwrap

DEAD_LINK = "https://link-removed.invalid/"

CORE = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties '
    b'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" '
    b'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>'
)
APP = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>'
)

_CHANGED_AWAY = {f"{{{W}}}{n}" for n in ("del", "moveFrom")}
_CHANGED_IN = {f"{{{W}}}{n}" for n in ("ins", "moveTo")}
_CHANGE_MARKS = {
    f"{{{W}}}{n}"
    for n in (
        "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblPrExChange", "tcPrChange", "trPrChange", "tblGridChange", "numberingChange",
        "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd", "cellIns", "cellDel", "cellMerge",
        "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd",
    )
}
_SETTINGS_OUT = {"rsids", "docVars", "attachedTemplate", "mailMerge", "docId", "trackRevisions", "saveThroughXslt", "hdrShapeDefaults"}

# Elements that hold words, names or copies nobody sees on the page. Without them the page looks the same.
_NOTES = {
    "signatureline", "fldData", "ffData", "tblCaption", "tblDescription", "smartTagPr", "customXmlPr", "custDataLst", "permStart", "permEnd",
    "commentRangeStart", "commentRangeEnd", "commentReference", "annotationRef", "custClrLst", "dataBinding",
}
# Attributes of the same sort. gfxdata is a whole second copy of a drawing.
_NOTE_ATTRIBUTES = {"tooltip", "docLocation", "gfxdata", "href", "matchingName", "paraId", "textId"}
_OLD_DRAWING = "{urn:schemas-microsoft-com:"
_THEME_NAMES = {f"{{{A}}}{n}" for n in ("theme", "clrScheme", "fontScheme", "fmtScheme")}


def clean_properties(package: Package, report: Report) -> None:
    for name in package.raw:
        kind = package.type_of(name)
        if kind.endswith("core-properties+xml"):
            package.replace_part(name, CORE)
        elif kind.endswith("extended-properties+xml"):
            package.replace_part(name, APP)
    report.add(report.hidden_parts, "Author, company, dates and other file properties")


def accept_changes(package: Package, report: Report) -> None:
    count = 0
    for name, root in package.xml.items():
        if not name.startswith("word/"):
            continue
        for row in [r for r in root.iter(f"{{{W}}}tr") if r.find(f"{{{W}}}trPr/{{{W}}}del") is not None]:
            drop(row)
            count += 1
        for cell in [c for c in root.iter(f"{{{W}}}tc") if c.find(f"{{{W}}}tcPr/{{{W}}}cellDel") is not None]:
            # The cell stays, because its row counts on it. What it said goes.
            for child in list(cell)[1:]:
                cell.remove(child)
            etree.SubElement(cell, f"{{{W}}}p")
            count += 1
        for element in [e for e in root.iter() if isinstance(e.tag, str)]:
            if element.tag in _CHANGED_AWAY or element.tag in _CHANGE_MARKS:
                drop(element)
                count += 1
            elif element.tag in _CHANGED_IN:
                unwrap(element)
                count += 1
    if count:
        report.add(report.hidden_parts, "Tracked changes: accepted, and the old wording deleted")


# --- hidden text ---------------------------------------------------------------------------------------


def _switch(properties, name: str) -> bool | None:
    """On, off or not said."""
    found = properties.find(f"{{{W}}}{name}") if properties is not None else None
    return None if found is None else found.get(f"{{{W}}}val", "1") not in {"0", "false", "off"}


def _hiding_styles(package: Package) -> set[str]:
    """Styles that hide their text, also through the style they are based on."""
    says, parent = {}, {}
    for name, root in package.xml.items():
        if name.startswith("word/"):
            for style in root.iter(f"{{{W}}}style"):
                key = style.get(f"{{{W}}}styleId")
                says[key] = _switch(style.find(f"{{{W}}}rPr"), "vanish")
                based = style.find(f"{{{W}}}basedOn")
                parent[key] = based.get(f"{{{W}}}val") if based is not None else None

    def hides(key) -> bool:
        seen = set()
        while key in says and key not in seen:
            if says[key] is not None:
                return says[key]
            seen.add(key)
            key = parent[key]
        return False

    return {key for key in says if hides(key)}


def drop_hidden_text(package: Package, report: Report) -> None:
    hiding = _hiding_styles(package)
    for name, root in package.xml.items():
        if not name.startswith("word/"):
            continue
        for run in list(root.iter(f"{{{W}}}r")):
            own = _switch(run.find(f"{{{W}}}rPr"), "vanish")
            if own is None and hiding:
                paragraph = next(run.iterancestors(f"{{{W}}}p"), None)
                outer = paragraph.find(f"{{{W}}}pPr/{{{W}}}pStyle") if paragraph is not None else None
                inner = run.find(f"{{{W}}}rPr/{{{W}}}rStyle")
                # Word takes a switch that is set in both places as switched back.
                own = (outer is not None and outer.get(f"{{{W}}}val") in hiding) != (inner is not None and inner.get(f"{{{W}}}val") in hiding)
            if own:
                drop(run)
                report.add(report.hidden_parts, "Hidden text")


def count_hidden_slides(package: Package, report: Report) -> None:
    slides = sum(root.tag == f"{{{P}}}sld" and root.get("show") in {"0", "false"} for root in package.xml.values())
    shapes = sum(local(e) == "cNvPr" and e.get("hidden") in {"1", "true"} for name, root in package.xml.items() if name.startswith("ppt/slides/") for e in root.iter())
    if slides or shapes:
        report.add(report.to_review, f"Hidden slides and shapes are cleaned like the others, and they are still in the file: {slides} slides, {shapes} shapes.")


# --- fields and form controls ----------------------------------------------------------------------------

# Codes that only count or point inside the document. All others become the text they show.
_SAFE_FIELD = re.compile(
    r"\s*(?:(?:PAGE|NUMPAGES|SECTION|SECTIONPAGES)"
    r"|TOC(?:\s+\\[a-z](?:\s+\"[\d-]*\")?)*"
    r"|SEQ\s+(?:Figure|Table|Tableau|Equation|[ÉE]quation|Annexe|Appendix)"
    r"|(?:PAGEREF|REF|NOTEREF)\s+_(?:Toc|Ref)\d+"
    r"|HYPERLINK\s+\\l\s+\"_(?:Toc|Ref)\d+\")"
    r"(?:\s+\\(?:[a-z]|\*\s*(?:MERGEFORMAT|ARABIC|ROMAN|ALPHABETIC)|#\s*\"?0+\"?))*\s*",
    re.I,
)


class _Field:
    def __init__(self) -> None:
        self.code, self.marks, self.inside, self.showing, self.nested = "", [], [], False, False

    def end(self) -> list:
        """What has to go: the marks and the code of an unsafe field, and text that stood where a code belongs."""
        safe = not self.nested and _SAFE_FIELD.fullmatch(self.code)
        return self.inside if safe else self.marks + self.inside


def drop_fields(package: Package, report: Report) -> None:
    found = False
    for name, root in package.xml.items():
        if not name.startswith("word/"):
            continue
        for simple in list(root.iter(f"{{{W}}}fldSimple")):
            if not _SAFE_FIELD.fullmatch(simple.get(f"{{{W}}}instr", "")):
                unwrap(simple)
                found = True
        gone, open_fields = [], []
        for element in root.iter(f"{{{W}}}fldChar", f"{{{W}}}instrText", f"{{{W}}}t", f"{{{W}}}drawing", f"{{{W}}}pict", f"{{{W}}}object"):
            kind = local(element)
            step = element.get(f"{{{W}}}fldCharType") if kind == "fldChar" else None
            if step == "begin":
                for outer in open_fields:
                    outer.nested = outer.nested or not outer.showing
                open_fields.append(_Field())
            if kind == "instrText" and not open_fields:
                gone.append(element)
                continue
            if not open_fields:
                continue
            field = open_fields[-1]
            if kind in {"fldChar", "instrText"}:
                field.marks.append(element)
                field.code += element.text or "" if kind == "instrText" else ""
                field.showing = field.showing or step == "separate"
            elif not all(f.showing for f in open_fields):
                field.inside.append(element)
            if step == "end":
                gone += open_fields.pop().end()
        for field in open_fields:  # one that never ends
            gone += field.marks + field.inside
        for element in gone:
            drop(element)
        found = found or bool(gone)
    if found:
        report.add(report.hidden_parts, "Field codes, such as links and index entries: what they show is now plain text")


def drop_controls(package: Package, report: Report) -> None:
    """Content controls hold a title, a tag and the whole list of choices. What they show becomes part of the page."""
    count = 0
    for name, root in package.xml.items():
        if not name.startswith("word/"):
            continue
        for control in list(root.iter(f"{{{W}}}sdt")):
            for child in list(control):
                if local(child) == "sdtContent":
                    unwrap(child)
                else:
                    drop(child)
            unwrap(control)
            count += 1
        for tag in list(root.iter(f"{{{W}}}smartTag", f"{{{W}}}customXml")):
            for child in [c for c in tag if local(c) in _NOTES]:
                drop(child)
            unwrap(tag)
    if count:
        report.add(report.hidden_parts, "Form fields and controls: what they show is now plain text")


# --- names and notes ---------------------------------------------------------------------------------------


def drop_notes(package: Package, report: Report) -> None:
    for name, root in package.xml.items():
        if name.endswith(".rels"):
            continue
        for element in list(root.iter()):
            if not isinstance(element.tag, str):
                drop(element)
                continue
            kind = local(element)
            if kind in _NOTES:
                drop(element)
            elif kind == "extLst":
                # Room for anything a program wants to add. Only the pointer from a diagram to its drawing is needed.
                for child in list(element):
                    if not any(local(e) == "dataModelExt" for e in child.iter()):
                        drop(child)
                if not len(element):
                    drop(element)
            else:
                for key in list(element.attrib):
                    short = etree.QName(key).localname
                    if short in _NOTE_ATTRIBUTES and (short not in {"paraId", "textId"} or key.startswith(f"{{{W14}}}")) or short.startswith("rsid") and key.startswith(f"{{{W}}}"):
                        del element.attrib[key]
    root = package.xml.get("word/settings.xml")
    for element in [e for e in root if local(e) in _SETTINGS_OUT] if root is not None else []:
        drop(element)
    report.add(report.hidden_parts, "Tooltips, descriptions of tables, signature lines and notes that programs add")


def rename_things(package: Package) -> None:
    """Shapes, bookmarks, themes and the author's own styles have names people give them. They get a number instead."""
    marks: dict[str, str] = {}
    styles: dict[str, str] = {}

    def mark(name: str) -> str:
        return name if re.fullmatch(r"_(?:Toc|Ref|Hlk)\d+|_GoBack|_top", name) else marks.setdefault(name, f"mark{len(marks) + 1}")

    for root in package.xml.values():
        for element in root.iter():
            kind = local(element)
            if kind in {"cNvPr", "docPr"} and "name" in element.attrib:
                element.set("name", f"Object {element.get('id', '')}".strip())
            elif element.tag == f"{{{W}}}bookmarkStart":
                element.set(f"{{{W}}}name", mark(element.get(f"{{{W}}}name", "")))
            elif element.tag == f"{{{W}}}hyperlink" and element.get(f"{{{W}}}anchor"):
                element.set(f"{{{W}}}anchor", mark(element.get(f"{{{W}}}anchor")))
            elif element.tag in _THEME_NAMES:
                element.set("name", "Theme")
            elif "styleName" in element.attrib:
                element.set("styleName", "Table style")
            elif isinstance(element.tag, str) and element.tag.startswith(_OLD_DRAWING) and not element.get("id", "_x0000_").startswith("_x0000_"):
                del element.attrib["id"]
            elif element.tag == f"{{{W}}}style" and element.get(f"{{{W}}}customStyle") in {"1", "true", "on"}:
                key = element.get(f"{{{W}}}styleId", "")
                new = styles.setdefault(key, f"Style{len(styles) + 1}")
                element.set(f"{{{W}}}styleId", new)
                for child in list(element):
                    if local(child) == "name":
                        child.set(f"{{{W}}}val", f"Style {new[5:]}")
                    elif local(child) == "aliases":
                        drop(child)
    if not styles:
        return
    places = {f"{{{W}}}{n}" for n in ("pStyle", "rStyle", "tblStyle", "basedOn", "next", "link", "numStyleLink", "styleLink", "clickAndTypeStyle", "defaultTableStyle")}
    for root in package.xml.values():
        for element in root.iter(*places):
            element.set(f"{{{W}}}val", styles.get(element.get(f"{{{W}}}val"), element.get(f"{{{W}}}val", "")))


def clean_links(package: Package, report: Report) -> None:
    count = 0
    for _, _, rel in list(package.relationships()):
        if rel.get("TargetMode") != "External":
            continue
        if link_kind(rel) == "attachedTemplate":
            rel.getparent().remove(rel)
        else:
            rel.set("Target", DEAD_LINK)
            count += 1
    if count:
        report.add(report.hidden_parts, f"{count} link addresses behind text and pictures")
