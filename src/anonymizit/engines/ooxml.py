"""The file format behind Word, PowerPoint and Excel: a zip of XML parts that point to one another.

What a part is gets decided by its declared type. Types that are known and can be cleaned stay. Everything else goes.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from collections import defaultdict
from pathlib import Path

from lxml import etree

from ..errors import Unsupported
from ..report import Report

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

MAX_UNPACKED = 1_000_000_000
MAX_XML = 40_000_000  # a long book is far below this, and lxml needs up to a hundred times as much memory

_OFFICE = "application/vnd.openxmlformats-officedocument."
_WORD = "document.main header footer footnotes endnotes settings webSettings styles numbering fontTable".split()
_SLIDES = "presentation.main slide slideLayout slideMaster notesSlide notesMaster handoutMaster presProps viewProps tableStyles".split()
_DRAWING = "chart chartshapes diagramData diagramLayout diagramStyle diagramColors".split()
ALLOWED = {
    *(f"{_OFFICE}wordprocessingml.{n}+xml" for n in _WORD),
    *(f"{_OFFICE}presentationml.{n}+xml" for n in _SLIDES),
    *(f"{_OFFICE}drawingml.{n}+xml" for n in _DRAWING),
    f"{_OFFICE}theme+xml",
    f"{_OFFICE}themeOverride+xml",
    f"{_OFFICE}extended-properties+xml",
    f"{_OFFICE}vmlDrawing",
    "application/vnd.ms-word.stylesWithEffects+xml",
    "application/vnd.ms-office.chartex+xml",
    "application/vnd.ms-office.chartstyle+xml",
    "application/vnd.ms-office.chartcolorstyle+xml",
    "application/vnd.ms-office.drawingml.diagramDrawing+xml",
    "application/vnd.openxmlformats-package.core-properties+xml",
    "application/vnd.openxmlformats-package.relationships+xml",
}
# Workbooks only. A sheet inside another kind of file would not be cleaned, so there it goes.
_SHEETS = "sheet.main template.main worksheet chartsheet styles sharedStrings table sheetMetadata pivotTable pivotCacheDefinition".split()
ALLOWED_IN_WORKBOOKS = {
    *(f"{_OFFICE}spreadsheetml.{n}+xml" for n in _SHEETS),
    f"{_OFFICE}drawing+xml",
    *(kind for kind in ALLOWED if "wordprocessingml" not in kind and "presentationml" not in kind and "vmlDrawing" not in kind),
}
# Workbooks with macros. The macros themselves are no XML: they are put aside, and sheet_macros.py cleans them.
MACROS = "application/vnd.ms-office.vbaProject"
MACRO_WORKBOOK = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
WORKBOOK = f"{_OFFICE}spreadsheetml.sheet.main+xml"
# Diagram recipes hold rules for shapes, no words of the author.
RECIPES = {f"{_OFFICE}drawingml.{n}+xml" for n in ("diagramLayout", "diagramStyle", "diagramColors")}

_REFUSED_NAMES = (
    (re.compile(r"vbaProject|vbaData", re.I), "macros"),
    (re.compile(r"(?:^|/)activeX/", re.I), "ActiveX controls"),
    (re.compile(r"^xl/(?:macrosheets|dialogsheets|intlmacrosheets)/", re.I), "a macro sheet"),
    (re.compile(r"\.(?:mp4|m4v|mov|wmv|avi|mpe?g|webm|mkv|3gp|asf|m?ts|flv|mp3|m4a|wav|wma|aac|flac|ogg|oga|opus|aiff?|au|midi?)$", re.I), "a video or sound file"),
)
_REFUSED_TYPES = re.compile(r"^(?:video|audio)/", re.I)
_MACRO_SHEETS = re.compile(r"macrosheet|dialogsheet", re.I)
_LEFT_OUT_OF_MACROS = {"macros", "ActiveX controls"}  # a workbook with macros is read all the same, and these are cleaned or taken out
_REFUSED_LINKS = {"video", "audio", "media"}

# What the parts that go are called in the report. The first match counts.
_GONE = (
    (re.compile(r"comments|people|[aA]uthors|xl/persons/", re.I), "Comments and who wrote them"),
    (re.compile(r"xl/externalLinks/|externalLink\+xml", re.I), "Links to other files, with the copies of their cells"),
    (re.compile(r"xl/pivot|pivotTable\+xml|pivotCache", re.I), "The copies of their source that pivot tables keep"),
    (re.compile(r"xl/(?:connections|queryTables|model|xmlMaps|volatileDependencies|revisions|richData)|queryTable\+xml|connections\+xml", re.I), "Queries, connections, data models and older versions"),
    (re.compile(r"xl/(?:slicer|timeline)|slicer", re.I), "Slicers and timelines"),
    (re.compile(r"xl/ctrlProps/|xl/drawings/vmlDrawing|vmlDrawing$", re.I), "Buttons, form controls and pictures in headers"),
    (re.compile(r"customXml|custom-properties|custom\.xml", re.I), "Custom data stored behind the document"),
    (re.compile(r"glossary", re.I), "Building blocks: pieces of text stored for later use"),
    (re.compile(r"thumbnail", re.I), "The preview picture of the first page"),
    (re.compile(r"^docMetadata/", re.I), "The label that says which organization the file belongs to"),
    (re.compile(r"font", re.I), "Fonts stored in the file"),
    (re.compile(r"/ink|inkml", re.I), "Handwriting"),
    (re.compile(r"activeX", re.I), "ActiveX controls"),
    (re.compile(r"customUI", re.I), "Buttons that the file adds to the ribbon"),
    (re.compile(r"vbaProjectSignature|vbaData", re.I), "The signature of the macros, and the list of them"),
    (re.compile(r"embeddings/", re.I), "Files stored inside the document, chart data sheets included"),
)

# "Strict Open XML" is the same format under other names.
_STRICT = re.compile(rb"http://purl\.oclc\.org/ooxml/(\w+)/")
_STRICT_WORDS = ((b"/extendedProperties", b"/extended-properties"), (b"/customProperties", b"/custom-properties"))
_UTF16 = (b"\xff\xfe", b"\xfe\xff")


def local(element) -> str:
    return etree.QName(element).localname if isinstance(element.tag, str) else ""


def drop(element) -> None:
    """Remove an element and keep the text that follows it."""
    parent = element.getparent()
    if parent is None:
        return
    if element.tail:
        before = element.getprevious()
        if before is not None:
            before.tail = (before.tail or "") + element.tail
        else:
            parent.text = (parent.text or "") + element.tail
    parent.remove(element)


def unwrap(element) -> None:
    """Put the children in the place of their parent."""
    parent = element.getparent()
    if parent is None:
        return
    at = parent.index(element)
    for child in list(element):
        parent.insert(at, child)
        at += 1
    drop(element)


def parse(data: bytes) -> etree._Element:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, remove_blank_text=False)
    root = etree.fromstring(data, parser)
    if b"purl.oclc.org" in data or data[:2] in _UTF16:
        data = _STRICT.sub(rb"http://schemas.openxmlformats.org/\1/2006/", etree.tostring(root, encoding="UTF-8"))
        for strict, usual in _STRICT_WORDS:
            data = data.replace(strict, usual)
        root = etree.fromstring(data, parser)
        root.attrib.pop(f"{{{W}}}conformance", None)
        root.attrib.pop("conformance", None)
    return root


class Package:
    """raw holds every part as bytes. xml holds the parts that are XML, and wins when the file is written."""

    def __init__(self, source: Path) -> None:
        self.name = source.name
        try:
            with zipfile.ZipFile(source) as archive:
                infos = [i for i in archive.infolist() if not i.is_dir()]
                if sum(i.file_size for i in infos) > MAX_UNPACKED:
                    raise Unsupported("this file unpacks to more than 1 GB")
                if sum(i.file_size for i in infos if i.filename.lower().endswith((".xml", ".rels", ".vml"))) > MAX_XML:
                    raise Unsupported(f"the text in this file unpacks to more than {MAX_XML // 1_000_000} MB")
                self.raw = {i.filename.lstrip("/"): archive.read(i) for i in infos}
        except zipfile.BadZipFile as error:
            raise Unsupported("this file cannot be opened. It may be damaged, or protected by a password") from error
        except (RuntimeError, NotImplementedError, EOFError, ValueError, zlib.error) as error:
            raise Unsupported("this file cannot be opened. It is damaged, or packed in a way that is not known") from error
        if "[Content_Types].xml" not in self.raw:
            raise Unsupported("this is not a Word, PowerPoint or Excel file")
        self.xml: dict[str, etree._Element] = {}
        self.aside: dict[str, bytes] = {}  # parts of a workbook with macros that are read on their own
        self._read("[Content_Types].xml")

    def _read(self, name: str) -> None:
        try:
            self.xml[name] = parse(self.raw[name])
        except (etree.XMLSyntaxError, ValueError) as error:
            raise Unsupported("a part of this file cannot be read") from error

    def read_all(self) -> None:
        """Every part that is no picture. A drawing can have any name, and what is not read here is not cleaned either."""
        names = [n for n in self.raw if n not in self.xml and (n.lower().endswith((".xml", ".rels", ".vml")) or not is_picture(self, n))]
        if sum(len(self.raw[name]) for name in names) > MAX_XML:
            raise Unsupported(f"the text in this file unpacks to more than {MAX_XML // 1_000_000} MB")
        for name in names:
            self._read(name)
        # Office does not look at capitals in the names of parts.
        real = {name.casefold(): name for name in self.raw}
        for _, owner, rel in self.relationships():
            target = self.resolve(owner, rel.get("Target", ""))
            if rel.get("TargetMode") != "External" and target not in self.raw and target.casefold() in real:
                rel.set("Target", "/" + real[target.casefold()])

    def type_of(self, name: str) -> str:
        """The type a part is declared to have."""
        extension = name.rsplit("/", 1)[-1].rpartition(".")[2].lower()
        found = ""
        for entry in self.xml["[Content_Types].xml"]:
            kind = local(entry)
            if kind == "Override" and entry.get("PartName", "").lstrip("/").casefold() == name.casefold():
                return entry.get("ContentType", "")
            if kind == "Default" and entry.get("Extension", "").lower() == extension:
                found = entry.get("ContentType", "")
        return found

    def word_parts(self) -> list[tuple[str, etree._Element]]:
        """Every part written in Word's own language, wherever the file keeps it."""
        return [(name, root) for name, root in self.xml.items() if isinstance(root.tag, str) and root.tag.startswith(f"{{{W}}}")]

    def role(self, name: str) -> str:
        """What a part is for: header, slideMaster, theme. Taken from its type, because a name can be anything."""
        return self.type_of(name).removesuffix("+xml").rsplit(".", 1)[-1]

    # --- which part points to which -----------------------------------------------------------------

    @staticmethod
    def rels_name(part: str) -> str:
        folder, name = posixpath.split(part)
        return posixpath.join(folder, "_rels", name + ".rels")

    @staticmethod
    def owner(rels: str) -> str:
        folder, name = posixpath.split(rels)
        return posixpath.join(posixpath.dirname(folder), name[: -len(".rels")])

    @staticmethod
    def resolve(owner: str, target: str) -> str:
        if target.startswith("/"):
            return posixpath.normpath(target.lstrip("/"))
        return posixpath.normpath(posixpath.join(posixpath.dirname(owner), target))

    def relationships(self):
        for name in [n for n in self.xml if n.endswith(".rels")]:
            for rel in list(self.xml[name]):
                if isinstance(rel.tag, str):
                    yield name, self.owner(name), rel

    def main_part(self) -> str | None:
        for _, owner, rel in self.relationships():
            if not owner.strip("/") and link_kind(rel) == "officeDocument" and rel.get("TargetMode") != "External":
                return self.resolve("", rel.get("Target", ""))
        return None

    # --- changing it -----------------------------------------------------------------------------------

    def remove_part(self, name: str) -> None:
        for gone in (name, self.rels_name(name)):
            self.raw.pop(gone, None)
            self.xml.pop(gone, None)

    def replace_part(self, name: str, data: bytes) -> None:
        self.raw[name] = data
        self.xml[name] = etree.fromstring(data)

    def tidy(self) -> None:
        """No relationship or content type may point to a part that is gone."""
        dead: dict[str, set[str]] = defaultdict(set)
        for _, owner, rel in self.relationships():
            if rel.get("Target", "").startswith("#"):
                rel.set("TargetMode", "External")  # a place in the same document, written the wrong way
            if rel.get("TargetMode") != "External" and self.resolve(owner, rel.get("Target", "")) not in self.raw:
                dead[owner].add(rel.get("Id"))
                rel.getparent().remove(rel)
        for owner, ids in dead.items():
            root = self.xml.get(owner)
            if root is None:
                continue
            for element in [e for e in root.iter() if isinstance(e.tag, str) and any(k.startswith(f"{{{R}}}") and v in ids for k, v in e.attrib.items())]:
                # A link without a target is still text.
                unwrap(element) if local(element) == "hyperlink" else drop(element)
        types = self.xml["[Content_Types].xml"]
        kept = {name.casefold() for name in self.raw}
        for entry in list(types):
            if local(entry) == "Override" and entry.get("PartName", "").lstrip("/").casefold() not in kept:
                types.remove(entry)

    def drop_unreachable(self) -> None:
        """Parts that no other part points to. No program shows them, and here nobody would read them."""
        links: dict[str, set[str]] = defaultdict(set)
        for _, owner, rel in self.relationships():
            if rel.get("TargetMode") != "External":
                links[owner.strip("/")].add(self.resolve(owner, rel.get("Target", "")))
        seen: set[str] = set()
        waiting = [""]
        while waiting:
            new = links[waiting.pop()] - seen
            seen |= new
            waiting += new
        for name in list(self.raw):
            if name in self.raw and name not in seen and name != "[Content_Types].xml" and not name.endswith(".rels"):
                self.remove_part(name)

    def add_type(self, extension: str, content_type: str) -> None:
        types = self.xml["[Content_Types].xml"]
        if not any(local(e) == "Default" and e.get("Extension", "").lower() == extension for e in types):
            types.insert(0, etree.Element(f"{{{TYPES}}}Default", Extension=extension, ContentType=content_type))

    def write(self, target: Path) -> None:
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
            names = sorted(self.raw, key=lambda n: (n != "[Content_Types].xml", n != "_rels/.rels", n))
            for name in names:
                data = self.raw[name]
                if name in self.xml:
                    data = etree.tostring(self.xml[name], xml_declaration=True, encoding="UTF-8", standalone=True)
                # A fixed date, so the file does not say when it was cleaned.
                info = zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0))
                info.compress_type = zipfile.ZIP_DEFLATED
                archive.writestr(info, data)


def link_kind(rel) -> str:
    """The last word of a relationship type: image, slide, hyperlink."""
    return rel.get("Type", "").rsplit("/", 1)[-1]


def is_picture(package: Package, name: str) -> bool:
    return package.type_of(name).lower().startswith("image/")


# Parts that hold nothing a reader misses: Excel makes them again.
_REMADE = re.compile(r"calcChain|printerSettings", re.I)
UNKNOWN_PARTS = "{} parts of the file are of a kind nobody here knows how to clean. They were taken out: check that nothing you need is gone."
_MAIN = {".docx": f"{{{W}}}document", ".pptx": f"{{{P}}}presentation", ".xlsx": f"{{{S}}}workbook", ".xlsm": f"{{{S}}}workbook"}


def tell_gone(report: Report, name: str, kind: str) -> int:
    """Say in the report what a part that was taken out held. 1 for a part of a kind nobody here knows."""
    what = next((line for pattern, line in _GONE if pattern.search(name) or pattern.search(kind)), None)
    if what:
        report.add(report.hidden_parts, what)
    return 0 if what or _REMADE.search(name) else 1


def open_clean(source: Path, extension: str, report: Report) -> Package:
    """Open a file and keep only the parts that this program knows how to clean."""
    package = Package(source)
    with_macros = extension == ".xlsm"
    for name in package.raw:
        if _MACRO_SHEETS.search(package.type_of(name)):
            raise Unsupported("this file holds a macro sheet, which cannot be cleaned yet")
        for pattern, what in _REFUSED_NAMES:
            if pattern.search(name) and not (with_macros and what in _LEFT_OUT_OF_MACROS):
                raise Unsupported(f"this file holds {what}, which cannot be cleaned yet")
        if _REFUSED_TYPES.match(package.type_of(name)):
            raise Unsupported("this file holds a video or sound file, which cannot be cleaned yet")
    allowed = ALLOWED_IN_WORKBOOKS | {MACRO_WORKBOOK} if with_macros else ALLOWED_IN_WORKBOOKS if extension == ".xlsx" else ALLOWED
    unknown = 0
    for name in list(package.raw):
        kind = package.type_of(name)
        if name not in package.raw or name == "[Content_Types].xml" or kind in allowed or (is_picture(package, name) and "thumbnail" not in name.lower()):
            continue
        if with_macros:
            package.aside[name] = package.raw[name]
        package.remove_part(name)
        if kind == MACROS and name.casefold().endswith("vbaproject.bin"):
            continue
        unknown += tell_gone(report, name, kind)
    if unknown:
        report.add(report.to_review, UNKNOWN_PARTS.format(unknown))
    package.read_all()
    # A film can hide behind any name. A film that is only linked to is an address, and addresses are removed later.
    if any(link_kind(rel) in _REFUSED_LINKS and rel.get("TargetMode") != "External" for _, _, rel in package.relationships()):
        raise Unsupported("this file holds a video or sound file, which cannot be cleaned yet")
    main = package.xml.get(package.main_part() or "")
    if main is None or main.tag != _MAIN[extension]:
        raise Unsupported("the file does not match its extension, or its main part is written in a way that is not known")
    return package
