"""Word and PowerPoint. Both are zip files of XML parts, so every part is cleaned, not only the visible text."""

from __future__ import annotations

import io
import posixpath
import re
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from lxml import etree
from PIL import Image

from ..errors import Unsupported
from ..finders import Block, Finder
from ..pictures import ReviewSheet, picture_id
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings
from . import image as pictures

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
O = "urn:schemas-microsoft-com:office:office"  # noqa: E741
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

DEAD_LINK = "https://link-removed.invalid/"
COVER_PART = "media/anonymizit-cover.png"
MAX_UNPACKED = 1_000_000_000

# Whole parts that only carry history, identity or copies.
DROP = re.compile(
    r"^docProps/(?!core\.xml$|app\.xml$)|^customXml/|^_xmlsignatures/|(?:^|/)printerSettings/|^word/people\.xml$|^word/commentsExtensible\.xml$"
    r"|^ppt/(?:changesInfos|revisionInfo)|(?:^|/)thumbnail\.|^ppt/tags/|(?:^|/)webextensions/|(?:^|/)userShapes?Info"
)
REFUSE = (
    (re.compile(r"vbaProject|vbaData", re.I), "macros"),
    (re.compile(r"(?:^|/)activeX/", re.I), "ActiveX controls"),
    (re.compile(r"\.(?:mp4|m4v|mov|wmv|avi|mpg|mpeg|webm|mp3|m4a|wav|wma|aac)$", re.I), "a video or sound file"),
)
EDGE_PART = re.compile(r"^word/(?:header|footer)\d*\.xml$|^ppt/(?:slideMasters|slideLayouts|notesMasters|handoutMasters|theme)/|^word/theme/")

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


def _local(element) -> str:
    return etree.QName(element).localname if isinstance(element.tag, str) else ""


def _drop(element) -> None:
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


def _unwrap(element) -> None:
    parent = element.getparent()
    if parent is None:
        return
    at = parent.index(element)
    for child in list(element):
        parent.insert(at, child)
        at += 1
    _drop(element)


class Package:
    def __init__(self, source: Path) -> None:
        try:
            with zipfile.ZipFile(source) as archive:
                infos = [i for i in archive.infolist() if not i.is_dir()]
                if sum(i.file_size for i in infos) > MAX_UNPACKED:
                    raise Unsupported("this file unpacks to more than 1 GB")
                self.raw = {i.filename.lstrip("/"): archive.read(i) for i in infos}
        except zipfile.BadZipFile as error:
            raise Unsupported("this file cannot be opened. It may be protected by a password") from error
        except (RuntimeError, NotImplementedError) as error:
            raise Unsupported(f"this file cannot be opened: {error}") from error
        if "[Content_Types].xml" not in self.raw:
            raise Unsupported("this is not a Word or PowerPoint file")
        self.xml: dict[str, etree._Element] = {}
        parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, remove_blank_text=False)
        for name, data in self.raw.items():
            if name.lower().endswith((".xml", ".rels", ".vml")):
                try:
                    self.xml[name] = etree.fromstring(data, parser)
                except etree.XMLSyntaxError as error:
                    raise Unsupported(f"part {name} cannot be read") from error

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

    def remove_part(self, name: str) -> None:
        self.raw.pop(name, None)
        self.xml.pop(name, None)
        rels = self.rels_name(name)
        self.raw.pop(rels, None)
        self.xml.pop(rels, None)

    def tidy(self) -> None:
        """No relationship or content type may point to a part that is gone."""
        dead: dict[str, set[str]] = defaultdict(set)
        for _, owner, rel in self.relationships():
            if rel.get("TargetMode") != "External" and self.resolve(owner, rel.get("Target", "")) not in self.raw:
                dead[owner].add(rel.get("Id"))
                rel.getparent().remove(rel)
        for owner, ids in dead.items():
            root = self.xml.get(owner)
            if root is None:
                continue
            for element in [e for e in root.iter() if isinstance(e.tag, str) and any(k.startswith(f"{{{R}}}") and v in ids for k, v in e.attrib.items())]:
                _drop(element)
        types = self.xml["[Content_Types].xml"]
        for entry in list(types):
            if _local(entry) == "Override" and entry.get("PartName", "").lstrip("/") not in self.raw:
                types.remove(entry)

    def add_type(self, extension: str, content_type: str) -> None:
        types = self.xml["[Content_Types].xml"]
        if not any(_local(e) == "Default" and e.get("Extension", "").lower() == extension for e in types):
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


# --- text ------------------------------------------------------------------------------------------


class Paragraph:
    """The text of one paragraph and which element holds each character."""

    def __init__(self, element) -> None:
        self.element = element
        self.pieces: list[tuple[object, int, int]] = []
        text = ""
        for node in self._nodes(element):
            name = _local(node)
            if name in {"t", "delText"}:
                value = node.text or ""
                self.pieces.append((node, len(text), len(text) + len(value)))
                text += value
            elif name == "tab" and node.getparent().tag == f"{{{W}}}r":
                text += "\t"
            elif name in {"br", "cr"}:
                text += "\n"
            elif name == "noBreakHyphen":
                text += "-"
        self.text = text

    def _nodes(self, element):
        for child in element:
            if not isinstance(child.tag, str) or child.tag in {f"{{{W}}}p", f"{{{A}}}p"}:
                continue
            yield child
            yield from self._nodes(child)

    def replace(self, start: int, end: int, value: str) -> None:
        placed = False
        for node, a, b in self.pieces:
            if a >= end or b <= start or a == b:
                continue
            old = node.text or ""
            head, tail = old[: max(0, start - a)], old[max(0, end - a) :] if end < b else ""
            node.text = head + ("" if placed else value) + tail
            placed = True
            if node.tag == f"{{{W}}}t":
                node.set(XML_SPACE, "preserve")


def paragraphs(root) -> list[Paragraph]:
    return [Paragraph(e) for e in root.iter(f"{{{W}}}p", f"{{{A}}}p")]


def _plain(element) -> str:
    return " ".join(Paragraph(p).text for p in element.iter(f"{{{W}}}p", f"{{{A}}}p")).strip()


def table_contexts(root) -> dict[object, str]:
    """What a cell is about: the first cell of its column and of its row."""
    contexts = {}
    for table in root.iter(f"{{{W}}}tbl", f"{{{A}}}tbl"):
        rows = [[c for c in row if _local(c) == "tc"] for row in table if _local(row) == "tr"]
        if not rows:
            continue
        heads = [_plain(c) for c in rows[0]]
        for i, row in enumerate(rows):
            first = _plain(row[0]) if row else ""
            for j, cell in enumerate(row):
                parts = [heads[j] if i and j < len(heads) else "", first if j else ""]
                for paragraph in cell.iter(f"{{{W}}}p", f"{{{A}}}p"):
                    contexts[paragraph] = " | ".join(p for p in parts if p)[:200]
    return contexts


# --- steps -----------------------------------------------------------------------------------------


def _where(part: str) -> str:
    for start, name in (
        ("word/document", "the body"), ("word/header", "a header"), ("word/footer", "a footer"), ("word/comments", "a comment"), ("word/footnotes", "a footnote"),
        ("word/endnotes", "an endnote"), ("word/charts", "a chart"), ("ppt/charts", "a chart"), ("ppt/notesSlides", "the speaker notes"), ("ppt/comments", "a comment"),
        ("ppt/slideMasters", "a slide master"), ("ppt/slideLayouts", "a slide layout"), ("ppt/diagrams", "a diagram"), ("word/diagrams", "a diagram"),
    ):
        if part.startswith(start):
            return name
    slide = re.match(r"ppt/slides/slide(\d+)\.xml", part)
    return f"slide file {slide.group(1)}" if slide else part


def refuse_or_drop(package: Package, report: Report) -> None:
    for name in package.raw:
        for pattern, what in REFUSE:
            if pattern.search(name):
                raise Unsupported(f"this file holds {what}, which cannot be cleaned yet")
    for name in [n for n in package.raw if DROP.search(n) and not n.endswith(".rels")]:
        package.remove_part(name)
        if name.startswith("customXml/"):
            report.add(report.hidden_parts, "Custom data stored behind the document")
        if "thumbnail" in name:
            report.add(report.hidden_parts, "The preview picture of the first page")
    for name, clean in (("docProps/core.xml", CORE), ("docProps/app.xml", APP)):
        if name in package.raw:
            package.raw[name] = clean
            package.xml[name] = etree.fromstring(clean)
    report.add(report.hidden_parts, "Author, company, dates and other file properties")


def drop_embedded(package: Package, report: Report) -> None:
    embedded = {n for n in package.raw if re.search(r"(?:^|/)embeddings/", n)}
    if not embedded:
        return
    for name, root in package.xml.items():
        if name.endswith(".rels"):
            continue
        for element in [e for e in root.iter() if isinstance(e.tag, str) and _local(e) in {"externalData", "OLEObject", "oleObj"}]:
            if _local(element) == "oleObj":
                frame = next((a for a in element.iterancestors() if _local(a) == "graphicFrame"), element)
                choice = next((a for a in frame.iterancestors() if _local(a) == "AlternateContent"), frame)
                _drop(choice)
            else:
                _drop(element)
    for name in embedded:
        package.remove_part(name)
    report.add(report.hidden_parts, f"{len(embedded)} files stored inside the document, chart data sheets included")


def accept_changes(package: Package, report: Report) -> None:
    count = 0
    for name, root in package.xml.items():
        if not name.startswith("word/"):
            continue
        for row in [r for r in root.iter(f"{{{W}}}tr") if r.find(f"{{{W}}}trPr/{{{W}}}del") is not None]:
            _drop(row)
            count += 1
        elements = [e for e in root.iter() if isinstance(e.tag, str)]
        for element in elements:
            if element.tag in _CHANGED_AWAY or element.tag in _CHANGE_MARKS:
                _drop(element)
                count += 1
            elif element.tag in _CHANGED_IN:
                _unwrap(element)
                count += 1
        for run in [r for r in root.iter(f"{{{W}}}r")]:
            hidden = run.find(f"{{{W}}}rPr/{{{W}}}vanish")
            if hidden is not None and hidden.get(f"{{{W}}}val", "1") not in {"0", "false", "off"}:
                _drop(run)
                report.add(report.hidden_parts, "Hidden text")
    if count:
        report.add(report.hidden_parts, "Tracked changes: accepted, and the old wording deleted")


def anonymous_authors(package: Package, report: Report) -> None:
    people: dict[str, str] = {}

    def number(value: str) -> str:
        return people.setdefault(value.strip().casefold(), f"Author {len(people) + 1}")

    for name, root in package.xml.items():
        for element in root.iter():
            if not isinstance(element.tag, str):
                continue
            local = _local(element)
            for key in list(element.attrib):
                short = etree.QName(key).localname
                if key == f"{{{W}}}author" or (local in {"cmAuthor", "author"} and short == "name"):
                    element.set(key, number(element.get(key)))
                elif key == f"{{{W}}}initials" or (local in {"cmAuthor", "author"} and short == "initials"):
                    element.set(key, "A")
                elif local in {"cmAuthor", "author"} and short in {"userId", "providerId"}:
                    element.set(key, "None" if short == "providerId" else number(element.get("name") or element.get(key)))
                elif short.startswith("rsid") and key.startswith(f"{{{W}}}") or (local == "comment" and key == f"{{{W}}}date"):
                    del element.attrib[key]
            if local == "presenceInfo":
                element.set("userId", "None")
    if people:
        report.add(report.hidden_parts, "Names and dates on comments")


def clean_settings(package: Package) -> None:
    root = package.xml.get("word/settings.xml")
    if root is None:
        return
    for element in [e for e in root if _local(e) in _SETTINGS_OUT]:
        _drop(element)
    for name, tree in package.xml.items():
        if name.startswith("word/"):
            for binding in [e for e in tree.iter() if isinstance(e.tag, str) and _local(e) == "dataBinding"]:
                _drop(binding)


def clean_links(package: Package, report: Report) -> None:
    count = 0
    for name, _, rel in list(package.relationships()):
        kind = rel.get("Type", "").rsplit("/", 1)[-1]
        if rel.get("TargetMode") != "External":
            continue
        if kind == "attachedTemplate":
            rel.getparent().remove(rel)
        else:
            rel.set("Target", DEAD_LINK)
            count += 1
    if count:
        report.add(report.hidden_parts, f"{count} link addresses behind text and pictures")


def clean_charts(package: Package, finder: Finder, settings: Settings, report: Report) -> None:
    for name, root in package.xml.items():
        if not re.search(r"/charts?(?:Ex)?/chart(?:Ex)?\d*\.xml$|/charts/", name) or name.endswith(".rels"):
            continue
        for formula in root.iter(f"{{{C}}}f", f"{{{CX}}}f"):
            formula.text = "Sheet1!$A$1"
        values = []
        for owner in ("val", "yVal", "bubbleSize"):
            for block in root.iter(f"{{{C}}}{owner}"):
                values += [v for v in block.iter(f"{{{C}}}v")]
        for block in root.iter(f"{{{CX}}}numDim"):
            values += [v for v in block.iter(f"{{{CX}}}pt")]
        numbers = []
        for node in values:
            try:
                numbers.append((node, float(node.text)))
            except (TypeError, ValueError):
                pass
        largest = max((abs(v) for _, v in numbers), default=0)
        if settings.hide_details and largest:
            for node, value in numbers:
                node.text = f"{value / largest * 100:.4g}"
            for code in [e for e in root.iter(f"{{{C}}}formatCode")]:
                code.text = "General"
            for code in root.iter(f"{{{C}}}numFmt"):
                code.set("formatCode", "General")
            for axis in [e for e in root.iter(f"{{{C}}}max", f"{{{C}}}min", f"{{{C}}}majorUnit", f"{{{C}}}minorUnit")]:
                _drop(axis)
            report.replaced["CHART_VALUE"] += len(numbers)
            report.add(report.to_review, "Charts keep their shape and their largest value now reads 100. Proportions can still be recognized.")
        elif numbers:
            report.add(report.to_review, "Charts still show their real values.")


def _chart_strings(root):
    for tag in ("cat", "tx", "xVal"):
        for block in root.iter(f"{{{C}}}{tag}"):
            for cache in block.iter(f"{{{C}}}strCache", f"{{{C}}}strLit", f"{{{C}}}lvl"):
                yield from cache.iter(f"{{{C}}}v")
    for block in root.iter(f"{{{CX}}}strDim"):
        yield from block.iter(f"{{{CX}}}pt")
    yield from root.iter(f"{{{CX}}}v")


def clean_text(package: Package, finder: Finder, settings: Settings, report: Report) -> None:
    work, blocks = [], []
    for name, root in package.xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        contexts = table_contexts(root)
        for paragraph in paragraphs(root):
            if paragraph.text.strip():
                block = Block(paragraph.text, contexts.get(paragraph.element, ""))
                work.append((name, paragraph, block))
                blocks.append(block)
        for node in list(_chart_strings(root)) + [e for e in root.iter(f"{{{P}}}text") if e.text]:
            if node.text and node.text.strip():
                blocks.append(Block(node.text))
    finder.learn(blocks)

    left: Counter = Counter()
    maybe: Counter = Counter()
    for name, paragraph, block in work:
        spans = finder.spans(block.text, block.context)
        report.replaced.update(Counter(s.kind for s in spans))
        if settings.hide_details:
            count = finder.numbers_left(block.text, block.context)
            if count and not re.match(r"ppt/(?:slide|notes|handout)(?:Masters|Layouts)/", name):
                left[_where(name)] += count
        if not re.match(r"ppt/(?:slide|notes|handout)(?:Masters|Layouts)/", name):
            maybe[_where(name)] += len(finder.maybe_names(block.text, block.context))
        for span in reversed(spans):
            paragraph.replace(span.start, span.end, finder.replacement(span))
    if +maybe:
        places = ", ".join(f"{n} in {where}" for where, n in (+maybe).most_common(8))
        report.add(report.to_review, f"Capitalized words that could be names nobody recognized: {places}. The review folder lists them.")
    if left:
        places = ", ".join(f"{n} in {where}" for where, n in left.most_common(8))
        report.add(report.to_review, f"Numbers left as they were: {places}. Check that none points to a person or a deal.")

    for name, root in package.xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        for node in list(_chart_strings(root)) + [e for e in root.iter(f"{{{P}}}text") if e.text]:
            if node.text and node.text.strip():
                report.replaced.update(Counter(s.kind for s in finder.spans(node.text)))
                node.text = finder.clean(node.text)
        for node in root.iter(f"{{{W}}}instrText"):
            if node.text and re.search(r"HYPERLINK|INCLUDE|LINK|MERGEFIELD|DOCPROPERTY|DATABASE|https?:|mailto:|@", node.text):
                node.text = finder.clean(node.text)
        for element in root.iter():
            if not isinstance(element.tag, str):
                continue
            for key in ("descr", "title", "alt", "string"):
                if element.get(key):
                    element.set(key, finder.clean(element.get(key)))
            # Style names, bookmarks, section names, theme names and anything else that repeats a known name.
            if element.text and not element.tag.startswith(f"{{{TYPES}}}"):
                element.text = finder.sweep(element.text)
            for key, value in element.attrib.items():
                if not key.startswith(f"{{{R}}}") and any(c.isalpha() for c in value):
                    swept = finder.sweep(value)
                    if swept != value:
                        element.set(key, re.sub(r"\s", "_", swept) if " " not in value else swept)


def clean_pictures(package: Package, finder: Finder, settings: Settings, report: Report) -> None:
    uses = defaultdict(list)
    for _, owner, rel in package.relationships():
        if rel.get("Type", "").rsplit("/", 1)[-1] in {"image", "hdphoto"}:
            if rel.get("TargetMode") == "External":
                rel.set("TargetMode", "Internal")
                rel.set("Target", "missing")
                uses[None].append((owner, rel))
            else:
                uses[package.resolve(owner, rel.get("Target", ""))].append((owner, rel))
    for root in package.xml.values():
        # Second copies of a picture: the vector original and the layers of an effect.
        for extension in [e for e in root.iter(f"{{{A}}}ext") if any(_local(x) in {"svgBlip", "imgProps", "imgLayer"} for x in e.iter())]:
            _drop(extension)
        for element in [e for e in root.iter() if isinstance(e.tag, str) and _local(e) == "imagedata"]:
            element.attrib.pop(f"{{{O}}}title", None)

    same = defaultdict(set)
    placed = Counter()
    for name, places in uses.items():
        if name in package.raw:
            for owner, rel in places:
                same[picture_id(package.raw[name])].add(owner)
                root = package.xml.get(owner)
                if root is not None:
                    placed[picture_id(package.raw[name])] += sum(
                        1 for e in root.iter() if isinstance(e.tag, str) and any(k.startswith(f"{{{R}}}") and v == rel.get("Id") for k, v in e.attrib.items())
                    )
    sheet = ReviewSheet(settings)
    covered = []
    reasons: Counter = Counter()
    for name, places in uses.items():
        data = package.raw.get(name) if name else None
        if data is None:
            covered += places
            continue
        code = picture_id(data)
        edge = any(EDGE_PART.match(owner) for owner, _ in places)
        if code in settings.keep_pictures:
            clean = pictures.clean_picture(data, finder, settings, report)
            if clean is not None:
                package.raw[name] = clean
                report.pictures_kept.append(f"{code}: kept on request, its own metadata removed")
                continue
            why = "kept on request, but this picture format cannot be cleaned"
        elif edge:
            why = "in a header, a footer or a slide master"
        elif len(same[code]) > 1 or placed[code] > 1:
            why = "the same picture is used more than once"
        else:
            why = "nobody reviewed it"
        reasons[why] += 1
        sheet.add(data, why)
        report.pictures_covered.append(f"{code}: {why}")
        covered += places
    sheet.save()
    if reasons["nobody reviewed it"]:
        report.add(report.to_review, f"{reasons['nobody reviewed it']} pictures were covered because nobody reviewed them. Keep the harmless ones with --keep-picture.")
    if covered:
        base = "word" if any(n.startswith("word/") for n in package.raw) else "ppt"
        part = f"{base}/{COVER_PART}"
        out = io.BytesIO()
        Image.new("RGB", (64, 64), pictures.COVER).save(out, "PNG")
        package.raw[part] = out.getvalue()
        package.add_type("png", "image/png")
        for _, rel in covered:
            rel.set("Target", f"/{part}")
            rel.attrib.pop("TargetMode", None)
    used = {package.resolve(owner, rel.get("Target", "")) for _, owner, rel in package.relationships() if rel.get("TargetMode") != "External"}
    for name in [n for n in package.raw if "/media/" in n and n not in used]:
        package.remove_part(name)

    drawn: Counter = Counter()
    for name, root in package.xml.items():
        if name.endswith(".rels"):
            continue
        for shape in [e for e in root.iter(f"{{{A}}}custGeom")]:
            if EDGE_PART.match(name):
                holder = next((a for a in shape.iterancestors() if _local(a) in {"sp", "cxnSp", "drawing"} or _local(a) == "wsp"), None)
                if holder is not None and holder.getparent() is not None:
                    _drop(holder)
                    drawn["edge"] += 1
            else:
                drawn[_where(name)] += 1
    if drawn["edge"]:
        report.pictures_covered.append(f"{drawn.pop('edge')} drawn shapes in headers, footers or slide masters: removed")
    drawn.pop("edge", None)
    if drawn:
        report.add(report.to_review, "Drawn shapes can be a logo: look at " + ", ".join(f"{n} in {where}" for where, n in drawn.most_common(8)) + ".")


def everything_readable(package: Package):
    """Every string a reader could pull out of the file, part by part."""
    for name, root in package.xml.items():
        texts = [p.text for p in paragraphs(root)]
        for element in root.iter():
            if isinstance(element.tag, str):
                texts += [t for t in (element.text, element.tail) if t and t.strip()]
                texts += element.attrib.values()
            elif element.text:
                texts.append(element.text)
        yield name, "\n".join(texts)


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    package = Package(source)
    kind = "word/" if source.suffix.lower() == ".docx" else "ppt/"
    if not any(n.startswith(kind) for n in package.raw):
        raise Unsupported("the file does not match its extension")
    refuse_or_drop(package, report)
    drop_embedded(package, report)
    accept_changes(package, report)
    anonymous_authors(package, report)
    clean_settings(package)
    clean_links(package, report)
    for root in package.xml.values():
        for comment in [e for e in root.iter() if not isinstance(e.tag, str)]:
            _drop(comment)
    clean_charts(package, finder, settings, report)
    clean_text(package, finder, settings, report)
    clean_pictures(package, finder, settings, report)
    package.tidy()
    package.write(target)

    again = Package(target)
    for name, text in everything_readable(again):
        stop_on_leaks(finder.leaks(text), _where(name))
    for name in again.raw:
        stop_on_leaks(finder.leaks(name), "the name of a part")
        if name not in again.xml and not re.search(r"/media/|/fonts/", name):
            raise Unsupported(f"part {name} cannot be checked")
    report.checked.append("The result was opened again and every part was searched for every original value")
