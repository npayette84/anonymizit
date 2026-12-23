"""Word and PowerPoint. Both are zip files of XML parts, so every part is cleaned, not only the visible text."""

from __future__ import annotations

import io
import posixpath
import re
from collections import Counter, defaultdict
from collections.abc import Iterator
from pathlib import Path

from lxml import etree
from PIL import Image

from ..errors import AnonymizitError
from ..finders import Block, Finder
from ..finders.patterns import contact_left
from ..pictures import ReviewSheet, picture_id
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings
from ..spelling import in_words
from . import image as pictures
from . import office_hidden as hidden
from .format_words import ADDRESS_WORDS, FORMAT_NAMES, FORMAT_WORDS, OFFICE_PREFIXES
from .ooxml import CX, RECIPES, XML_SPACE, A, C, Package, R, W, drop, is_picture, link_kind, local, open_clean

VML = "{urn:schemas-microsoft-com:vml}"
COVER_PART = "media/anonymizit-cover.png"
TEMPLATES = {"slideMaster", "slideLayout", "notesMaster", "handoutMaster"}
EDGES = {*TEMPLATES, "header", "footer", "theme", "themeOverride"}  # where letterheads and logos sit


# --- text ------------------------------------------------------------------------------------------


class Paragraph:
    """The text of one paragraph and which element holds each character."""

    def __init__(self, element) -> None:
        self.element = element
        self.pieces: list[tuple[object, int, int]] = []
        text = ""
        for node in self._nodes(element):
            name = local(node)
            if name in {"t", "delText"}:
                value = node.text or ""
                self.pieces.append((node, len(text), len(text) + len(value)))
                text += value
            elif name == "ptab" or name == "tab" and node.getparent().tag == f"{{{W}}}r":
                text += "\t"
            elif name in {"sym", "footnoteReference", "endnoteReference"}:
                text += " "  # a sign or a small number stands between the two words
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
        rows = [[c for c in row if local(c) == "tc"] for row in table if local(row) == "tr"]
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


# --- every other place that holds words ------------------------------------------------------------

# Attributes made of codes, numbers and font names, also when they hold spaces.
_CODES = {
    "style", "path", "adj", "points", "coordsize", "coordorigin", "connectlocs", "connectangles", "textboxrect", "limo", "fmla", "formatCode", "typeface", "ascii",
    "hAnsi", "cs", "eastAsia", "Ignorable", "Requires", "ProcessContent", "sig", "panose", "panose1", "spans", "pts", "rAng", "filter", "action", "prst", "uri",
}
# These hold short names of namespaces, like Requires="wps".
# Addresses that the format itself uses, and its long random ids. Those of Office are built of its own words and a year, all others are written out here.
_FORMAT_ADDRESSES = {
    "http://schemas.microsoft.com/office/word", "http://www.w3.org/XML/1998/namespace", "http://www.w3.org/2001/XMLSchema", "http://www.w3.org/2001/XMLSchema-instance", "http://www.w3.org/1999/xlink", "http://www.w3.org/1999/xhtml",
    "http://www.w3.org/1998/Math/MathML", "http://www.w3.org/2003/InkML", "http://www.w3.org/2000/svg", "http://www.w3.org/TR/REC-html40",
    "http://purl.org/dc/elements/1.1/", "http://purl.org/dc/terms/", "http://purl.org/dc/dcmitype/",
    "http://customooxmlschemas.google.com/", "http://www.wps.cn/officeDocument/2013/wpsCustomData", "urn:schemas-microsoft-com:vml", "urn:schemas-microsoft-com:mac:vml",
    *(f"urn:schemas-microsoft-com:office:{program}" for program in ("office", "word", "excel", "powerpoint", "access", "activation", "smarttags")),
}
_OFFICE_ADDRESS = re.compile(r"http://schemas\.(?:openxmlformats\.org|microsoft\.com)/((?:[A-Za-z][A-Za-z-]*/)*(?:19|20)\d\d(?:/\d\d?){0,2}(?:/[A-Za-z][A-Za-z-]*)*)/?")
_ID = re.compile(r"\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}")
_OFFICE_NAMESPACES = ("http://schemas.openxmlformats.org/", "http://schemas.microsoft.com/", "urn:schemas-microsoft-com:")
# Names from XML itself and from the properties of a file, like xml:space and dc:title. The same word in another namespace is somebody's own.
_SHARED_NAMES = {
    f"{{{space}}}{name}"
    for space, names in {
        "http://www.w3.org/XML/1998/namespace": "space lang id base",
        "http://www.w3.org/2001/XMLSchema-instance": "type schemaLocation nil",
        "http://purl.org/dc/elements/1.1/": "title subject creator description identifier language",
        "http://purl.org/dc/terms/": "created modified",
    }.items()
    for name in names.split()
}
_PREFIX_LISTS = {"Requires", "Ignorable", "ProcessContent", "MustUnderstand"}
# Always words of a person, whatever they look like.
_WORDS = {"descr", "title", "alt", "string", "prompt"}
# Elements whose value a person chose: the text in front of a list item, and the names of styles.
_CHOSEN = {"lvlText", "pStyle", "rStyle", "tblStyle", "basedOn", "next", "link", "styleLink", "numStyleLink"}
_CODE_ELEMENTS = {"attrName", "posOffset", "align", "instrText", "formatCode", "f"}


def _is_format_address(value: str) -> bool:
    if value in _FORMAT_ADDRESSES or _ID.fullmatch(value):
        return True
    m = _OFFICE_ADDRESS.fullmatch(value)
    return bool(m) and all(word.lower() in ADDRESS_WORDS for word in re.findall(r"[A-Za-z]+", m[1]))


def _is_office_prefix(word: str) -> bool:
    return word in OFFICE_PREFIXES or bool(re.fullmatch(r"(?:w|wp|a|am|p|x|c|cx|v|o|thm|pic|dgm|sle|iact|xr|xm|ns|aif)\d{1,4}(?:cid|cex|se|du|sdtdh|sdtfl|r|d)?\d{0,4}", word))


def is_code(element, key: str, value: str) -> bool:
    """A word of the file format, like wrap="square" or a table style that comes with Word. It is no name, also when a name reads the same."""
    short = key.rsplit("}", 1)[-1]
    if _is_format_address(value) or (short in _PREFIX_LISTS and all(map(_is_office_prefix, value.split()))):
        return True
    if value in FORMAT_WORDS and local(element) not in _CHOSEN and short != "styleId":
        return True
    return local(element) in {"name", "lsdException"} and bool(hidden.BUILT_IN_STYLE.fullmatch(value))


def _is_font(element, key: str) -> bool:
    """A company can have a font of its own, with its name in it."""
    short = key.rsplit("}", 1)[-1]
    return short in {"typeface", "ascii", "hAnsi", "cs", "eastAsia"} or (local(element) == "font" and short == "name")


def _font_words(name: str) -> str:
    """In front of a plus sign stands no code in these files, as it does in a PDF."""
    return " \ufffc ".join(in_words(piece) or piece * ("+" in name) for piece in name.split("+"))


def _holds_words(element, key: str, value: str) -> bool:
    short = key.rsplit("}", 1)[-1]
    if short in _WORDS:
        return True
    if short in _CODES or key.startswith(f"{{{R}}}") or not any(c.isalpha() for c in value):
        return False
    if local(element) == "lvlText":
        return True  # "Article %1", and also "Article"
    if element.tag == f"{{{W}}}name" or local(element) in {"lsdException", "font", "mathFont"}:
        return False  # names of styles and fonts that come with the program
    return " " in value.strip() or "@" in value


def loose_words(root) -> Iterator[tuple[object, str | None]]:
    """Text outside paragraphs: attributes, numbering, labels of charts. As the element, and the attribute or None for its text."""
    for element in root.iter():
        kind = local(element)
        for key, value in element.attrib.items():
            if _holds_words(element, key, value):
                yield element, key
        if kind in {"t", "v", "pt"} or kind in _CODE_ELEMENTS or not element.text:
            continue
        if any(c.isalpha() for c in element.text):
            yield element, None


def _chart_strings(root) -> Iterator[object]:
    """Names of series and categories, and labels taken from cells. Values in number lists are not among them."""
    for node in root.iter(f"{{{C}}}v", f"{{{CX}}}v", f"{{{CX}}}pt"):
        if not any(local(a) in {"numCache", "numLit", "numDim"} for a in node.iterancestors()):
            yield node


# --- steps -----------------------------------------------------------------------------------------


_ROLES = {
    "main": "the body", "header": "a header", "footer": "a footer", "footnotes": "a footnote", "endnotes": "an endnote", "notesSlide": "the speaker notes",
    "slideMaster": "a slide master", "slideLayout": "a slide layout", "slide": "a slide",
}


def _where(package: Package, part: str) -> str:
    role = package.role(part)
    if role.startswith(("chart", "diagram")):
        return "a chart" if role.startswith("chart") else "a diagram"
    slide = re.search(r"slide(\d+)\.xml$", part) if role == "slide" else None
    return f"slide file {slide.group(1)}" if slide else _ROLES.get(role, "another part of the file")


def drop_embedded(package: Package) -> None:
    """What stood for a file inside the document. The files themselves are already gone."""
    for name, root in package.xml.items():
        if name.endswith(".rels"):
            continue
        for element in [e for e in root.iter() if local(e) in {"externalData", "OLEObject", "oleObj"}]:
            if local(element) == "oleObj":
                frame = next((a for a in element.iterancestors() if local(a) == "graphicFrame"), element)
                drop(next((a for a in frame.iterancestors() if local(a) == "AlternateContent"), frame))
            else:
                drop(element)


def _numbers(nodes) -> list[tuple[object, float]]:
    out = []
    for node in nodes:
        try:
            out.append((node, float(node.text)))
        except (TypeError, ValueError):
            pass
    return out


def _scale(numbers: list[tuple[object, float]]) -> None:
    largest = max((abs(v) for _, v in numbers), default=0)
    for node, value in numbers:
        node.text = f"{value / largest * 100:.4g}" if largest else "0"


def _hide_chart_numbers(root) -> int:
    """Heights and widths read as a part of the largest one. Numbers that only name a column count from 1."""
    groups: dict[str, list] = defaultdict(list)
    for node in root.iter(f"{{{C}}}v", f"{{{CX}}}pt"):
        above = [local(a) for a in node.iterancestors()]
        if {"numCache", "numLit", "numDim"} & set(above):
            groups["category" if "cat" in above else "x" if "xVal" in above else "value"].append(node)
    for node in groups["category"]:
        point = node.getparent()
        node.text = str(int(point.get("idx", "0")) + 1)
    for name in ("x", "value"):
        _scale(_numbers(groups[name]))
    for code in root.iter(f"{{{C}}}formatCode"):
        code.text = "General"
    for code in root.iter(f"{{{C}}}numFmt", f"{{{CX}}}numFmt"):
        code.set("formatCode", "General")
    for part in ("max", "min", "majorUnit", "minorUnit", "crossesAt", "intercept", "forward", "backward", "dispUnits"):
        for setting in list(root.iter(f"{{{C}}}{part}")):
            drop(setting)
    for bars in [e for e in root.iter(f"{{{C}}}errBars") if e.find(f"{{{C}}}val") is not None]:
        drop(bars)
    return sum(map(len, groups.values()))


def clean_charts(package: Package, settings: Settings, report: Report) -> None:
    for name, root in package.xml.items():
        if not re.search(r"\.chart(?:ex)?\+xml$", package.type_of(name)):
            continue
        for formula in root.iter(f"{{{C}}}f", f"{{{CX}}}f"):
            formula.text = "Sheet1!$A$1"
        if settings.hide_details:
            count = _hide_chart_numbers(root)
            if count:
                report.replaced["CHART_VALUE"] += count
                report.add(report.to_review, "Charts keep their shape and their largest value now reads 100. Proportions can still be recognized.")
        elif next(root.iter(f"{{{C}}}v", f"{{{CX}}}pt"), None) is not None:
            report.add(report.to_review, "Charts still show their real values.")


class _Texts:
    """Every piece of text in the file. All of it is read before any of it is changed."""

    def __init__(self, package: Package) -> None:
        self.package = package
        self.paragraphs: list[tuple[str, Paragraph, Block]] = []
        self.loose: list[tuple[object, str | None]] = []
        for name, root in package.xml.items():
            if name.endswith(".rels") or name == "[Content_Types].xml" or package.type_of(name) in RECIPES:
                continue
            contexts = table_contexts(root)
            for paragraph in paragraphs(root):
                if paragraph.text.strip():
                    self.paragraphs.append((name, paragraph, Block(paragraph.text, contexts.get(paragraph.element, ""))))
            self.loose += list(loose_words(root))
            self.loose += [(node, None) for node in _chart_strings(root) if node.text and node.text.strip()]

    def blocks(self) -> list[Block]:
        return [block for _, _, block in self.paragraphs] + [Block(_read(*place)) for place in self.loose]


def _read(element, key: str | None) -> str:
    return (element.get(key) if key else element.text) or ""


def clean_text(package: Package, finder: Finder, settings: Settings, report: Report) -> None:
    texts = _Texts(package)
    finder.learn(texts.blocks())
    _clean_paragraphs(texts, finder, settings, report)
    for element, key in texts.loose:
        value = _read(element, key)
        report.replaced.update(Counter(s.kind for s in finder.spans(value)))
        if key:
            element.set(key, finder.clean(value))
        else:
            element.text = finder.clean(value)
    _sweep_codes(package, finder)


def _clean_paragraphs(texts: _Texts, finder: Finder, settings: Settings, report: Report) -> None:
    left: Counter = Counter()
    maybe: Counter = Counter()
    where = {name: _where(texts.package, name) for name in {name for name, _, _ in texts.paragraphs}}
    for name, paragraph, block in texts.paragraphs:
        spans = finder.spans(block.text, block.context)
        report.replaced.update(Counter(s.kind for s in spans))
        if texts.package.role(name) not in TEMPLATES:
            maybe[where[name]] += len(finder.maybe_names(block.text, block.context))
            left[where[name]] += finder.numbers_left(block.text, block.context) if settings.hide_details else 0
        for span in reversed(spans):
            paragraph.replace(span.start, span.end, finder.replacement(span))
    if +maybe:
        report.add(report.to_review, f"Capitalized words that could be names nobody recognized: {_places(maybe)}. The review folder lists them.")
    if +left:
        report.add(report.to_review, f"Numbers left as they were: {_places(left)}. Check that none points to a person or a deal.")


def _places(counts: Counter) -> str:
    return ", ".join(f"{n} in {where}" for where, n in (+counts).most_common(8))


def _sweep_codes(package: Package, finder: Finder) -> None:
    """Codes, font names and everything else that is not read as words can still repeat a known name."""
    for name, root in package.xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        for element in root.iter():
            if element.text:
                element.text = finder.sweep(element.text)
            for key, value in element.attrib.items():
                if _is_font(element, key):
                    if finder.leaks(_font_words(value)):
                        element.set(key, "Arial")
                elif not key.startswith(f"{{{R}}}") and any(c.isalpha() for c in value) and not is_code(element, key, value):
                    swept = finder.sweep(value)
                    if swept != value:
                        element.set(key, re.sub(r"\s", "_", swept) if " " not in value else swept)


# --- pictures ----------------------------------------------------------------------------------------


class _Uses:
    """Where each picture of the file is shown."""

    def __init__(self, package: Package) -> None:
        self.places: dict[str, list] = defaultdict(list)  # name of the picture part: the relationships that point to it
        self.linked: list = []  # relationships to a picture that is kept somewhere else
        self._package = package
        self._owners: dict[str, set[str]] = defaultdict(set)
        self._times: Counter = Counter()
        for _, owner, rel in package.relationships():
            if link_kind(rel) not in {"image", "hdphoto"}:
                continue
            name = package.resolve(owner, rel.get("Target", ""))
            if rel.get("TargetMode") == "External" or name not in package.raw:
                self.linked.append(rel)
                continue
            self.places[name].append((owner, rel))
            code = picture_id(package.raw[name])
            self._owners[code].add(owner)
            self._times[code] += self._shown(package.xml.get(owner), rel.get("Id"))

    @staticmethod
    def _shown(root, key: str) -> int:
        return 0 if root is None else sum(any(k.startswith(f"{{{R}}}") and v == key for k, v in e.attrib.items()) for e in root.iter() if isinstance(e.tag, str))

    def why_covered(self, name: str, code: str) -> str:
        if any(self._package.role(owner) in EDGES for owner, _ in self.places[name]):
            return "in a header, a footer or a slide master"
        if len(self._owners[code]) > 1 or self._times[code] > 1:
            return "the same picture is used more than once"
        return "nobody reviewed it"


def clean_pictures(package: Package, finder: Finder, settings: Settings, report: Report) -> None:
    uses = _Uses(package)
    sheet = ReviewSheet(settings)
    covered, keep = list(uses.linked), set()
    for number, name in enumerate(uses.places, 1):
        data = package.raw[name]
        code = picture_id(data)
        why = uses.why_covered(name, code)
        if code in settings.keep_pictures:
            clean = pictures.clean_picture(data, finder, settings, report)
            if clean is not None:
                package.raw[name] = clean
                keep.add(name)
                report.pictures_kept.append(f"picture {number}: kept on request, its own metadata removed")
                continue
            why = "kept on request, but this picture format cannot be cleaned"
        sheet.add(data, why)
        report.cover_picture(f"picture {number}", why)
        covered += [rel for _, rel in uses.places[name]]
    sheet.save()
    if covered:
        keep.add(_point_to_cover(package, covered))
    for name in [n for n in package.raw if is_picture(package, n) and n not in keep]:
        package.remove_part(name)
    drop_drawings(package, report)


def _point_to_cover(package: Package, relationships: list) -> str:
    """One plain grey picture stands in for every covered one."""
    part = f"{posixpath.dirname(package.main_part() or '') or 'word'}/{COVER_PART}"
    out = io.BytesIO()
    Image.new("RGB", (64, 64), pictures.COVER).save(out, "PNG")
    package.raw[part] = out.getvalue()
    package.add_type("png", "image/png")
    for rel in relationships:
        rel.set("Target", f"/{part}")
        rel.attrib.pop("TargetMode", None)
    return part


def _outlines(root) -> Iterator[object]:
    """Shapes drawn point by point, in the new and in the old way of drawing."""
    yield from root.iter(f"{{{A}}}custGeom")
    for shape in root.iter(f"{VML}shape", f"{VML}shapetype", f"{VML}polyline", f"{VML}curve"):
        kind = local(shape)
        # The outlines that come with the program are called _x0000_t75 and the like.
        if kind in {"polyline", "curve"} or shape.get("path") and not (kind == "shapetype" and re.fullmatch(r"_x0000_t\d+", shape.get("id", ""))):
            yield shape


def _holder(shape):
    """The whole drawing, with the copy that older programs show."""
    found = None
    for above in shape.iterancestors():
        if local(above) in {"sp", "cxnSp", "drawing", "wsp", "pict", "AlternateContent"}:
            found = above
        if local(above) in {"r", "spTree", "body", "hdr", "ftr"}:
            break
    return found


def drop_drawings(package: Package, report: Report) -> None:
    """A shape drawn point by point is often a logo. In a header it goes, elsewhere a person has to look."""
    drawn: Counter = Counter()
    removed = 0
    for name, root in package.xml.items():
        edge = package.role(name) in EDGES
        for shape in list(_outlines(root)):
            if not edge:
                drawn[_where(package, name)] += 1
                continue
            holder = _holder(shape)
            if holder is not None and holder.getparent() is not None:
                drop(holder)
                removed += 1
    if removed:
        report.pictures_covered.append(f"{removed} drawn shapes in headers, footers or slide masters: removed")
    if drawn:
        report.add(report.to_review, f"Drawn shapes can be a logo: look at {_places(drawn)}.")


# --- the whole file ------------------------------------------------------------------------------------


def _foreign_names(element) -> list[str]:
    """What the element and its attributes are called, if the format does not call them so. Nothing here cleans such a name, so the last check has to see it."""
    kind = etree.QName(element)
    names = [kind, *(etree.QName(key if key[0] == "{" else f"{{{kind.namespace}}}{key}" if kind.namespace else key) for key in element.attrib)]
    return [n.localname for n in names if n.text not in _SHARED_NAMES and not ((n.namespace or "").startswith(_OFFICE_NAMESPACES) and n.localname in FORMAT_NAMES)]


def everything_readable(package: Package) -> Iterator[tuple[str, str]]:
    """Every string a reader could pull out of the file, part by part."""
    for name, root in package.xml.items():
        texts = [p.text for p in paragraphs(root)]
        for element in root.iter():
            texts += [t for t in (element.text, element.tail) if t and t.strip()]
            if element.tag is etree.ProcessingInstruction:
                texts.append(element.target)
            if isinstance(element.tag, str):
                texts += _foreign_names(element)
                texts += [_font_words(v) if _is_font(element, key) else v for key, v in element.attrib.items() if key in _WORDS or _is_font(element, key) or not is_code(element, key, v)]
        # The sign keeps two texts apart. The words of two cells beside each other are no name.
        yield name, "\n\ufffc\n".join(texts)


def _own_namespaces(data: bytes) -> str:
    """The names that a program other than Office gives to its own kinds of elements. They cannot be changed, so a known name in them stops the file."""
    found = {pair for _, pair in etree.iterparse(io.BytesIO(data), events=("start-ns",), resolve_entities=False, no_network=True)}
    return "\n\ufffc\n".join(sorted({p for p, _ in found if p and not _is_office_prefix(p)} | {uri for _, uri in found if not _is_format_address(uri)}))


def check(target: Path, finder: Finder, extension: str) -> None:
    """Open the result again, and look for what was found and for anything that is plainly an address or a number of somebody."""
    again = open_clean(target, extension, Report())
    if set(again.raw) != set(Package(target).raw):
        raise AnonymizitError("a part of the result cannot be read again. Nothing was written.")
    for name, text in everything_readable(again):
        stop_on_leaks(finder.leaks(text), _where(again, name))
        stop_on_leaks(finder.leaks(_own_namespaces(again.raw[name])), _where(again, name))
        stop_on_leaks(contact_left(text.replace(hidden.DEAD_LINK, "")), _where(again, name))
    for name in again.raw:
        stop_on_leaks(finder.leaks(name), "the name of a part")


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    extension = source.suffix.lower()
    package = open_clean(source, extension, report)
    hidden.clean_properties(package, report)
    hidden.accept_changes(package, report)
    hidden.drop_hidden_text(package, report)
    hidden.count_hidden_slides(package, report)
    hidden.drop_controls(package, report)
    hidden.drop_fields(package, report)
    hidden.drop_notes(package, report)
    hidden.rename_things(package)
    hidden.clean_links(package, report)
    drop_embedded(package)
    clean_charts(package, settings, report)
    clean_text(package, finder, settings, report)
    clean_pictures(package, finder, settings, report)
    package.tidy()
    package.write(target)
    check(target, finder, extension)
    report.checked.append("The result was opened again, and what was found is in none of its parts")
