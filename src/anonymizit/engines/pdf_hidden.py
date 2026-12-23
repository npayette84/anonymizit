"""Takes out what a PDF holds behind its pages, and looks at the result for anything left."""

from __future__ import annotations

import io
import re
from collections.abc import Iterator
from pathlib import Path

import pikepdf
import pypdfium2 as pdfium

from ..errors import AnonymizitError, Unsupported
from ..finders import Finder
from ..finders.patterns import contact_left
from ..pipeline import stop_on_leaks
from ..report import Report
from ..spelling import in_words
from .pdf_text import SHOW

KEEP_ROOT = {"/Type", "/Pages", "/PageMode", "/PageLayout", "/Lang", "/Outlines", "/ViewerPreferences", "/OCProperties", "/Version"}
KEEP_PAGE = {"/Type", "/Parent", "/Contents", "/Resources", "/MediaBox", "/CropBox", "/BleedBox", "/TrimBox", "/ArtBox", "/Rotate", "/UserUnit", "/Group"}
LOOSE_KEYS = ("/Metadata", "/PieceInfo", "/LastModified", "/OPI", "/Alternates", "/ActualText", "/Alt", "/Measure", "/PtData", "/AF", "/StructParent", "/StructParents")
# What these show becomes part of the page. Links, comments and handwriting go.
KEEP_NOTES = {"/Widget", "/FreeText", "/Stamp", "/Line", "/Square", "/Circle", "/Polygon", "/PolyLine", "/Highlight", "/Underline", "/StrikeOut", "/Squiggly"}
# In these lists the keys are names that the page uses: a letter, a font, a picture. "/Alt" can be one of them.
NAME_LISTS = {"/CharProcs", "/Font", "/XObject", "/ExtGState", "/ColorSpace", "/Pattern", "/Shading", "/Properties"}
_USUAL_INKS = {"/All", "/None", "/Cyan", "/Magenta", "/Yellow", "/Black", "/Red", "/Green", "/Blue"}
ATTACHED = {"/Filespec", "/EmbeddedFile"}


def open_pdf(source: Path) -> pikepdf.Pdf:
    try:
        return pikepdf.open(source)
    except pikepdf.PasswordError as error:
        raise Unsupported("this PDF is protected by a password") from error
    except pikepdf.PdfError as error:
        raise Unsupported("this PDF cannot be opened. It may be damaged") from error


def _placed(thing, key: str = "", depth: int = 0) -> Iterator[tuple[pikepdf.Object, str]]:
    """An object and everything written inside it, each with the key it stands under. What it only points to is an object of its own."""
    yield thing, key
    if depth > 20:
        return
    if isinstance(thing, pikepdf.Array):
        inside = [(item, "") for item in thing]
    elif isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
        inside = [(thing[name], name) for name in thing.keys()]
    else:
        return
    for item, name in inside:
        if isinstance(item, pikepdf.Object) and not item.is_indirect:
            yield from _placed(item, name, depth + 1)


def everything(pdf: pikepdf.Pdf) -> Iterator[pikepdf.Object]:
    for thing in pdf.objects:
        for item, _ in _placed(thing):
            yield item


# --- step by step -----------------------------------------------------------------------------------


def _flatten_notes(pdf: pikepdf.Pdf, report: Report) -> None:
    """Stamps and form fields become part of the page, where their text is cleaned like any other."""
    notes = signed = 0
    for page in pdf.pages:
        if "/Annots" not in page:
            continue
        kept = []
        for note in page.Annots:
            kind = str(note.get("/Subtype", ""))
            notes += kind != "/Widget"
            if kind == "/Ink" or (kind == "/Widget" and (note.get("/FT") or note.get("/Parent", {}).get("/FT")) == "/Sig"):
                signed += 1
            elif kind in KEEP_NOTES:
                kept.append(note)
        page.Annots = pikepdf.Array(kept)
    if notes:
        report.add(report.hidden_parts, f"{notes} links and notes")
    if signed:
        report.add(report.hidden_parts, "Signatures and handwriting on top of the pages")
    if any("/Annots" in page for page in pdf.pages):
        if "/AcroForm" in pdf.Root:
            report.add(report.hidden_parts, "Form fields: what they show is now plain text")
            pdf.generate_appearance_streams()
        pdf.flatten_annotations("screen")


def _clean_layers(pdf: pikepdf.Pdf, report: Report) -> None:
    layers = pdf.Root.get("/OCProperties", {})
    for number, layer in enumerate(layers.get("/OCGs", []), 1):
        layer.Name = pikepdf.String(f"Layer {number}")
        if "/Usage" in layer:
            del layer["/Usage"]
        report.add(report.hidden_parts, "Layer names")
    for setup in [layers.get("/D"), *layers.get("/Configs", [])]:
        for key in ("/Name", "/Creator", "/Order"):
            if setup is not None and key in setup:
                del setup[key]


def _is_layer(thing) -> bool:
    return isinstance(thing, pikepdf.Dictionary) and thing.get("/Type") in {"/OCG", "/OCMD"}


def _rename_inks(thing, names: dict[str, str]) -> None:
    """Special colours carry a name, and a brand colour can carry the brand's."""
    if not isinstance(thing, pikepdf.Array) or len(thing) < 4 or thing[0] not in ("/Separation", "/DeviceN"):
        return

    def new(name) -> pikepdf.Name:
        old = str(name)
        return pikepdf.Name(old if old in _USUAL_INKS else names.setdefault(old, f"/Colour{len(names) + 1}"))

    thing[1] = new(thing[1]) if thing[0] == "/Separation" else pikepdf.Array([new(name) for name in thing[1]])


def _clean_objects(pdf: pikepdf.Pdf) -> None:
    lists = {
        thing[key].objgen for thing in everything(pdf) if isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream))
        for key in NAME_LISTS if isinstance(thing.get(key), pikepdf.Dictionary) and thing[key].is_indirect
    }
    inks: dict[str, str] = {}
    for thing, place in [placed for item in pdf.objects for placed in _placed(item)]:
        _rename_inks(thing, inks)
        if not isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
            continue
        is_list = thing.objgen in lists if thing.is_indirect else place in NAME_LISTS
        for key in LOOSE_KEYS if not is_list else ():
            if key in thing:
                del thing[key]
        if thing.get("/Type") == "/OCG" and not str(thing.get("/Name", "")).startswith("Layer "):
            thing.Name = pikepdf.String("Layer")
        # Named lists of properties can hold text that replaces the text of the page.
        properties = thing.get("/Properties")
        if isinstance(properties, pikepdf.Dictionary):
            for key in list(properties.keys()):
                if not _is_layer(properties[key]):
                    properties[key] = pikepdf.Dictionary()
        fonts = thing.get("/Font")
        if isinstance(fonts, pikepdf.Dictionary):
            # Each font gets its own number, so that its letters can be counted.
            for key in list(fonts.keys()):
                if isinstance(fonts[key], pikepdf.Dictionary) and not fonts[key].is_indirect:
                    fonts[key] = pdf.make_indirect(fonts[key])


def _number_fonts(pdf: pikepdf.Pdf) -> None:
    """A font can be written into the page itself. As an object of its own it can be found by number."""
    for thing in list(everything(pdf)):
        fonts = thing.get("/Font") if isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)) else None
        if isinstance(fonts, pikepdf.Dictionary):
            for name, font in list(fonts.items()):
                if isinstance(font, pikepdf.Dictionary) and not font.is_indirect:
                    fonts[name] = pdf.make_indirect(font)


def strip_hidden(pdf: pikepdf.Pdf, report: Report) -> None:
    root = pdf.Root
    # Some programs also write a fingerprint of the original there.
    for key in list(pdf.trailer.keys()):
        if key not in {"/Root", "/Size", "/Encrypt"}:
            del pdf.trailer[key]
    report.add(report.hidden_parts, "Author, title, program, dates and other file properties")
    if "/AcroForm" in root and "/XFA" in root.AcroForm:
        raise Unsupported("this PDF is an XFA form, which cannot be cleaned yet")
    if any(isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)) and (thing.get("/Type") in ATTACHED or "/EF" in thing) for thing in pdf.objects):
        report.add(report.hidden_parts, "Files attached to the PDF")
    _flatten_notes(pdf, report)
    for key in list(root.keys()):
        if key not in KEEP_ROOT:
            del root[key]
    for page in pdf.pages:
        for key in list(page.keys()):
            if key not in KEEP_PAGE:
                del page.obj[key]
    _clean_layers(pdf, report)
    _clean_objects(pdf)
    _number_fonts(pdf)


# --- the outline --------------------------------------------------------------------------------------


def _outline(pdf: pikepdf.Pdf) -> Iterator[pikepdf.Dictionary]:
    seen, waiting = set(), [pdf.Root.get("/Outlines", {}).get("/First")]
    while waiting:
        item = waiting.pop()
        if item is None or item.objgen in seen:
            continue
        seen.add(item.objgen)
        yield item
        waiting += [item.get("/Next"), item.get("/First")]


def outline_titles(pdf: pikepdf.Pdf) -> list[str]:
    return [str(item.Title) for item in _outline(pdf) if "/Title" in item]


def clean_outline(pdf: pikepdf.Pdf, finder: Finder) -> None:
    for item in _outline(pdf):
        if "/Title" in item:
            item.Title = pikepdf.String(finder.clean(str(item.Title)))
        for key in ("/A", "/AA", "/SE"):
            if key in item:
                del item[key]
        if isinstance(item.get("/Dest"), (pikepdf.String, pikepdf.Name)):
            del item["/Dest"]  # a name for a place, and the list of those names is gone


def clean_font_names(pdf: pikepdf.Pdf, finder: Finder) -> None:
    """A company can have a font of its own, with its name in it. What is not in the file is shown in another font anyway."""
    for thing in everything(pdf):
        for key in ("/BaseFont", "/FontName") if isinstance(thing, pikepdf.Dictionary) else ():
            if isinstance(thing.get(key), pikepdf.Name) and finder.leaks(in_words(str(thing[key])[1:])):
                thing[key] = pikepdf.Name.Helvetica


# --- text in places that the page only points to --------------------------------------------------------


def _writes(stream: pikepdf.Stream) -> bool:
    try:
        return any(str(i.operator) in SHOW for i in pikepdf.parse_content_stream(stream))
    except pikepdf.PdfError:
        return True


def text_in_patterns(page) -> bool:
    """Repeating patterns, masks and drawn letters can hold text. No reader finds it there."""
    seen: set[tuple] = set()
    waiting = [(page.get("/Resources"), False)]
    while waiting:
        thing, special = waiting.pop()
        if not isinstance(thing, pikepdf.Object):
            continue
        if thing.is_indirect:
            if (thing.objgen, special) in seen:
                continue
            seen.add((thing.objgen, special))
        if isinstance(thing, pikepdf.Array):
            waiting += [(item, special) for item in thing]
        elif isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
            if special and isinstance(thing, pikepdf.Stream) and thing.get("/Subtype") != "/Image" and _writes(thing):
                return True
            waiting += [(thing[key], special or key in {"/Pattern", "/SMask", "/CharProcs"}) for key in thing.keys() if key not in {"/Parent", "/FontDescriptor", "/ToUnicode", "/ColorSpace"}]
    return False


# --- the last look ----------------------------------------------------------------------------------------


def leaking_pages(data: bytes, finder: Finder) -> dict[int, list[str]]:
    """Read the finished pages with another reader. Gives what can still be read, by page."""
    found: dict[int, list[str]] = {}
    document = pdfium.PdfDocument(data)
    try:
        for number in range(len(document)):
            text = document[number].get_textpage().get_text_range()
            readings = (text, re.sub(r"\s*[\r\n]+\s*", " ", text))
            leaks = sorted({leak for reading in readings for leak in [*finder.leaks(reading), *contact_left(reading)]})
            if leaks:
                found[number] = leaks
    finally:
        document.close()
    return found


def check(data: bytes, finder: Finder) -> None:
    """Read the finished file with another reader, then go through every object in it."""
    for number, leaks in leaking_pages(data, finder).items():
        stop_on_leaks(leaks, f"page {number + 1}")
    with pikepdf.open(io.BytesIO(data)) as pdf:
        if set(pdf.trailer.keys()) & {"/Info", "/DocChecksum"}:
            raise AnonymizitError("file properties are still there")
        words, code = [], []
        for thing in everything(pdf):
            if isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
                if thing.get("/Type") in ATTACHED or "/EF" in thing:
                    raise Unsupported("a file is attached to this PDF in a way that cannot be removed yet")
                words += [str(key)[1:] for key in thing.keys()]
            if isinstance(thing, pikepdf.Stream) and thing.get("/Subtype") != "/Image" and not {"/Length1", "/N", "/FunctionType"} & set(thing.keys()):
                code.append(thing.read_bytes().decode("latin-1"))
            elif isinstance(thing, (pikepdf.String, pikepdf.Name)):
                word = str(thing).lstrip("/")
                if isinstance(thing, pikepdf.String) or in_words(word):  # Times-Roman is no Roman
                    words.append(word)
        stop_on_leaks([*finder.leaks("\n\ufffc\n".join(words + code)), *contact_left("\n\ufffc\n".join(words))], "the hidden parts of the PDF")
