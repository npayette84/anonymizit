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
from .pdf_text import SHOW

KEEP_ROOT = {"/Type", "/Pages", "/PageMode", "/PageLayout", "/Lang", "/Outlines", "/ViewerPreferences", "/OCProperties", "/Version"}
KEEP_PAGE = {"/Type", "/Parent", "/Contents", "/Resources", "/MediaBox", "/CropBox", "/BleedBox", "/TrimBox", "/ArtBox", "/Rotate", "/UserUnit", "/Group"}
LOOSE_KEYS = ("/Metadata", "/PieceInfo", "/LastModified", "/OPI", "/Alternates", "/ActualText", "/Alt", "/E", "/Measure", "/PtData", "/AF", "/StructParent", "/StructParents")
# What these show becomes part of the page. Links, comments and handwriting go.
KEEP_NOTES = {"/Widget", "/FreeText", "/Stamp", "/Line", "/Square", "/Circle", "/Polygon", "/PolyLine", "/Highlight", "/Underline", "/StrikeOut", "/Squiggly"}
ATTACHED = {"/Filespec", "/EmbeddedFile"}


def open_pdf(source: Path) -> pikepdf.Pdf:
    try:
        return pikepdf.open(source)
    except pikepdf.PasswordError as error:
        raise Unsupported("this PDF is protected by a password") from error
    except pikepdf.PdfError as error:
        raise Unsupported("this PDF cannot be opened. It may be damaged") from error


def _nested(thing, depth: int = 0) -> Iterator[pikepdf.Object]:
    """An object and everything written inside it. What it only points to is an object of its own."""
    yield thing
    if depth > 20:
        return
    if isinstance(thing, pikepdf.Array):
        inside = list(thing)
    elif isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
        inside = [thing[key] for key in thing.keys()]
    else:
        return
    for item in inside:
        if isinstance(item, pikepdf.Object) and not item.is_indirect:
            yield from _nested(item, depth + 1)


def everything(pdf: pikepdf.Pdf) -> Iterator[pikepdf.Object]:
    for thing in pdf.objects:
        yield from _nested(thing)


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


def _clean_objects(pdf: pikepdf.Pdf) -> None:
    for thing in list(everything(pdf)):
        if not isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
            continue
        for key in LOOSE_KEYS:
            if key in thing:
                del thing[key]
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


def _check_pages(data: bytes, finder: Finder) -> None:
    document = pdfium.PdfDocument(data)
    try:
        for number in range(len(document)):
            text = document[number].get_textpage().get_text_range()
            for reading in (text, re.sub(r"\s*[\r\n]+\s*", " ", text)):
                stop_on_leaks(finder.leaks(reading), f"page {number + 1}")
                stop_on_leaks(contact_left(reading), f"page {number + 1}")
    finally:
        document.close()


def check(data: bytes, finder: Finder) -> None:
    """Read the finished file with another reader, then go through every object in it."""
    _check_pages(data, finder)
    with pikepdf.open(io.BytesIO(data)) as pdf:
        if set(pdf.trailer.keys()) & {"/Info", "/DocChecksum"}:
            raise AnonymizitError("file properties are still there")
        words = []
        for thing in everything(pdf):
            if isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)):
                if thing.get("/Type") in ATTACHED or "/EF" in thing:
                    raise Unsupported("a file is attached to this PDF in a way that cannot be removed yet")
                words += [str(key)[1:] for key in thing.keys()]
            if isinstance(thing, pikepdf.Stream) and thing.get("/Subtype") != "/Image" and not {"/Length1", "/N", "/FunctionType"} & set(thing.keys()):
                words.append(thing.read_bytes().decode("latin-1"))
            elif isinstance(thing, (pikepdf.String, pikepdf.Name)):
                words.append(str(thing).lstrip("/"))
        stop_on_leaks(finder.leaks("\n".join(words)), "the hidden parts of the PDF")
