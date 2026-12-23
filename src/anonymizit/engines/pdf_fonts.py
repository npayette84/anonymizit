"""Builds the fonts of a PDF again from the letters that stay.

A PDF carries the letters it uses, often numbered in the order in which the text first used them.
A removed name can be read from that. The new font holds the remaining letters alone, sorted by what they mean.
"""

from __future__ import annotations

import io
import logging
from collections.abc import Callable
from dataclasses import dataclass

import pikepdf
from fontTools import agl
from fontTools.cffLib import CFFFontSet
from fontTools.encodings.StandardEncoding import StandardEncoding
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.cu2quPen import Cu2QuPen
from fontTools.pens.recordingPen import DecomposingRecordingPen
from fontTools.pens.transformPen import TransformPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.t1Lib import T1Font
from fontTools.ttLib import TTFont

from .pdf_hidden import everything

# It warns about dates and tables that no page needs.
logging.getLogger("fontTools").setLevel(logging.ERROR)

Letters = dict[int, tuple[str, float]]  # code: what it means, how wide it is
UNITS = 2048
_ENCODINGS = {"/WinAnsiEncoding": "cp1252", "/MacRomanEncoding": "mac_roman"}


class CannotRebuild(Exception):
    """This font is stored in a way that is not understood."""


@dataclass
class _Program:
    """The outlines in the file. find gives the names a letter can have in it, the likeliest first."""

    glyphs: dict
    find: Callable[[int], list[str]]
    scale: tuple
    curved: bool  # drawn with cubic curves

    def outline(self, code: int) -> DecomposingRecordingPen | None:
        for name in self.find(code):
            if name in self.glyphs:
                pen = DecomposingRecordingPen(self.glyphs)
                self.glyphs[name].draw(pen)
                return pen
        return None


# --- which letter a code means in the old font ----------------------------------------------------------


def _names(font) -> dict[int, str]:
    """The name of each code, as far as the PDF gives one."""
    encoding = font.get("/Encoding")
    base = encoding.get("/BaseEncoding") if isinstance(encoding, pikepdf.Dictionary) else encoding
    names: dict[int, str] = {}
    if str(base) in _ENCODINGS:
        for code in range(256):
            letter = bytes([code]).decode(_ENCODINGS[str(base)], "ignore")
            names[code] = agl.UV2AGL.get(ord(letter), "") if letter else ""
    elif str(base) == "/StandardEncoding":
        names = dict(enumerate(StandardEncoding))
    if isinstance(encoding, pikepdf.Dictionary):
        code = 0
        for item in encoding.get("/Differences", []):
            if isinstance(item, pikepdf.Name):
                names[code] = str(item)[1:]
                code += 1
            else:
                code = int(item)
    return {code: name for code, name in names.items() if name and name != ".notdef"}


def _truetype(font, data: bytes) -> _Program:
    tt = TTFont(io.BytesIO(data), fontNumber=0)
    order = tt.getGlyphOrder()
    tables = tt["cmap"].tables if "cmap" in tt else []

    def table(platform: int, encoding: int) -> dict:
        return next((t.cmap for t in tables if (t.platformID, t.platEncID) == (platform, encoding)), {})

    symbol, mac, windows = table(3, 0), table(1, 0), table(3, 1) or table(3, 10) or table(0, 3)
    names = _names(font)
    encoding = font.get("/Encoding")
    # The same choice that PDF readers make. Many programs call a font symbolic and give it an ordinary encoding.
    ordinary = isinstance(encoding, pikepdf.Name) and str(encoding) in _ENCODINGS or not int(font.get("/FontDescriptor", {}).get("/Flags", 4)) & 4

    def built_in(code: int) -> list[str]:
        return [name for name in (symbol.get(code), symbol.get(0xF000 + code), symbol.get(0xF100 + code), mac.get(code)) if name]

    def by_name(code: int) -> list[str]:
        name = names.get(code)
        if not name:
            return []
        letter = agl.toUnicode(name)
        found = [windows.get(ord(letter))] if len(letter) == 1 else []
        if len(letter) == 1:
            found += [mac.get(b) for b in letter.encode("mac_roman", "ignore")]
        return [n for n in [*found, name] if n]

    def find(code: int) -> list[str]:
        found = by_name(code) + built_in(code) if ordinary and names else built_in(code) + by_name(code)
        if not found and windows.get(code):
            found = [windows[code]]
        return found or (order[code : code + 1] if not tables else [])

    size = UNITS / tt["head"].unitsPerEm
    return _Program(tt.getGlyphSet(), find, (size, 0, 0, size, 0, 0), "glyf" not in tt)


def _cid_truetype(font, below, data: bytes) -> _Program:
    program = _truetype(font, data)
    tt = TTFont(io.BytesIO(data), fontNumber=0)
    order = tt.getGlyphOrder()
    table = below.get("/CIDToGIDMap")
    places = table.read_bytes() if isinstance(table, pikepdf.Stream) else None

    def find(cid: int) -> list[str]:
        at = cid if places is None else int.from_bytes(places[2 * cid : 2 * cid + 2], "big")
        return order[at : at + 1]

    program.find = find
    return program


def _postscript(font, glyphs, built_in: dict[int, str], matrix) -> _Program:
    names = _names(font)

    def find(code: int) -> list[str]:
        name = names.get(code)
        other = [agl.UV2AGL[ord(letter)]] if name and len(letter := agl.toUnicode(name)) == 1 and ord(letter) in agl.UV2AGL else []
        return [n for n in (name, *other, built_in.get(code)) if n]

    return _Program(glyphs, find, tuple(v * UNITS for v in matrix), True)


def _cff(font, below, data: bytes) -> _Program:
    fonts = CFFFontSet()
    fonts.decompile(io.BytesIO(data), None)
    top = fonts.topDictIndex[0]
    glyphs = {name: top.CharStrings[name] for name in top.CharStrings.keys()}
    matrix = getattr(top, "FontMatrix", [0.001, 0, 0, 0.001, 0, 0])
    if below is None:
        encoding = top.Encoding if isinstance(top.Encoding, list) else StandardEncoding
        return _postscript(font, glyphs, dict(enumerate(encoding)), matrix)
    if hasattr(top, "ROS"):
        inner = getattr(top.FDArray[0], "FontMatrix", None)
        if inner and inner[0] != 0.001 and getattr(top, "FontMatrix", None) in (None, [1, 0, 0, 1, 0, 0]):
            matrix = inner
        elif matrix[0] == 1:
            matrix = [0.001, 0, 0, 0.001, 0, 0]
        return _Program(glyphs, lambda cid: [f"cid{cid:05d}"] if cid else [".notdef"], tuple(v * UNITS for v in matrix), True)
    order = top.charset
    return _Program(glyphs, lambda cid: order[cid : cid + 1], tuple(v * UNITS for v in matrix), True)


def _type1(font, data: bytes) -> _Program:
    if b"cleartomark" not in data[-600:]:
        data += b"\n" + (b"0" * 64 + b"\n") * 8 + b"cleartomark\n"
    old = T1Font.__new__(T1Font)
    old.encoding, old.data = "latin-1", data
    glyphs = old.getGlyphSet()
    encoding = old["Encoding"]
    return _postscript(font, glyphs, dict(enumerate(encoding if isinstance(encoding, list) else StandardEncoding)), old["FontMatrix"])


def _program(font) -> tuple[_Program, pikepdf.Object]:
    below = font.DescendantFonts[0] if font.get("/Subtype") == "/Type0" else None
    facts = (below if below is not None else font).get("/FontDescriptor")
    if "/FontFile2" in facts:
        data = facts.FontFile2.read_bytes()
        return (_truetype(font, data) if below is None else _cid_truetype(font, below, data)), facts
    if "/FontFile3" in facts:
        data = facts.FontFile3.read_bytes()
        if data[:4] in {b"OTTO", b"\0\1\0\0", b"true"}:
            tt = TTFont(io.BytesIO(data))
            if "CFF " not in tt:
                return (_truetype(font, data) if below is None else _cid_truetype(font, below, data)), facts
            data = tt.reader["CFF "]
        return _cff(font, below, data), facts
    return _type1(font, facts.FontFile.read_bytes()), facts


# --- the new font -----------------------------------------------------------------------------------------


def _drawn(program: _Program, code: int, text: str):
    pen = TTGlyphPen(None)
    outline = program.outline(code)
    if outline is None:
        if text.strip() or not text:
            raise CannotRebuild(f"no outline for a letter in {type(program.glyphs).__name__}")
        return pen.glyph()
    target = Cu2QuPen(pen, max_err=1.0, reverse_direction=True) if program.curved else pen
    outline.replay(target if program.scale == (1, 0, 0, 1, 0, 0) else TransformPen(target, program.scale))
    return pen.glyph()


def _coarse(size) -> int:
    return round(float(size) / 100) * 100


def _font_file(glyphs: list, widths: list[float], facts) -> bytes:
    names = [".notdef", *(f"g{n}" for n in range(1, len(glyphs) + 1))]
    builder = FontBuilder(UNITS, isTTF=True)
    builder.setupGlyphOrder(names)
    builder.setupCharacterMap({})
    outlines = dict(zip(names, [TTGlyphPen(None).glyph(), *glyphs]))
    builder.setupGlyf(outlines)
    table = builder.font["glyf"]
    builder.setupHorizontalMetrics({name: (min(65535, max(0, round(width * UNITS / 1000))), getattr(table[name], "xMin", 0)) for name, width in zip(names, [0.0, *widths])})
    builder.setupHorizontalHeader(ascent=round(_coarse(facts.get("/Ascent", 800)) * UNITS / 1000), descent=round(_coarse(facts.get("/Descent", -200)) * UNITS / 1000))
    builder.setupPost(keepGlyphNames=False)
    builder.font.recalcTimestamp = False
    builder.updateHead(created=3_000_000_000, modified=3_000_000_000)  # a fixed day, so that the file does not say when it was made
    out = io.BytesIO()
    builder.save(out)
    return out.getvalue()


def _meanings(texts: dict[int, str], digits: int = 4) -> bytes:
    """The table that lets people search and copy the text."""
    rows = [f"<{code:0{digits}X}> <{text.encode('utf-16-be').hex().upper()}>" for code, text in texts.items() if text]
    blocks = [rows[i : i + 100] for i in range(0, len(rows), 100)]
    body = "\n".join(f"{len(block)} beginbfchar\n" + "\n".join(block) + "\nendbfchar" for block in blocks)
    return (
        "/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
        f"/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<{'0' * digits}> <{'F' * digits}>\nendcodespacerange\n"
        f"{body}\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n"
    ).encode("ascii")


def _rebuild(pdf: pikepdf.Pdf, font, letters: Letters, number: int) -> dict[int, bytes]:
    program, facts = _program(font)
    # The order says nothing about the old text.
    codes = sorted(letters, key=lambda code: (letters[code], code))
    glyphs = [_drawn(program, code, letters[code][0]) for code in codes]
    widths = [letters[code][1] for code in codes]
    name = pikepdf.Name(f"/AAAAAA+Font{number}")
    # Some programs measure these on the letters they use, so only rounded or usual sizes are kept.
    new_facts = pikepdf.Dictionary(
        Type=pikepdf.Name.FontDescriptor, FontName=name, Flags=int(facts.get("/Flags", 4)) & ~32 | 4, ItalicAngle=round(float(facts.get("/ItalicAngle", 0))),
        Ascent=_coarse(facts.get("/Ascent", 800)), Descent=_coarse(facts.get("/Descent", -200)), CapHeight=700, StemV=80, FontBBox=pikepdf.Array([-500, -500, 1500, 1200]),
    )
    new_facts.FontFile2 = pdf.make_stream(_font_file(glyphs, widths, facts))
    below = pikepdf.Dictionary(
        Type=pikepdf.Name.Font, Subtype=pikepdf.Name.CIDFontType2, BaseFont=name, CIDToGIDMap=pikepdf.Name.Identity, DW=0,
        CIDSystemInfo=pikepdf.Dictionary(Registry="Adobe", Ordering="Identity", Supplement=0), FontDescriptor=pdf.make_indirect(new_facts),
        W=pikepdf.Array([1, pikepdf.Array([round(width, 3) for width in widths])]),
    )
    meanings = pdf.make_stream(_meanings({at: letters[code][0] for at, code in enumerate(codes, 1)}))
    for key in list(font.keys()):
        del font[key]
    font.Type, font.Subtype, font.BaseFont, font.Encoding = pikepdf.Name.Font, pikepdf.Name.Type0, name, pikepdf.Name("/Identity-H")
    font.DescendantFonts, font.ToUnicode = pikepdf.Array([pdf.make_indirect(below)]), meanings
    return {code: at.to_bytes(2, "big") for at, code in enumerate(codes, 1)}


def _number_again(pdf: pikepdf.Pdf, font, letters: Letters, scale: float = 1.0) -> dict[int, bytes]:
    """New one-byte codes in an order that says nothing. The caller has read what it needs from the old ones."""
    codes = sorted(letters, key=lambda code: (letters[code], code))
    first = 33  # a space gets an extra step on some pages, a letter must not
    if len(codes) > 200:
        raise CannotRebuild("too many letters for one byte")
    font.ToUnicode = pdf.make_stream(_meanings({at: letters[code][0] for at, code in enumerate(codes, first)}, digits=2))
    font.FirstChar, font.LastChar = first, first + len(codes) - 1
    font.Widths = pikepdf.Array([round(letters[code][1] * scale, 5) for code in codes])
    return {code: bytes([at]) for at, code in enumerate(codes, first)}


def _rebuild_type3(pdf: pikepdf.Pdf, font, letters: Letters) -> dict[int, bytes]:
    """A font whose letters are small drawings in the PDF itself."""
    names = _names(font)
    old = {code: font.CharProcs.get(f"/{names.get(code, '')}") for code in letters}
    if any(old[code] is None and (letters[code][0].strip() or not letters[code][0]) for code in letters):
        raise CannotRebuild("letters without a drawing")
    new = _number_again(pdf, font, letters, 1 / 1000 / (abs(float(font.get("/FontMatrix", [0.001])[0])) or 0.001))
    order = sorted(new, key=new.get)
    font.CharProcs = pikepdf.Dictionary({f"/g{new[code][0]}": old[code] for code in order if old[code] is not None})
    font.Encoding = pikepdf.Dictionary(Type=pikepdf.Name.Encoding, Differences=pikepdf.Array([new[order[0]][0], *(pikepdf.Name(f"/g{new[code][0]}") for code in order)]))
    for key in ("/Name", "/FontDescriptor", "/BaseFont"):
        if key in font:
            del font[key]
    return new


def _trim(pdf: pikepdf.Pdf, font, letters: Letters) -> dict[int, bytes] | None:
    """A font that is not in the file, like Helvetica. Only its lists of codes can say what was there."""
    if font.get("/Subtype") == "/Type0":
        if font.get("/Encoding") != "/Identity-H":
            raise CannotRebuild("a two-part font with its own codes")
        below = font.DescendantFonts[0]
        below.W = pikepdf.Array([x for code in sorted(letters) for x in (code, pikepdf.Array([round(letters[code][1], 3)]))])
        font.ToUnicode = pdf.make_stream(_meanings({code: letters[code][0] for code in sorted(letters)}))
        return None
    encoding = font.get("/Encoding")
    if isinstance(encoding, pikepdf.Dictionary) and "/Differences" in encoding:
        # Codes that a program gave out itself, often in the order of the text.
        names = _names(font)
        if any(code not in names for code in letters):
            raise CannotRebuild("letters without a name")
        new = _number_again(pdf, font, letters)
        order = sorted(new, key=new.get)
        font.Encoding = pikepdf.Dictionary(Type=pikepdf.Name.Encoding, Differences=pikepdf.Array([new[order[0]][0], *(pikepdf.Name(f"/{names[code]}") for code in order)]))
        return new
    if "/Widths" in font:
        codes = sorted(letters)
        font.FirstChar, font.LastChar = codes[0], codes[-1]
        font.Widths = pikepdf.Array([round(letters[code][1], 3) if code in letters else 0 for code in range(codes[0], codes[-1] + 1)])
    if "/ToUnicode" in font:
        font.ToUnicode = pdf.make_stream(_meanings({code: letters[code][0] for code in sorted(letters)}, digits=2))
    return None


def _fonts(pdf: pikepdf.Pdf) -> dict[int, pikepdf.Dictionary]:
    """Every font a page can choose, whether it says that it is a font or not."""
    found = {}
    for thing in everything(pdf):
        fonts = thing.get("/Font") if isinstance(thing, (pikepdf.Dictionary, pikepdf.Stream)) else None
        if isinstance(fonts, pikepdf.Dictionary):
            found |= {font.objgen[0]: font for font in (fonts[key] for key in fonts.keys()) if isinstance(font, pikepdf.Dictionary)}
    return found


def _is_inside(font) -> bool:
    below = font.DescendantFonts[0] if font.get("/Subtype") == "/Type0" else font
    return any(key in below.get("/FontDescriptor", {}) for key in ("/FontFile", "/FontFile2", "/FontFile3"))


def rebuild(pdf: pikepdf.Pdf, used: dict[int, Letters]) -> tuple[dict[int, dict[int, bytes]], set[int]]:
    """New fonts in the place of the old ones. Gives the new code of every letter, and the fonts that could not be done."""
    codes: dict[int, dict[int, bytes]] = {}
    failed: set[int] = set()
    fonts = _fonts(pdf)
    failed |= {number for number in used if number not in fonts}
    for number, font in sorted(fonts.items()):
        letters = used.get(number)
        if not letters:
            # No letter of it is left.
            for key in list(font.keys()):
                del font[key]
            font.Type, font.Subtype, font.BaseFont = pikepdf.Name.Font, pikepdf.Name.Type1, pikepdf.Name.Helvetica
            continue
        try:
            if font.get("/Subtype") == "/Type3":
                codes[number] = _rebuild_type3(pdf, font, letters)
            elif _is_inside(font):
                codes[number] = _rebuild(pdf, font, letters, len(codes) + 1)
            elif (new := _trim(pdf, font, letters)) is not None:
                codes[number] = new
        except Exception:  # a broken font can fail in any way, and every way means the same here
            failed.add(number)
    return codes, failed
