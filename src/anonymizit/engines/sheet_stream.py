"""Streaming OOXML (.xlsx/.xlsm) engine for large workbooks and multiplicative scaling.

Streams worksheet and PivotCache XML in 4 MB chunks so workbooks well beyond the
40 MB DOM cap can be anonymized with constant memory, while preserving formulas,
PivotTables, accounting balances (Debits == Credits in scale mode), and Anonymizit's
security invariants (stripping hidden parts, covering unreviewed images, and checking
the written file for leaks).
"""

from __future__ import annotations

import codecs
import hashlib
import html
import io
import math
import posixpath
import random
import re
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree
from PIL import Image

from ..errors import Unsupported
from ..finders import Block, Finder
from ..finders.patterns import contact_left
from ..pictures import ReviewSheet, picture_id
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings
from ..sheets.formula import NotReadable, Piece, quote_sheet, rewrite, unquote_sheet
from .office import chart_strings, loose_words, paragraphs
from .ooxml import MACRO_WORKBOOK, MAX_UNPACKED, MAX_XML, WORKBOOK, parse
from .sheet_charts import forget_cells
from .sheet_classify import (
    NS_MAIN,
    PROTECTED_TOKENS,
    ColumnRole,
    HeaderClassifier,
    IDPseudonymizer,
    NumberFormatKind,
    StyleClassifier,
    find_hardcoded_numeric_constants,
    is_id_number,
    names_a_number,
    should_scale_number,
    sync_formula_string_literals,
)
from .sheet_text import header_texts, one_of_a_kind, put_header

NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_STREAM_CHUNK_SIZE = 4 * 1024 * 1024
_SCALE_MIN = 0.35
_SCALE_MAX = 1.85
_AVOID_NEAR_ONE = 0.12
_HARDCODED_THRESHOLD = 1000.0
_ZIP_EPOCH = (1980, 1, 1, 0, 0, 0)

# Compiled regexes for fast streaming worksheet & PivotCache XML patching.
_CELL_RE = re.compile(r"<c\b([^/>]*)>(.*?)</c>", re.DOTALL)
_ATTR_R_RE = re.compile(r'\br="([A-Z]+)(\d+)"')
_ATTR_S_RE = re.compile(r'\bs="(\d+)"')
_ATTR_T_RE = re.compile(r'\bt="([^"]+)"')
_FORMULA_TAG_RE = re.compile(r"(<f\b[^>]*>)(.*?)(</f>)|<f\b[^/>]*/>", re.DOTALL)
_VALUE_TAG_RE = re.compile(r"<v>([^<]*)</v>")
_INLINE_T_RE = re.compile(r"(<t\b[^>]*>)(.*?)(</t>)", re.DOTALL)
_SI_RE = re.compile(r"<si\b[^>]*>(.*?)</si>", re.DOTALL)
_PIVOT_RECORD_CHILD_RE = re.compile(r'<([a-zA-Z]+)\b((?:[^>"\']|"[^"]*"|\'[^\']*\')*)(?:/>|>(.*?)</\1>)', re.DOTALL)
_PIVOT_N_TAG_RE = re.compile(r'<n\b((?:[^>"\']|"[^"]*"|\'[^\']*\')*)(/>|>)', re.DOTALL)
_PIVOT_S_TAG_RE = re.compile(r'<s\b((?:[^>"\']|"[^"]*"|\'[^\']*\')*)(/>|>)', re.DOTALL)
_ATTR_V_RE = re.compile(r'\bv="([^"]*)"')
_ATTR_MIN_RE = re.compile(r'\bminValue="([^"]*)"')
_ATTR_MAX_RE = re.compile(r'\bmaxValue="([^"]*)"')
# Formulas outside the cells: rules, lists, named cells, columns of tables.
_LOOSE_FORMULA_RE = re.compile(r"(<(?:\w+:)?(?:f|formula|formula1|formula2|definedName|calculatedColumnFormula|totalsRowFormula)\b[^>]*(?<!/)>)([^<]*)(?=</)")
_HYPERLINK_RE = re.compile(r"<(?:\w+:)?hyperlink\b[^>]*>")
_PAGE_HEADER_RE = re.compile(r"([^<>]*)(?=</(?:\w+:)?(?:odd|even|first)(?:Header|Footer)>)")
# What a filter shows, and a typed list of what a cell may hold.
_LISTED_RE = re.compile(r'<(?:\w+:)?(?:customF|f)ilter\b[^>]*>|<(?:\w+:)?formula1>(?:"|&quot;)[^<]*')
_NUMERIC_ONLY_RE = re.compile(r"^[\s\d.,+\-%$()]+$")

_BANNER_PII_LABELS = (
    "hierarchy id",
    "consolidation coa",
    "company",
    "entity",
    "organization",
    "client",
    "prepared by",
    "reviewed by",
    "approved by",
    "owner",
)

# Parts stripped by streaming mode, matching ooxml.py:_GONE (excluding pivotTable/pivotCache, which are sanitized in-place).
_STRIPPED_RULES: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"^xl/(?:comments|threadedComments/|persons/)", re.I), "Comments and who wrote them"),
    (re.compile(r"^xl/externalLinks/", re.I), "Links to other files, with the copies of their cells"),
    (re.compile(r"^xl/(?:slicers|slicerCaches|timelines|timelineCaches)/", re.I), "Slicers and timelines"),
    (re.compile(r"^(?:customXml/|docProps/custom\.xml$)", re.I), "Custom data stored behind the document"),
    (re.compile(r"^docMetadata/", re.I), "The label that says which organization the file belongs to"),
    (re.compile(r"^xl/embeddings/", re.I), "Files stored inside the document, chart data sheets included"),
    (re.compile(r"^xl/activeX/", re.I), "ActiveX controls"),
    (re.compile(r"^(?:xl/)?customUI/", re.I), "Buttons that the file adds to the ribbon"),
    (re.compile(r"^xl/(?:ctrlProps/|drawings/vmlDrawing)", re.I), "Buttons, form controls and pictures in headers"),
    (re.compile(r"^xl/(?:connections\.xml|queryTables/|xmlMaps\.xml|volatileDependencies\.xml|revisions/|richData/)", re.I), "Queries, connections, data models and older versions"),
    (re.compile(r"^docProps/thumbnail", re.I), "The preview picture of the first page"),
)
_MACRO_PARTS_RE = re.compile(r"^xl/(?:vbaProject\.bin|vbaData\.xml|vbaProjectSignature\.bin)$", re.I)
_MACRO_SHEETS_RE = re.compile(r"^xl/(?:macrosheets|dialogsheets|intlmacrosheets)/", re.I)
_DATA_MODEL_RE = re.compile(r"^xl/model/", re.I)
_MEDIA_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}

_EMPTY_CORE = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
    b' xmlns:dc="http://purl.org/dc/elements/1.1/"/>'
)
_EMPTY_APP = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>'
)


def _cover_png() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (64, 64), (160, 160, 160)).save(buf, format="PNG")
    return buf.getvalue()


_GREY_COVER_PNG = _cover_png()


def needs_streaming(source: Path, settings: Settings) -> tuple[bool, str | None]:
    """Return `(use_streaming, fallback_reason)` for an `.xlsx` or `.xlsm` workbook."""
    if settings.numbers in {"scale", "jitter"}:
        return True, None
    try:
        with zipfile.ZipFile(source, "r") as zf:
            xml_bytes = sum(
                info.file_size
                for info in zf.infolist()
                if info.filename.lower().endswith((".xml", ".rels", ".vml"))
            )
    except zipfile.BadZipFile:
        return False, None
    if xml_bytes > MAX_XML:
        return True, "large"
    return False, None


def _xml_escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _xml_unescape(text: str) -> str:
    return html.unescape(text)


def _format_scaled_number(value: float) -> str:
    rounded = round(value, 6)
    if rounded == 0.0:
        return "0"
    if rounded == math.trunc(rounded) and abs(rounded) < 1e15:
        return str(int(rounded))
    s = f"{rounded:.6f}".rstrip("0").rstrip(".")
    return s if s and s != "-0" else "0"


def _pick_uniform_scale(rng: random.Random) -> float:
    for _ in range(100):
        k = rng.uniform(_SCALE_MIN, _SCALE_MAX)
        if abs(k - 1.0) >= _AVOID_NEAR_ONE:
            return round(k, 6)
    return round(rng.uniform(_SCALE_MIN, _SCALE_MAX), 6)


def _stream_seed(zf: zipfile.ZipFile, settings: Settings, seed: bytes | None) -> bytes:
    if seed is not None:
        return seed
    if settings.seed is not None:
        return hashlib.sha256(str(settings.seed).encode()).digest()
    digest = hashlib.sha256()
    for info in sorted(zf.infolist(), key=lambda i: i.filename):
        digest.update(f"{info.filename}:{info.file_size}:{info.CRC}\0".encode())
    return digest.digest()


class _FinderTextAdapter:
    """Routes streaming workbook strings through Anonymizit's Finder with memoization."""

    def __init__(self, finder: Finder, report: Report) -> None:
        self._finder = finder
        self._report = report
        self._cache: dict[tuple[bool, str, str], str] = {}
        self.changed_mapping: dict[str, str] = {}

    @staticmethod
    def _is_protected(text: str) -> bool:
        stripped = text.strip()
        if not stripped:
            return True
        if stripped.upper() in PROTECTED_TOKENS:
            return True
        return bool(_NUMERIC_ONLY_RE.match(stripped))

    def anonymize(self, text: str, *, force_pii: bool = False, kind: str = "NAME") -> str:
        if not text:
            return text
        if not force_pii and self._is_protected(text):
            return text

        key = (force_pii, kind, text)
        cached = self._cache.get(key)
        if cached is not None:
            return cached

        spans = self._finder.spans(text, cell=True)
        if spans:
            result = text
            for span in reversed(spans):
                result = result[: span.start] + self._finder.replacement(span) + result[span.end :]
                self._report.replaced[span.kind] += 1
        elif force_pii:
            stripped = text.strip()
            if not stripped or stripped.upper() in PROTECTED_TOKENS:
                result = text
            else:
                self._finder.teach(kind, stripped)
                label = self._finder.labels.label(kind, stripped, exact_case=" " not in stripped)
                if self._finder.settings.text == "remove":
                    result = ""
                elif self._finder.settings.text == "box":
                    result = "█" * max(3, min(12, len(stripped)))
                else:
                    result = label
                self._report.replaced[kind] += 1
        else:
            result = text

        self._cache[key] = result
        if result != text:
            self.changed_mapping[text] = result
        return result


class _SheetNames:
    """New names for sheets whose old name says too much, and the same formulas with those names in them."""

    def __init__(self, names: list[str], adapter: _FinderTextAdapter) -> None:
        self._new: dict[str, str] = {}
        taken: set[str] = set()
        for number, name in enumerate(names, 1):
            clean = adapter.anonymize(name)
            if clean != name:
                clean = re.sub(r"[\[\]:*?/\\]", " ", clean).strip().strip("'")[:31] or f"Sheet {number}"
            clean = one_of_a_kind(clean, taken, 31, " ")
            if clean != name:
                self._new[name.casefold()] = clean
        self._written = tuple(name.replace("'", "''") for name in self._new)

    def name(self, old: str) -> str:
        return self._new.get(old.casefold(), old)

    def formula(self, text: str) -> str:
        folded = text.casefold()
        if not any(name in folded for name in self._written):
            return text
        try:
            return rewrite(text, self._piece)
        except NotReadable:
            return text  # the check of the written file stops here if a name is still in it

    def _piece(self, piece: Piece, _before: Piece | None) -> str:
        if piece.kind == "string" and "!" in piece.text:  # INDIRECT("'Old name'!A1")
            return '"' + self.link(piece.text[1:-1].replace('""', '"')).replace('"', '""') + '"'
        if piece.kind != "sheet":
            return piece.text
        old = unquote_sheet(piece.text)
        names = [old] if old.casefold() in self._new else old.split(":")
        new = [self.name(name) for name in names]
        return piece.text if new == names else quote_sheet(":".join(new))

    def link(self, text: str) -> str:
        """A place in this file, with or without the # that some links have in front."""
        return "#" + self.formula(text[1:]) if text.startswith("#") else self.formula(text)

    def attribute(self, tag: str, key: str) -> str:
        """A tag whose attribute is a place in this file."""
        return re.sub(rf'(\b{key}=")([^"]*)(?=")', lambda m: m[1] + _xml_escape(self.link(_xml_unescape(m[2]))), tag)

    def loose_formulas(self, xml: str) -> str:
        return _LOOSE_FORMULA_RE.sub(lambda m: m[1] + _xml_escape(self.formula(_xml_unescape(m[2]))), xml) if self._new else xml


def _clean_header(header: str, adapter: _FinderTextAdapter) -> str:
    """&CAcme is the code for the middle of the page and a name. Read as one word, nobody finds the name."""
    for part, text in header_texts(header):
        new = adapter.anonymize(text)
        if new != text:
            header = put_header(header, part, new.replace("&", "&&"))
    return header


def _load_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    strings: list[str] = []
    si_tag = f"{{{NS_MAIN}}}si"
    with zf.open("xl/sharedStrings.xml") as f:
        for _, el in ET.iterparse(f, events=("end",)):
            if el.tag == si_tag:
                strings.append("".join(el.itertext()))
                el.clear()
    return strings


def _parse_workbook_sheets(zf: zipfile.ZipFile) -> list[tuple[str, str, bool]]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
    sheets: list[tuple[str, str, bool]] = []
    for sh in wb.findall(f".//{{{NS_MAIN}}}sheet"):
        name = sh.attrib["name"]
        rid = sh.attrib[f"{{{NS_REL}}}id"]
        target = rmap.get(rid, "")
        if target.startswith("/"):
            member = target.lstrip("/")
        elif target.startswith("xl/"):
            member = target
        else:
            member = posixpath.normpath(posixpath.join("xl", target))
        is_hidden = sh.attrib.get("state", "visible") != "visible"
        sheets.append((name, member, is_hidden))
    return sheets


def _scan_sheet_headers_and_pii_indices(
    zf: zipfile.ZipFile,
    member: str,
    shared_strings: list[str],
    header_classifier: HeaderClassifier,
    *,
    pseudonymize_ids: bool,
    max_header_rows: int = 15,
) -> tuple[dict[str, ColumnRole], dict[str, str], dict[str, int], dict[int, str], dict[str, int]]:
    """Detect column roles from top rows and map PII shared-string indices to label kinds."""
    col_roles: dict[str, ColumnRole] = {}
    col_headers: dict[str, str] = {}
    header_row_by_col: dict[str, int] = {}
    pii_ss_kinds: dict[int, str] = {}
    id_floors: dict[str, int] = {}
    titled: set[str] = set()

    with zf.open(member) as f:
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        buf = ""
        rows_seen = 0
        while rows_seen < max_header_rows:
            chunk = f.read(65536)
            if not chunk:
                buf += decoder.decode(b"", final=True)
                break
            buf += decoder.decode(chunk)
            while "</row>" in buf and rows_seen < max_header_rows:
                row_xml, buf = buf.split("</row>", 1)
                rows_seen += 1
                row_cells: list[tuple[str, int, str, int | None]] = []
                for cm in _CELL_RE.finditer(row_xml):
                    attrs, body = cm.group(1), cm.group(2)
                    rm = _ATTR_R_RE.search(attrs)
                    if not rm:
                        continue
                    col, row_num = rm.group(1), int(rm.group(2))
                    tm = _ATTR_T_RE.search(attrs)
                    cell_type = tm.group(1) if tm else ""
                    text = ""
                    ss_idx: int | None = None
                    if cell_type == "s":
                        vm = _VALUE_TAG_RE.search(body)
                        if vm:
                            try:
                                idx = int(vm.group(1))
                                if 0 <= idx < len(shared_strings):
                                    text = shared_strings[idx]
                                    ss_idx = idx
                            except ValueError:
                                pass
                    elif cell_type == "inlineStr":
                        text = _xml_unescape("".join(m.group(2) for m in _INLINE_T_RE.finditer(body)))
                    row_cells.append((col, row_num, text, ss_idx))

                if row_cells and len(row_cells) <= 4:
                    first_norm = row_cells[0][2].strip().lower().rstrip(":")
                    if any(lbl in first_norm for lbl in _BANNER_PII_LABELS):
                        banner_kind = "PERSON" if any(w in first_norm for w in ("prepared", "reviewed", "approved", "owner")) else "COMPANY"
                        for _, _, _, sidx in row_cells[1:]:
                            if sidx is not None:
                                pii_ss_kinds.setdefault(sidx, banner_kind)

                in_a_row = len(row_cells) > 1
                for col, row_num, text, _ in row_cells:
                    if not text or (col in col_headers and not (in_a_row and col in titled)):
                        continue
                    role = header_classifier.classify_header(text)
                    floor = header_classifier.id_floor(text)
                    if role == ColumnRole.UNKNOWN and (floor is None or not in_a_row):
                        continue
                    col_roles[col], col_headers[col], header_row_by_col[col] = role, text.strip(), row_num
                    id_floors.pop(col, None)
                    # A title stands alone in its row, and the heading below it says more about the column.
                    (titled.discard if in_a_row else titled.add)(col)
                    if floor is not None and (in_a_row or role == ColumnRole.PSEUDONYM_ID or names_a_number(text)):
                        id_floors[col] = floor

    target_roles = {ColumnRole.PII_TEXT}
    if pseudonymize_ids:
        target_roles.add(ColumnRole.PSEUDONYM_ID)
    pii_cols = {c for c, role in col_roles.items() if role in target_roles}
    if pii_cols:
        col_kind = {
            c: ("REFERENCE" if col_roles[c] == ColumnRole.PSEUDONYM_ID else header_classifier.pii_kind(col_headers.get(c, "")))
            for c in pii_cols
        }

        def _collect(segment: str) -> None:
            for cm in _CELL_RE.finditer(segment):
                attrs, body = cm.group(1), cm.group(2)
                tm = _ATTR_T_RE.search(attrs)
                if not tm or tm.group(1) != "s":
                    continue
                rm = _ATTR_R_RE.search(attrs)
                if not rm:
                    continue
                col, row_num = rm.group(1), int(rm.group(2))
                if col in pii_cols and row_num > header_row_by_col.get(col, 1):
                    vm = _VALUE_TAG_RE.search(body)
                    if vm:
                        try:
                            pii_ss_kinds.setdefault(int(vm.group(1)), col_kind[col])
                        except ValueError:
                            pass

        with zf.open(member) as f:
            decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
            buf = ""
            while True:
                chunk = f.read(_STREAM_CHUNK_SIZE)
                if not chunk:
                    buf += decoder.decode(b"", final=True)
                    break
                buf += decoder.decode(chunk)
                last_end = buf.rfind("</row>")
                if last_end == -1:
                    continue
                _collect(buf[: last_end + 6])
                buf = buf[last_end + 6 :]
            if buf:
                _collect(buf)

    return col_roles, col_headers, header_row_by_col, pii_ss_kinds, id_floors


def _patch_shared_strings(
    raw_xml: bytes,
    pii_ss_kinds: dict[int, str],
    adapter: _FinderTextAdapter,
    finder: Finder,
) -> bytes:
    text = raw_xml.decode("utf-8", errors="replace")
    # Teach Finder from all shared strings up front so cross-sheet aliases are discovered consistently.
    plain_strings: list[str] = []
    for m in _SI_RE.finditer(text):
        full = "".join(_xml_unescape(tm.group(2)) for tm in _INLINE_T_RE.finditer(m.group(1)))
        if full.strip():
            plain_strings.append(full)
    if plain_strings:
        finder.learn(Block(s, cell=True) for s in plain_strings)

    idx = -1

    def _replace_si(m: re.Match[str]) -> str:
        nonlocal idx
        idx += 1
        inner = m.group(1)
        full_text = "".join(_xml_unescape(tm.group(2)) for tm in _INLINE_T_RE.finditer(inner))
        if not full_text:
            return m.group(0)
        kind = pii_ss_kinds.get(idx)
        anon = adapter.anonymize(full_text, force_pii=(kind is not None), kind=kind or "NAME")
        if anon == full_text:
            return m.group(0)
        escaped = _xml_escape(anon)
        space_attr = ' xml:space="preserve"' if (anon.startswith(" ") or anon.endswith(" ")) else ""
        return f"<si><t{space_attr}>{escaped}</t></si>"

    return _SI_RE.sub(_replace_si, text).encode("utf-8")


def _patch_worksheet_stream(
    zf_in: zipfile.ZipFile,
    zf_out: zipfile.ZipFile,
    zip_info: zipfile.ZipInfo,
    safe_sheet_name: str,
    col_roles: dict[str, ColumnRole],
    col_headers: dict[str, str],
    header_row_by_col: dict[str, int],
    style_classifier: StyleClassifier,
    header_classifier: HeaderClassifier,
    adapter: _FinderTextAdapter,
    id_pseudonymizer: IDPseudonymizer,
    settings: Settings,
    mode: str,
    rng: random.Random,
    uniform_factor: float | None,
    counters: Counter,
    hardcoded_places: list[str],
    sheet_names: _SheetNames,
    kept_numbers: Counter,
    id_floors: dict[str, int],
    shared_strings: list[str],
) -> None:
    changed_text_map = adapter.changed_mapping
    hide_details = settings.hide_details
    beside: tuple[str, str] = ("", "")  # the last text, and its row: "SIN:" in front of a number

    def _patch_cell(m: re.Match[str]) -> str:
        nonlocal beside
        attrs, body = m.group(1), m.group(2)

        # 1. Formula cell: keep formula, sync string literals, flag hardcoded constants, strip cached <v>.
        if "<f" in body:
            new_body = body
            new_attrs = attrs
            fm = _FORMULA_TAG_RE.search(new_body)
            if fm and fm.group(2) is not None:
                raw_formula = _xml_unescape(fm.group(2))
                if hide_details:
                    consts = find_hardcoded_numeric_constants(raw_formula, threshold=_HARDCODED_THRESHOLD)
                    if consts and len(hardcoded_places) < 200:
                        rm = _ATTR_R_RE.search(attrs)
                        cref = f"{rm.group(1)}{rm.group(2)}" if rm else "?"
                        hardcoded_places.append(f"{safe_sheet_name}!{cref}")
                updated, _ = sync_formula_string_literals(raw_formula, changed_text_map)
                updated = sheet_names.formula(updated)
                if updated != raw_formula:
                    new_body = new_body[: fm.start(2)] + _xml_escape(updated) + new_body[fm.end(2) :]

            if "<v>" in new_body:
                new_body, n_sub = _VALUE_TAG_RE.subn("", new_body, count=1)
                if n_sub:
                    counters["cached_stripped"] += 1
                    new_attrs = re.sub(r'\s+t="(?:str|b|e)"', "", new_attrs)
            return f"<c{new_attrs}>{new_body}</c>"

        tm = _ATTR_T_RE.search(attrs)
        cell_type = tm.group(1) if tm else ""
        if cell_type == "s":
            vm, rm = _VALUE_TAG_RE.search(body), _ATTR_R_RE.search(attrs)
            if vm and rm and vm.group(1).isdigit() and int(vm.group(1)) < len(shared_strings):
                beside = (rm.group(2), shared_strings[int(vm.group(1))])
        if cell_type in ("s", "b", "e"):
            return m.group(0)

        # 2. Inline string
        if cell_type == "inlineStr":
            rm = _ATTR_R_RE.search(attrs)
            col = rm.group(1) if rm else ""
            row_num = int(rm.group(2)) if rm else 0
            crole = col_roles.get(col)
            is_data_row = row_num > header_row_by_col.get(col, 1)
            is_pii = is_data_row and (crole == ColumnRole.PII_TEXT or (hide_details and crole == ColumnRole.PSEUDONYM_ID))
            kind = "REFERENCE" if crole == ColumnRole.PSEUDONYM_ID else header_classifier.pii_kind(col_headers.get(col, ""))
            full_text = "".join(_xml_unescape(im.group(2)) for im in _INLINE_T_RE.finditer(body))
            if full_text:
                beside = (str(row_num), full_text)
                anon = adapter.anonymize(full_text, force_pii=is_pii, kind=kind)
                if anon != full_text:
                    space_attr = ' xml:space="preserve"' if (anon.startswith(" ") or anon.endswith(" ")) else ""
                    return f"<c{attrs}><is><t{space_attr}>{_xml_escape(anon)}</t></is></c>"
            return m.group(0)

        # 3. Numeric cell
        if cell_type in ("", "n"):
            vm = _VALUE_TAG_RE.search(body)
            if not vm:
                return m.group(0)
            try:
                val = float(vm.group(1))
            except ValueError:
                return m.group(0)

            rm = _ATTR_R_RE.search(attrs)
            col = rm.group(1) if rm else ""
            sm = _ATTR_S_RE.search(attrs)
            style_idx = int(sm.group(1)) if sm else None
            fmt_kind = style_classifier.get_kind(style_idx)
            col_role = col_roles.get(col, ColumnRole.UNKNOWN)

            id_role, floor = col_role, id_floors.get(col)
            if floor is None and col_role == ColumnRole.UNKNOWN and rm and beside[0] == rm.group(2):
                id_role = header_classifier.classify_header(beside[1])
                # Only what is an ID at any size: "Phone" in front of a number can be a line of a budget.
                floor = 1 if header_classifier.id_floor(beside[1]) == 1 and names_a_number(beside[1]) else None
            # Without its details hidden, a workbook keeps its accounts, but no number of a person.
            if (hide_details or id_role == ColumnRole.PII_TEXT) and is_id_number(val, fmt_kind, id_role, floor):
                new_id = str(id_pseudonymizer.pseudonymize_int(int(val)))
                counters["REFERENCE"] += 1
                new_body = body[: vm.start(1)] + new_id + body[vm.end(1) :]
                return f"<c{attrs}>{new_body}</c>"

            if not hide_details:
                return m.group(0)
            if should_scale_number(val, fmt_kind, col_role):
                factor = uniform_factor if (mode == "scale" and uniform_factor is not None) else rng.uniform(_SCALE_MIN, _SCALE_MAX)
                new_val = _format_scaled_number(val * factor)
                counters["NUMBER_MOVED"] += 1
                new_body = body[: vm.start(1)] + new_val + body[vm.end(1) :]
                return f"<c{attrs}>{new_body}</c>"
            if val and fmt_kind not in (NumberFormatKind.DATE, NumberFormatKind.PERCENT) and col_role != ColumnRole.NON_FINANCIAL:
                kept_numbers[f"{safe_sheet_name}!{col}"] += 1

        return m.group(0)

    def _patch_header(m: re.Match[str]) -> str:
        old = _xml_unescape(m.group(1))
        new = _clean_header(old, adapter)
        return m.group(0) if new == old else _xml_escape(new)

    def _patch_link(m: re.Match[str]) -> str:
        tag = sheet_names.attribute(m.group(0), "location")
        return re.sub(r'(\b(?:display|tooltip)=")([^"]*)(?=")', _patch_link_text, tag)

    def _patch_link_text(m: re.Match[str]) -> str:
        old = _xml_unescape(m.group(2))
        new = sheet_names.link(old)
        return m.group(1) + _xml_escape(new if new != old else adapter.anonymize(old))

    out_info = zipfile.ZipInfo(zip_info.filename, date_time=_ZIP_EPOCH)
    out_info.compress_type = zipfile.ZIP_DEFLATED
    with zf_in.open(zip_info, "r") as fin, zf_out.open(out_info, "w") as fout:
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        buf = ""
        while True:
            chunk = fin.read(_STREAM_CHUNK_SIZE)
            if not chunk:
                buf += decoder.decode(b"", final=True)
                break
            buf += decoder.decode(chunk)
            last_end = buf.rfind("</row>")
            if last_end == -1:
                continue
            fout.write(_CELL_RE.sub(_patch_cell, buf[: last_end + 6]).encode("utf-8"))
            buf = buf[last_end + 6 :]
        if buf:  # what follows the rows is never cut in two
            buf = sheet_names.loose_formulas(_CELL_RE.sub(_patch_cell, buf))
            buf = _PAGE_HEADER_RE.sub(_patch_header, _patch_listed(buf, id_pseudonymizer))
            fout.write(_HYPERLINK_RE.sub(_patch_link, buf).encode("utf-8"))


def _patch_listed(xml: str, ids: IDPseudonymizer) -> str:
    """A filter and a typed list repeat the IDs of the cells."""
    return _LISTED_RE.sub(lambda m: re.sub(r"(?<![\w.])\d{4,18}(?![\w.])", lambda n: ids.known(n[0]), m[0]), xml)


def _patch_pivot_cache_definition(
    raw_xml: bytes,
    header_classifier: HeaderClassifier,
    adapter: _FinderTextAdapter,
    id_pseudonymizer: IDPseudonymizer,
    settings: Settings,
    mode: str,
    rng: random.Random,
    uniform_factor: float | None,
    counters: Counter,
) -> tuple[bytes, list[tuple[ColumnRole, str, int | None]]]:
    text = raw_xml.decode("utf-8", errors="replace")
    # Remove refreshOnLoad="1" so Excel does not refresh PivotTables BEFORE fullCalcOnLoad="1"
    # recalculates formula columns whose cached <v> values were stripped.
    text = re.sub(
        r"<pivotCacheDefinition\b[^>]*>",
        lambda m: re.sub(r'\s+refreshOnLoad="[^"]*"', "", m.group(0)),
        text,
        count=1,
    )

    field_meta: list[tuple[ColumnRole, str, int | None]] = []
    cf_re = re.compile(r"(<cacheField\b[^>]*>)(.*?)(</cacheField>)", re.DOTALL)
    name_re = re.compile(r'\bname="([^"]*)"')
    hide_details = settings.hide_details

    def _scale_num_str(raw: str) -> str | None:
        try:
            v = float(raw)
        except ValueError:
            return None
        if not math.isfinite(v) or v == 0.0:
            return None
        factor = uniform_factor if (mode == "scale" and uniform_factor is not None) else rng.uniform(_SCALE_MIN, _SCALE_MAX)
        return _format_scaled_number(v * factor)

    def _patch_field(m: re.Match[str]) -> str:
        open_tag, inner, close_tag = m.group(1), m.group(2), m.group(3)
        nm = name_re.search(open_tag)
        fname = _xml_unescape(nm.group(1)) if nm else ""
        role = header_classifier.classify_header(fname)
        kind = "REFERENCE" if role == ColumnRole.PSEUDONYM_ID else header_classifier.pii_kind(fname)
        floor = header_classifier.id_floor(fname) if hide_details or role == ColumnRole.PII_TEXT else None
        field_meta.append((role, kind, floor))

        if hide_details and role == ColumnRole.FINANCIAL:
            inner = _ATTR_MIN_RE.sub(lambda am: f'minValue="{s}"' if (s := _scale_num_str(am.group(1))) else am.group(0), inner)
            inner = _ATTR_MAX_RE.sub(lambda am: f'maxValue="{s}"' if (s := _scale_num_str(am.group(1))) else am.group(0), inner)

            def _scale_n(nm_match: re.Match[str]) -> str:
                attrs, close = nm_match.group(1), nm_match.group(2)
                vm = _ATTR_V_RE.search(attrs)
                if not vm:
                    return nm_match.group(0)
                scaled = _scale_num_str(vm.group(1))
                if scaled is not None:
                    counters["pivot_numbers"] += 1
                    return f"<n{attrs[: vm.start(1)]}{scaled}{attrs[vm.end(1) :]}{close}"
                return nm_match.group(0)

            inner = _PIVOT_N_TAG_RE.sub(_scale_n, inner)

        elif floor is not None:
            def _pseudo_id(raw: str) -> str | None:
                try:
                    v = float(raw)
                except ValueError:
                    return None
                if not is_id_number(v, NumberFormatKind.GENERAL, role, floor):
                    return None
                return str(id_pseudonymizer.pseudonymize_int(int(v)))

            def _pseudo_n(nm_match: re.Match[str]) -> str:
                attrs, close = nm_match.group(1), nm_match.group(2)
                vm = _ATTR_V_RE.search(attrs)
                if not vm:
                    return nm_match.group(0)
                pid = _pseudo_id(vm.group(1))
                if pid is not None:
                    counters["REFERENCE"] += 1
                    return f"<n{attrs[: vm.start(1)]}{pid}{attrs[vm.end(1) :]}{close}"
                return nm_match.group(0)

            inner = _PIVOT_N_TAG_RE.sub(_pseudo_n, inner)
            inner = _ATTR_MIN_RE.sub(lambda am: f'minValue="{p}"' if (p := _pseudo_id(am.group(1))) else am.group(0), inner)
            inner = _ATTR_MAX_RE.sub(lambda am: f'maxValue="{p}"' if (p := _pseudo_id(am.group(1))) else am.group(0), inner)

        # Always run string sharedItems through Finder (forced for PII/ID columns, pattern/known-name for others).
        force = role == ColumnRole.PII_TEXT or (hide_details and role == ColumnRole.PSEUDONYM_ID)

        def _patch_s(sm: re.Match[str]) -> str:
            attrs, close = sm.group(1), sm.group(2)
            vm = _ATTR_V_RE.search(attrs)
            if not vm:
                return sm.group(0)
            anon = _xml_escape(adapter.anonymize(_xml_unescape(vm.group(1)), force_pii=force, kind=kind))
            return f"<s{attrs[: vm.start(1)]}{anon}{attrs[vm.end(1) :]}{close}"

        inner = _PIVOT_S_TAG_RE.sub(_patch_s, inner)
        return open_tag + inner + close_tag

    return cf_re.sub(_patch_field, text).encode("utf-8"), field_meta


def _patch_pivot_cache_records_stream(
    zf_in: zipfile.ZipFile,
    zf_out: zipfile.ZipFile,
    zip_info: zipfile.ZipInfo,
    field_meta: list[tuple[ColumnRole, str, int | None]],
    adapter: _FinderTextAdapter,
    id_pseudonymizer: IDPseudonymizer,
    settings: Settings,
    mode: str,
    rng: random.Random,
    uniform_factor: float | None,
    counters: Counter,
) -> None:
    record_re = re.compile(r"<r>(.*?)</r>", re.DOTALL)
    num_fields = len(field_meta)
    hide_details = settings.hide_details

    def _patch_record(rm: re.Match[str]) -> str:
        inner = rm.group(1)
        idx = -1

        def _patch_child(cm: re.Match[str]) -> str:
            nonlocal idx
            idx += 1
            tag, attrs, child_body = cm.group(1), cm.group(2), cm.group(3)
            tail = "/>" if child_body is None else f">{child_body}</{tag}>"
            role, kind, floor = field_meta[idx] if idx < num_fields else (ColumnRole.UNKNOWN, "NAME", None)

            if tag == "n":
                vm = _ATTR_V_RE.search(attrs)
                if not vm:
                    return cm.group(0)
                try:
                    val = float(vm.group(1))
                except ValueError:
                    return cm.group(0)
                if is_id_number(val, NumberFormatKind.GENERAL, role, floor):
                    pid = str(id_pseudonymizer.pseudonymize_int(int(val)))
                    counters["REFERENCE"] += 1
                    return f"<n{attrs[: vm.start(1)]}{pid}{attrs[vm.end(1) :]}{tail}"
                if hide_details and should_scale_number(val, NumberFormatKind.GENERAL, role):
                    factor = uniform_factor if (mode == "scale" and uniform_factor is not None) else rng.uniform(_SCALE_MIN, _SCALE_MAX)
                    scaled = _format_scaled_number(val * factor)
                    counters["pivot_numbers"] += 1
                    return f"<n{attrs[: vm.start(1)]}{scaled}{attrs[vm.end(1) :]}{tail}"
                return cm.group(0)

            if tag == "s":
                vm = _ATTR_V_RE.search(attrs)
                if vm:
                    orig = _xml_unescape(vm.group(1))
                    force = role == ColumnRole.PII_TEXT or (hide_details and role == ColumnRole.PSEUDONYM_ID)
                    anon = adapter.anonymize(orig, force_pii=force, kind=kind)
                    if anon != orig:
                        return f"<s{attrs[: vm.start(1)]}{_xml_escape(anon)}{attrs[vm.end(1) :]}{tail}"

            return cm.group(0)

        return "<r>" + _PIVOT_RECORD_CHILD_RE.sub(_patch_child, inner) + "</r>"

    out_info = zipfile.ZipInfo(zip_info.filename, date_time=_ZIP_EPOCH)
    out_info.compress_type = zipfile.ZIP_DEFLATED
    with zf_in.open(zip_info, "r") as fin, zf_out.open(out_info, "w") as fout:
        decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
        buf = ""
        while True:
            chunk = fin.read(_STREAM_CHUNK_SIZE)
            if not chunk:
                buf += decoder.decode(b"", final=True)
                break
            buf += decoder.decode(chunk)
            last_end = buf.rfind("</r>")
            if last_end == -1:
                continue
            fout.write(record_re.sub(_patch_record, buf[: last_end + 4]).encode("utf-8"))
            buf = buf[last_end + 4 :]
        if buf:
            fout.write(record_re.sub(_patch_record, buf).encode("utf-8"))


def _map_pivot_def_to_records(zf: zipfile.ZipFile) -> dict[str, str]:
    mapping: dict[str, str] = {}
    names = set(zf.namelist())
    for name in names:
        if name.startswith("xl/pivotCache/pivotCacheDefinition") and name.endswith(".xml"):
            base = posixpath.basename(name)
            rels_path = f"xl/pivotCache/_rels/{base}.rels"
            if rels_path in names:
                rels = ET.fromstring(zf.read(rels_path))
                for rel in rels:
                    target = rel.attrib.get("Target", "")
                    if "pivotCacheRecords" in target:
                        rec_path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl/pivotCache", target))
                        mapping[name] = rec_path
    return mapping


def _patch_drawing(raw_xml: bytes, finder: Finder, adapter: _FinderTextAdapter, sheet_names: _SheetNames, settings: Settings, report: Report) -> bytes:
    """A chart, or a sheet's layer of shapes: no copies of cells, new names of sheets, and clean texts."""
    root = parse(raw_xml)
    forget_cells(root, sheet_names.formula, settings, report)
    for paragraph in paragraphs(root):
        for span in reversed(finder.spans(paragraph.text)):
            report.replaced[span.kind] += 1
            paragraph.replace(span.start, span.end, finder.replacement(span))
    for element, key in [*loose_words(root), *((node, None) for node in chart_strings(root))]:
        if key is None and etree.QName(element).localname.endswith(("Header", "Footer")):
            element.text = _clean_header(element.text, adapter)
            continue
        if key == "textlink" or (key is None and etree.QName(element).localname in {"f", "sqref"}):
            continue  # formulas, which have their new names already
        old = (element.get(key) if key else element.text) or ""
        report.replaced.update(Counter(span.kind for span in finder.spans(old)))
        if key:
            element.set(key, finder.clean(old))
        else:
            element.text = finder.clean(old)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _drawing_parts(content_types: bytes) -> set[str]:
    root = ET.fromstring(content_types)
    kinds = ("chart+xml", "chartex+xml", "chartshapes+xml", "drawing+xml")
    return {e.attrib["PartName"].lstrip("/") for e in root if e.attrib.get("ContentType", "").endswith(kinds) and "PartName" in e.attrib}


def _patch_workbook_xml(raw_xml: bytes, sheet_names: _SheetNames) -> bytes:
    text = sheet_names.loose_formulas(raw_xml.decode("utf-8", errors="replace"))
    text = re.sub(
        r"<(?:\w+:)?sheet\b[^>]*>",
        lambda tag: re.sub(r'(\bname=")([^"]*)(?=")', lambda m: m[1] + _xml_escape(sheet_names.name(_xml_unescape(m[2]))), tag[0]),
        text,
    )
    text = re.sub(
        r"<mc:AlternateContent\b[^>]*>.*?<x15ac:absPath\b[^>]*/?>.*?</mc:AlternateContent>",
        "",
        text,
        flags=re.DOTALL,
    )
    text = re.sub(r"<x15ac:absPath\b[^>]*/?>", "", text)
    if "<calcPr" in text:
        def _update_calc_pr(m: re.Match[str]) -> str:
            tag = re.sub(r'\s+calcId="[^"]*"', "", m.group(0))
            if "fullCalcOnLoad=" in tag:
                return re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', tag)
            if tag.endswith("/>"):
                return tag[:-2] + ' fullCalcOnLoad="1"/>'
            return tag[:-1] + ' fullCalcOnLoad="1">'

        text = re.sub(r"<calcPr\b[^>]*>", _update_calc_pr, text, count=1)
    else:
        text = text.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>', 1)
    return text.encode("utf-8")


def _clean_content_types(raw_xml: bytes, dropped_parts: set[str], strip_macros: bool) -> bytes:
    text = raw_xml.decode("utf-8", errors="replace")
    dropped_lower = {"/" + p.lstrip("/").lower() for p in dropped_parts}

    def _keep_override(m: re.Match[str]) -> str:
        pm = re.search(r'\bPartName="([^"]*)"', m.group(0))
        if pm and pm.group(1).lower() in dropped_lower:
            return ""
        return m.group(0)

    text = re.sub(r"<Override\b[^>]*(?:/>|>\s*</Override>)", _keep_override, text)
    if strip_macros:
        text = text.replace(MACRO_WORKBOOK, WORKBOOK)
    return text.encode("utf-8")


def _clean_rels(rels_path: str, raw_xml: bytes, dropped_parts: set[str], sheet_names: _SheetNames) -> bytes:
    """Remove Relationship entries pointing to any part in `dropped_parts`."""
    base_dir = posixpath.dirname(posixpath.dirname(rels_path)) if "/_rels/" in rels_path else ""
    dropped_lower = {posixpath.normpath(p.lstrip("/")).lower() for p in dropped_parts}
    text = raw_xml.decode("utf-8", errors="replace")

    def _keep_or_drop(m: re.Match[str]) -> str:
        tag = m.group(0)
        tm = re.search(r'\bTarget="([^"]*)"', tag)
        if tm and tm.group(1).startswith("#"):
            return sheet_names.attribute(tag, "Target")
        if not tm or 'TargetMode="External"' in tag:
            return tag
        target = tm.group(1)
        resolved = posixpath.normpath(target.lstrip("/")) if target.startswith("/") else posixpath.normpath(posixpath.join(base_dir, target))
        return "" if resolved.lower() in dropped_lower else tag

    return re.sub(r"<Relationship\b[^>]*(?:/>|>\s*</Relationship>)", _keep_or_drop, text).encode("utf-8")


def _clean_media(name: str, data: bytes, settings: Settings, review: ReviewSheet, report: Report) -> bytes:
    pid = picture_id(data)
    if pid in settings.keep_pictures:
        report.pictures_kept.append(name)
        ext = Path(name).suffix.lower()
        if ext in _MEDIA_EXTS:
            try:
                with Image.open(io.BytesIO(data)) as img:
                    out = io.BytesIO()
                    fmt = img.format or "PNG"
                    img.save(out, format=fmt)
                    return out.getvalue()
            except (OSError, ValueError, Image.DecompressionBombError):
                return data
        return data
    review.add(data, "nobody reviewed it")
    report.cover_picture(name, "nobody reviewed it")
    return _GREY_COVER_PNG


def _check_headers(xml: str, finder: Finder, name: str) -> None:
    for m in _PAGE_HEADER_RE.finditer(xml):
        for _, text in header_texts(_xml_unescape(m.group(1))):
            stop_on_leaks(finder.leaks(text), name)


def _check_stream(target: Path, finder: Finder) -> None:
    """Re-open the written workbook and stream-check all XML and .rels parts for leaks."""
    with zipfile.ZipFile(target, "r") as zf:
        for name in zf.namelist():
            stop_on_leaks(finder.leaks(name), "the name of a part")
            lower = name.lower()
            if not lower.endswith((".xml", ".rels")) or lower.startswith("xl/theme/"):
                continue
            with zf.open(name) as f:
                decoder = codecs.getincrementaldecoder("utf-8")(errors="replace")
                buf = ""
                while True:
                    chunk = f.read(_STREAM_CHUNK_SIZE)
                    if not chunk:
                        buf += decoder.decode(b"", final=True)
                        break
                    buf += decoder.decode(chunk)
                    split_at = buf.rfind(">")
                    if split_at == -1:
                        continue
                    seg = buf[: split_at + 1]
                    buf = buf[split_at + 1 :]
                    stop_on_leaks(finder.leaks(seg), name)
                    stop_on_leaks(contact_left(seg), name)
                    _check_headers(seg, finder, name)
                if buf:
                    stop_on_leaks(finder.leaks(buf), name)
                    stop_on_leaks(contact_left(buf), name)
                    _check_headers(buf, finder, name)


def _write_entry(zf_out: zipfile.ZipFile, name: str, data: bytes) -> None:
    info = zipfile.ZipInfo(name, date_time=_ZIP_EPOCH)
    info.compress_type = zipfile.ZIP_DEFLATED
    zf_out.writestr(info, data)


def run(
    source: Path,
    target: Path,
    finder: Finder,
    settings: Settings,
    report: Report,
    seed: bytes | None = None,
    *,
    fallback_reason: str | None = None,
) -> None:
    """Anonymize an `.xlsx` or `.xlsm` workbook via constant-memory XML streaming."""
    if not zipfile.is_zipfile(source):
        raise Unsupported("this workbook is encrypted or not a valid .xlsx/.xlsm archive")

    mode = "jitter" if settings.numbers == "jitter" else "scale"
    if fallback_reason == "large":
        report.add(
            report.limits,
            "This workbook has more than 40 MB of XML, so it was cleaned in streaming mode with uniform scaling instead of the shift solver.",
        )

    with zipfile.ZipFile(source, "r") as zf_in:
        if sum(info.file_size for info in zf_in.infolist()) > MAX_UNPACKED:
            raise Unsupported("this workbook is too large once unpacked (over 1 GB)")
        names = set(zf_in.namelist())

        # 1. Refuse parts that cannot be safely cleaned in streaming mode.
        if any(_MACRO_SHEETS_RE.search(n) for n in names):
            raise Unsupported("this workbook contains Excel 4 macro or dialog sheets, which cannot be anonymized")
        if any(_DATA_MODEL_RE.search(n) for n in names):
            raise Unsupported("this workbook contains an embedded data model (xl/model/), which cannot be cleaned in streaming mode")

        has_macros = any(_MACRO_PARTS_RE.search(n) for n in names)
        strip_macros = has_macros and settings.macros == "remove"
        rewrite_macro_ct = settings.macros == "remove"
        if has_macros and not strip_macros:
            raise Unsupported(
                "macros cannot be cleaned in streaming mode. Run again with --macros remove to strip them, "
                "or use --numbers shift on workbooks under 40 MB of XML"
            )

        # 2. Identify hidden/unsafe parts to strip (and record in report.hidden_parts).
        dropped_parts: set[str] = set()
        if "xl/calcChain.xml" in names:
            dropped_parts.add("xl/calcChain.xml")
        if strip_macros:
            for n in names:
                if _MACRO_PARTS_RE.search(n):
                    dropped_parts.add(n)
            report.add(report.hidden_parts, "Macros removed")
        for n in names:
            if n in dropped_parts:
                continue
            for pattern, label in _STRIPPED_RULES:
                if pattern.search(n):
                    dropped_parts.add(n)
                    report.add(report.hidden_parts, label)
                    break

        # Also drop .rels files belonging to dropped parts.
        for n in list(names):
            if "/_rels/" in n and n.endswith(".rels"):
                owner_dir = posixpath.dirname(posixpath.dirname(n))
                owner_base = posixpath.basename(n)[: -len(".rels")]
                owner = posixpath.normpath(posixpath.join(owner_dir, owner_base))
                if owner in dropped_parts:
                    dropped_parts.add(n)

        # 3. Deterministic RNG & pseudonymizers.
        seed_bytes = _stream_seed(zf_in, settings, seed)
        rng = random.Random(seed_bytes)
        salt = seed_bytes.hex()[:16]
        uniform_factor = _pick_uniform_scale(rng) if (settings.hide_details and mode == "scale") else None

        style_classifier = (
            StyleClassifier.from_styles_xml(zf_in.read("xl/styles.xml"))
            if "xl/styles.xml" in names
            else StyleClassifier([])
        )
        header_classifier = HeaderClassifier()
        adapter = _FinderTextAdapter(finder, report)
        id_pseudonymizer = IDPseudonymizer(salt=salt)
        review = ReviewSheet(settings)
        counters: Counter = Counter()
        hardcoded_places: list[str] = []
        kept_numbers: Counter = Counter()
        drawings = _drawing_parts(zf_in.read("[Content_Types].xml"))

        # 4. Pre-scan headers & PII shared-string indices across all sheets (including hidden).
        shared_strings = _load_shared_strings(zf_in)
        sheets = _parse_workbook_sheets(zf_in)
        sheet_meta: dict[str, tuple[str, bool, dict[str, ColumnRole], dict[str, str], dict[str, int], dict[str, int]]] = {}
        all_pii_ss_kinds: dict[int, str] = {}
        hidden_sheets = 0

        for sheet_idx, (sheet_name, member, is_hidden) in enumerate(sheets, 1):
            if member not in names:
                continue
            if is_hidden:
                hidden_sheets += 1
            col_roles, col_headers, header_row_by_col, pii_kinds, id_floors = _scan_sheet_headers_and_pii_indices(
                zf_in,
                member,
                shared_strings,
                header_classifier,
                pseudonymize_ids=settings.hide_details,
            )
            safe_name = f"Sheet{sheet_idx}"
            sheet_meta[member] = (safe_name, is_hidden, col_roles, col_headers, header_row_by_col, id_floors)
            for idx, kind in pii_kinds.items():
                all_pii_ss_kinds.setdefault(idx, kind)

        finder.learn(Block(name, cell=True) for name, _, _ in sheets)
        for name in sorted(drawings & names):
            finder.learn(Block(paragraph.text) for paragraph in paragraphs(parse(zf_in.read(name))))

        # 5. Anonymize sharedStrings.xml first so changed_mapping is ready for formula literal syncing.
        patched_shared_strings: bytes | None = None
        if "xl/sharedStrings.xml" in names:
            patched_shared_strings = _patch_shared_strings(
                zf_in.read("xl/sharedStrings.xml"),
                all_pii_ss_kinds,
                adapter,
                finder,
            )

        sheet_names = _SheetNames([name for name, _, _ in sheets], adapter)

        # 6. Pre-process ALL PivotCache definitions so field roles are ready for streaming pivotCacheRecords.
        pivot_def_to_rec = _map_pivot_def_to_records(zf_in)
        patched_pivot_defs: dict[str, bytes] = {}
        pivot_rec_meta: dict[str, list[tuple[ColumnRole, str, int | None]]] = {}
        for def_path in sorted(n for n in names if n.startswith("xl/pivotCache/pivotCacheDefinition") and n.endswith(".xml")):
            patched_def, meta = _patch_pivot_cache_definition(
                zf_in.read(def_path),
                header_classifier,
                adapter,
                id_pseudonymizer,
                settings,
                mode,
                rng,
                uniform_factor,
                counters,
            )
            patched_pivot_defs[def_path] = re.sub(
                rb'(<(?:\w+:)?worksheetSource\b[^>]*?\bsheet=")([^"]*)(?=")',
                lambda m: m[1] + _xml_escape(sheet_names.name(_xml_unescape(m[2].decode("utf-8")))).encode("utf-8"),
                patched_def,
            )
            rec_path = pivot_def_to_rec.get(def_path)
            if rec_path:
                pivot_rec_meta[rec_path] = meta

        # 7. Stream-write sanitized ZIP archive.
        with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED, allowZip64=True) as zf_out:
            for info in zf_in.infolist():
                fname = info.filename
                if fname in dropped_parts:
                    continue
                if fname == "[Content_Types].xml":
                    _write_entry(zf_out, fname, _clean_content_types(zf_in.read(fname), dropped_parts, rewrite_macro_ct))
                    continue
                if fname.endswith(".rels"):
                    _write_entry(zf_out, fname, _clean_rels(fname, zf_in.read(fname), dropped_parts, sheet_names))
                    continue
                if fname == "xl/workbook.xml":
                    _write_entry(zf_out, fname, _patch_workbook_xml(zf_in.read(fname), sheet_names))
                    continue
                if fname == "xl/sharedStrings.xml" and patched_shared_strings is not None:
                    _write_entry(zf_out, fname, patched_shared_strings)
                    continue
                if fname == "docProps/core.xml":
                    _write_entry(zf_out, fname, _EMPTY_CORE)
                    report.add(report.hidden_parts, "Document properties")
                    continue
                if fname == "docProps/app.xml":
                    _write_entry(zf_out, fname, _EMPTY_APP)
                    report.add(report.hidden_parts, "Document properties")
                    continue
                if fname in sheet_meta:
                    sname, _, col_roles, col_headers, header_row_by_col, id_floors = sheet_meta[fname]
                    _patch_worksheet_stream(
                        zf_in, zf_out, info, sname, col_roles, col_headers, header_row_by_col,
                        style_classifier, header_classifier, adapter, id_pseudonymizer,
                        settings, mode, rng, uniform_factor, counters, hardcoded_places, sheet_names, kept_numbers, id_floors, shared_strings,
                    )
                    continue
                if fname in patched_pivot_defs:
                    _write_entry(zf_out, fname, patched_pivot_defs[fname])
                    continue
                if fname in pivot_rec_meta:
                    _patch_pivot_cache_records_stream(
                        zf_in, zf_out, info, pivot_rec_meta[fname],
                        adapter, id_pseudonymizer, settings, mode, rng, uniform_factor, counters,
                    )
                    continue
                if fname.startswith("xl/media/"):
                    _write_entry(zf_out, fname, _clean_media(fname, zf_in.read(fname), settings, review, report))
                    continue
                if fname in drawings:
                    _write_entry(zf_out, fname, _patch_drawing(zf_in.read(fname), finder, adapter, sheet_names, settings, report))
                    continue
                if fname.startswith("xl/tables/"):
                    _write_entry(zf_out, fname, _patch_listed(sheet_names.loose_formulas(zf_in.read(fname).decode("utf-8")), id_pseudonymizer).encode("utf-8"))
                    continue
                _write_entry(zf_out, fname, zf_in.read(fname))

    review.save()

    # 8. Populate Report (zero original values).
    if counters["NUMBER_MOVED"]:
        report.replaced["NUMBER_MOVED"] += counters["NUMBER_MOVED"]
    if counters["REFERENCE"]:
        report.replaced["REFERENCE"] += counters["REFERENCE"]
    if not settings.hide_details:
        report.add(report.limits, "Amounts, dates and other numbers are the real ones, because details were kept.")
    elif mode == "scale":
        report.add(
            report.limits,
            "Uniform scaling multiplies all financial figures by one factor, keeping debits equal to credits and ratios intact. Someone who knows one real figure can work out the others.",
        )
    if counters["cached_stripped"]:
        report.add(
            report.to_review,
            f"{counters['cached_stripped']} formulas have no saved result so original calculated values cannot leak; Excel recalculates them when opened.",
        )
    if hardcoded_places:
        shown = ", ".join(hardcoded_places[:8])
        extra = f" and {len(hardcoded_places) - 8} more places" if len(hardcoded_places) > 8 else ""
        report.add(report.to_review, f"Amounts typed into formulas stay, because formulas are not changed: {shown}{extra}.")
    if hidden_sheets:
        report.add(report.to_review, f"Hidden sheets are cleaned like the others, and they are still in the file: {hidden_sheets} sheets.")
    if kept_numbers:
        shown = ", ".join(f"{place} ({count})" for place, count in kept_numbers.most_common(8))
        extra = f" and {len(kept_numbers) - 8} more columns" if len(kept_numbers) > 8 else ""
        report.add(report.to_review, f"Numbers that are still the real ones, because neither their heading nor their format says they are amounts: {shown}{extra}. Check that none is an amount or points to a person.")
    if any(n.startswith("xl/charts/") for n in names):
        report.add(report.to_review, "Charts have no saved copy of their cells, so original amounts cannot leak; Excel draws them from the cells when it opens the file.")

    # 9. Post-write leak verification.
    _check_stream(target, finder)
    report.checked.append("The result was opened again, and what was found is in none of its parts")
