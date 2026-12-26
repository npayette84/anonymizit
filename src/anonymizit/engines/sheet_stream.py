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
from ..sheets.formula import NotReadable, Piece, column_letters, column_number, quote_sheet, rewrite, unquote_sheet
from .office import chart_strings, loose_words, paragraphs
from .ooxml import ALLOWED_IN_WORKBOOKS, MACRO_WORKBOOK, MAX_UNPACKED, MAX_XML, UNKNOWN_PARTS, WORKBOOK, Package, parse, tell_gone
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
_PIVOT_N_TAG_RE = re.compile(r'<n\b((?:[^>"\']|"[^"]*"|\'[^\']*\')*)(/>|>.*?</n>)', re.DOTALL)
_PIVOT_S_TAG_RE = re.compile(r'<s\b((?:[^>"\']|"[^"]*"|\'[^\']*\')*)(/>|>)', re.DOTALL)
_ATTR_V_RE = re.compile(r'\bv="([^"]*)"')
_ATTR_MIN_RE = re.compile(r'\bminValue="([^"]*)"')
_ATTR_MAX_RE = re.compile(r'\bmaxValue="([^"]*)"')
# Formulas outside the cells: rules, lists, named cells, columns of tables.
_LOOSE_FORMULA_RE = re.compile(r"(<(?:\w+:)?(?:f|formula|formula1|formula2|definedName|calculatedColumnFormula|totalsRowFormula)\b[^>]*(?<!/)>)([^<]*)(?=</)")
_HYPERLINK_RE = re.compile(r"<(?:\w+:)?hyperlink\b[^>]*>")
_PAGE_HEADER_RE = re.compile(r"([^<>]*)(?=</(?:\w+:)?(?:odd|even|first)(?:Header|Footer)>)")
# What a filter shows, and a typed list of what a cell may hold.
_NUMBER_RE = re.compile(r"-?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?")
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

# The kinds of parts that open_clean keeps, and the records of pivot caches, which are cleaned here as they stream. All others go.
_KEPT = ALLOWED_IN_WORKBOOKS | {MACRO_WORKBOOK, "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"}
_DRAWINGS = ("chart+xml", "chartex+xml", "chartshapes+xml", "drawing+xml", "diagramData+xml", "diagramDrawing+xml")
_DEAD_LINK_RE = re.compile(r'<((?:\w+:)?\w+)\b[^>]*?\sr:(?:id|embed|link|pict)="([^"]*)"[^>]*?(?:/>|>.*?</\1>)', re.DOTALL)
# What is left empty once an element went, from the inside out: Package.tidy and drop do the same with the tree.
_EMPTY_RES = tuple(
    re.compile(rf"<((?:\w+:)?(?:{names}))\b[^>]*>\s*</\1>")
    for names in ("Choice|Fallback", "AlternateContent", "customProperties|oleObjects|controls|externalReferences|slicerCaches|slicerList|timelineCacheRefs|timelineRefs", "ext", "extLst")
)
_PIVOT_TEXT_RE = re.compile(r'(\s(?:n|name|\w*[cC]aption|stringValue\d)=")([^"]*)(?=")')
_PIVOT_OWN_NAME_RE = re.compile(r"Pivot(?:Table|Style)\w*")  # the names Excel gives, which look like codes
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


def _stream_seed(zf: zipfile.ZipFile, seed: bytes | None) -> bytes:
    if seed is not None:
        return seed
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
    cells: _SourceCells,
    dead: set[str],
) -> None:
    changed_text_map = adapter.changed_mapping
    hide_details = settings.hide_details
    member = zip_info.filename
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
                vm, rm = _VALUE_TAG_RE.search(new_body), _ATTR_R_RE.search(attrs)
                if vm and rm and _NUMBER_RE.fullmatch(vm.group(1)):
                    cells.note(member, rm.group(1), rm.group(2), float(vm.group(1)), "formula")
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
                if rm:
                    cells.note(member, col, rm.group(2), val, "id")
                new_body = body[: vm.start(1)] + new_id + body[vm.end(1) :]
                return f"<c{attrs}>{new_body}</c>"

            if not hide_details:
                return m.group(0)
            if should_scale_number(val, fmt_kind, col_role):
                factor = uniform_factor if (mode == "scale" and uniform_factor is not None) else rng.uniform(_SCALE_MIN, _SCALE_MAX)
                new_val = _format_scaled_number(val * factor)
                counters["NUMBER_MOVED"] += 1
                if rm:
                    cells.note(member, col, rm.group(2), val, "scaled")
                new_body = body[: vm.start(1)] + new_val + body[vm.end(1) :]
                return f"<c{attrs}>{new_body}</c>"
            if rm:
                cells.note(member, col, rm.group(2), val, "kept")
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
            buf = sheet_names.loose_formulas(_CELL_RE.sub(_patch_cell, _drop_dead_links(buf, dead)))
            buf = _PAGE_HEADER_RE.sub(_patch_header, _patch_listed(buf, id_pseudonymizer))
            fout.write(_HYPERLINK_RE.sub(_patch_link, buf).encode("utf-8"))


def _patch_listed(xml: str, ids: IDPseudonymizer) -> str:
    """A filter and a typed list repeat the IDs of the cells."""
    return _LISTED_RE.sub(lambda m: re.sub(r"(?<![\w.])\d{4,18}(?![\w.])", lambda n: ids.known(n[0]), m[0]), xml)


_Source = tuple[str, int, int, int, int]  # the part of the sheet, first column, first row, last column, last row
_Done = dict[float, set[str]]  # what the sheet did with each number of a column
_PivotField = tuple[ColumnRole, str, int | None, _Done | None]  # role, kind of name, smallest ID, what its column did
_LEFT_OUT = ""  # a number that a pivot cache cannot keep in any way that agrees with the sheet


class _SourceCells:
    """What the sheets did with each number that a pivot cache copies: "scaled", "kept", "id", or "formula", which Excel works out anew."""

    def __init__(self, sources: list[_Source | None]) -> None:
        self._rows: dict[tuple[str, str], tuple[int, int]] = {}
        self._done: dict[tuple[str, str], _Done] = {}
        for member, first, top, last, bottom in filter(None, sources):
            for column in range(first, last + 1):
                low, high = self._rows.get((member, column_letters(column)), (top, bottom))
                self._rows[(member, column_letters(column))] = (min(low, top), max(high, bottom))

    def note(self, member: str, column: str, row: str, value: float, what: str) -> None:
        rows = self._rows.get((member, column))
        if rows and rows[0] < int(row) <= rows[1]:
            self._done.setdefault((member, column), {}).setdefault(value, set()).add(what)

    def columns(self, source: _Source | None) -> list[_Done] | None:
        if source is None:
            return None
        member, first, _, last, _ = source
        return [self._done.get((member, column_letters(column)), {}) for column in range(first, last + 1)]


def _named_ranges(zf: zipfile.ZipFile, sheets: list[tuple[str, str, bool]], by_sheet: dict[str, str]) -> dict[str, tuple[str | None, str]]:
    """The tables and the defined names of a workbook, which share one list of names: the part of their sheet and their cells."""
    named: dict[str, tuple[str | None, str]] = {}
    for name, text in re.findall(r'<(?:\w+:)?definedName\b[^>]*?\bname="([^"]*)"[^>]*>([^<]*)<', zf.read("xl/workbook.xml").decode("utf-8", "replace")):
        sheet, _, ref = _xml_unescape(text).rpartition("!")
        sheet = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
        named[_xml_unescape(name).casefold()] = (by_sheet.get(sheet.casefold()), ref)
    for _, member, _ in sheets:
        try:
            rels = ET.fromstring(zf.read(Package.rels_name(member)))
        except KeyError:
            continue
        for rel in rels:
            if rel.attrib.get("Type", "").endswith("/table") and rel.attrib.get("TargetMode") != "External":
                try:
                    table = ET.fromstring(zf.read(Package.resolve(member, rel.attrib.get("Target", "")))).attrib
                except KeyError:
                    continue
                for key in ("name", "displayName"):
                    if key in table:
                        named[table[key].casefold()] = (member, table.get("ref", ""))
    return named


def _pivot_source(raw_xml: bytes, by_sheet: dict[str, str], named: dict[str, tuple[str | None, str]]) -> _Source | None:
    """The cells that a pivot cache copies: a range on a sheet, a table or a defined name. None for anything else."""
    tag = re.search(rb"<(?:\w+:)?worksheetSource\b[^>]*>", raw_xml)
    attrs = {key.decode(): _xml_unescape(value.decode("utf-8")) for key, value in re.findall(rb'\b([\w:]+)="([^"]*)"', tag[0])} if tag else {}
    if "r:id" in attrs:  # another file
        return None
    member, ref = (by_sheet.get(attrs["sheet"].casefold()), attrs.get("ref", "")) if "sheet" in attrs else named.get(attrs.get("name", "").casefold(), (None, ""))
    cells = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)", ref)
    if not member or not cells:
        return None
    return member, column_number(cells[1]), int(cells[2]), column_number(cells[3]), int(cells[4])


class _PivotNumbers:
    """The numbers of a pivot cache. Each one is treated like the same number in the cells it copies, or left out."""

    def __init__(self, ids: IDPseudonymizer, settings: Settings, rng: random.Random, uniform_factor: float | None, counters: Counter, kept: Counter, left_out: Counter) -> None:
        self._ids, self._hide, self._rng, self._factor = ids, settings.hide_details, rng, uniform_factor
        self._counters, self._kept, self._left_out = counters, kept, left_out

    def new(self, raw: str, field: _PivotField, place: str | None) -> str | None:
        """The new value of a number, None when it stays, or _LEFT_OUT. Only a number with a place is counted: a smallest or largest value is a copy."""
        try:
            value = float(raw)
        except ValueError:
            return None
        role, _, floor, done = field
        seen = done.get(value) if done is not None else None
        if is_id_number(value, NumberFormatKind.GENERAL, role, floor) or seen == {"id"}:
            self._counters["REFERENCE"] += place is not None
            return str(self._ids.pseudonymize_int(int(value)))
        if not math.isfinite(value) or not value or not self._hide:
            return None
        if seen == {"scaled"}:
            self._counters["pivot_numbers"] += place is not None
            factor = self._factor if self._factor is not None else self._rng.uniform(_SCALE_MIN, _SCALE_MAX)
            return _format_scaled_number(value * factor)
        if seen == {"kept"}:
            if place is not None and role != ColumnRole.NON_FINANCIAL:
                self._kept[place] += 1
            return None
        if place is not None:
            self._left_out[place] += 1
        return _LEFT_OUT


def _patch_pivot_cache_definition(
    raw_xml: bytes,
    header_classifier: HeaderClassifier,
    adapter: _FinderTextAdapter,
    numbers: _PivotNumbers,
    settings: Settings,
    columns: list[_Done] | None,
    place: str,
) -> tuple[bytes, list[_PivotField]]:
    text = raw_xml.decode("utf-8", errors="replace")
    # Remove refreshOnLoad="1" so Excel does not refresh PivotTables BEFORE fullCalcOnLoad="1"
    # recalculates formula columns whose cached <v> values were stripped.
    text = re.sub(
        r"<pivotCacheDefinition\b[^>]*>",
        lambda m: re.sub(r'\s+refreshOnLoad="[^"]*"', "", m.group(0)),
        text,
        count=1,
    )

    field_meta: list[_PivotField] = []
    cf_re = re.compile(r"(<cacheField\b[^>]*>)(.*?)(</cacheField>)", re.DOTALL)
    name_re = re.compile(r'\bname="([^"]*)"')
    hide_details = settings.hide_details

    def _patch_field(m: re.Match[str]) -> str:
        open_tag, inner, close_tag = m.group(1), m.group(2), m.group(3)
        nm = name_re.search(open_tag)
        fname = _xml_unescape(nm.group(1)) if nm else ""
        role = header_classifier.classify_header(fname)
        kind = "REFERENCE" if role == ColumnRole.PSEUDONYM_ID else header_classifier.pii_kind(fname)
        floor = header_classifier.id_floor(fname) if hide_details or role == ColumnRole.PII_TEXT else None
        index = len(field_meta)
        field = (role, kind, floor, columns[index] if columns is not None and index < len(columns) else None)
        field_meta.append(field)
        where = f"{place} field {index + 1}"

        def _n(nm_match: re.Match[str]) -> str:
            attrs, close = nm_match.group(1), nm_match.group(2)
            vm = _ATTR_V_RE.search(attrs)
            new = numbers.new(vm.group(1), field, where) if vm else None
            if new == _LEFT_OUT:
                return "<m/>"
            return nm_match.group(0) if new is None else f"<n{attrs[: vm.start(1)]}{new}{attrs[vm.end(1) :]}{close}"

        def _limit(am: re.Match[str]) -> str:
            new = numbers.new(am.group(1), field, None)
            return am.group(0) if new is None else "" if new == _LEFT_OUT else f'{am.group(0).split("=")[0]}="{new}"'

        patched = _PIVOT_N_TAG_RE.sub(_n, inner)
        if patched.count("<m/>") > inner.count("<m/>"):
            patched = re.sub(r"<sharedItems\b", '<sharedItems containsBlank="1"', re.sub(r'\s+containsBlank="[^"]*"', "", patched, count=1), count=1)
        inner = _ATTR_MAX_RE.sub(_limit, _ATTR_MIN_RE.sub(_limit, patched))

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
    field_meta: list[_PivotField],
    adapter: _FinderTextAdapter,
    numbers: _PivotNumbers,
    settings: Settings,
    place: str,
) -> None:
    record_re = re.compile(r"<r>(.*?)</r>", re.DOTALL)
    num_fields = len(field_meta)
    hide_details = settings.hide_details
    unknown_field: _PivotField = (ColumnRole.UNKNOWN, "NAME", None, None)

    def _patch_record(rm: re.Match[str]) -> str:
        inner = rm.group(1)
        idx = -1

        def _patch_child(cm: re.Match[str]) -> str:
            nonlocal idx
            idx += 1
            tag, attrs, child_body = cm.group(1), cm.group(2), cm.group(3)
            tail = "/>" if child_body is None else f">{child_body}</{tag}>"
            field = field_meta[idx] if idx < num_fields else unknown_field
            role, kind = field[0], field[1]

            if tag == "n":
                vm = _ATTR_V_RE.search(attrs)
                new = numbers.new(vm.group(1), field, f"{place} field {idx + 1}") if vm else None
                if new == _LEFT_OUT:
                    return "<m/>"
                return cm.group(0) if new is None else f"<n{attrs[: vm.start(1)]}{new}{attrs[vm.end(1) :]}{tail}"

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


def _part_types(content_types: bytes, names: set[str]) -> dict[str, str]:
    """The type that each part is declared to have, read like Package.type_of."""
    defaults: dict[str, str] = {}
    overrides: dict[str, str] = {}
    for entry in ET.fromstring(content_types):
        kind = entry.tag.rsplit("}", 1)[-1]
        if kind == "Default":
            defaults[entry.attrib.get("Extension", "").lower()] = entry.attrib.get("ContentType", "")
        elif kind == "Override":
            overrides[entry.attrib.get("PartName", "").lstrip("/").casefold()] = entry.attrib.get("ContentType", "")
    return {name: overrides.get(name.casefold(), defaults.get(name.rsplit("/", 1)[-1].rpartition(".")[2].lower(), "")) for name in names}


def _dead_links(zf: zipfile.ZipFile, owner: str, dropped: set[str]) -> set[str]:
    """The relationships of a part that point to a part that is gone."""
    try:
        rels = ET.fromstring(zf.read(Package.rels_name(owner)))
    except KeyError:
        return set()
    gone = {name.casefold() for name in dropped}
    return {
        rel.attrib.get("Id", "")
        for rel in rels
        if rel.attrib.get("TargetMode") != "External" and Package.resolve(owner, rel.attrib.get("Target", "")).casefold() in gone
    }


def _drop_dead_links(xml: str, dead: set[str]) -> str:
    """Like Package.tidy: an element that points to a part that is gone goes too, and so does a list that it leaves empty."""
    if not dead:
        return xml
    xml = _DEAD_LINK_RE.sub(lambda m: "" if m[2] in dead else m[0], xml)
    for empty in _EMPTY_RES:
        xml = empty.sub("", xml)
    return xml


def _patch_pivot_table(raw_xml: bytes, adapter: _FinderTextAdapter) -> bytes:
    """A pivot table repeats the names of its fields, and can give its items and totals names of their own."""

    def _text(m: re.Match[str]) -> str:
        old = _xml_unescape(m[2])
        return m[0] if _PIVOT_OWN_NAME_RE.fullmatch(old) else m[1] + _xml_escape(adapter.anonymize(old))

    return _PIVOT_TEXT_RE.sub(_text, raw_xml.decode("utf-8", errors="replace")).encode("utf-8")


def _patch_workbook_xml(raw_xml: bytes, sheet_names: _SheetNames, dead: set[str]) -> bytes:
    text = sheet_names.loose_formulas(_drop_dead_links(raw_xml.decode("utf-8", errors="replace"), dead))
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

        # 2. Keep only the kinds of parts that open_clean keeps (and record what goes in report.hidden_parts).
        types = _part_types(zf_in.read("[Content_Types].xml"), names)
        dropped_parts: set[str] = set()
        if strip_macros:
            for n in names:
                if _MACRO_PARTS_RE.search(n):
                    dropped_parts.add(n)
            report.add(report.hidden_parts, "Macros removed")
        unknown = 0
        for n in sorted(names - dropped_parts - {"[Content_Types].xml"}):
            kind = types[n]
            if kind in _KEPT or (kind.lower().startswith("image/") and "thumbnail" not in n.lower()):
                continue
            dropped_parts.add(n)
            unknown += tell_gone(report, n, kind)
        if unknown:
            report.add(report.to_review, UNKNOWN_PARTS.format(unknown))

        # Also drop .rels files belonging to dropped parts.
        for n in list(names):
            if "/_rels/" in n and n.endswith(".rels"):
                owner_dir = posixpath.dirname(posixpath.dirname(n))
                owner_base = posixpath.basename(n)[: -len(".rels")]
                owner = posixpath.normpath(posixpath.join(owner_dir, owner_base))
                if owner in dropped_parts:
                    dropped_parts.add(n)

        # 3. Deterministic RNG & pseudonymizers.
        seed_bytes = _stream_seed(zf_in, seed)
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
        drawings = {n for n, kind in types.items() if kind.endswith(_DRAWINGS) and n not in dropped_parts}
        left_out: Counter = Counter()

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
        for name in sorted(drawings):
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

        pivot_def_to_rec = {d: r for d, r in _map_pivot_def_to_records(zf_in).items() if d not in dropped_parts and r not in dropped_parts}
        pivot_defs = sorted(n for n in names - dropped_parts if types[n].endswith("pivotCacheDefinition+xml"))
        pivot_records = {n for n in names - dropped_parts if types[n].endswith("pivotCacheRecords+xml")}
        pivot_numbers = _PivotNumbers(id_pseudonymizer, settings, rng, uniform_factor, counters, kept_numbers, left_out)
        by_sheet = {name.casefold(): member for name, member, _ in sheets if member in sheet_meta}
        named = _named_ranges(zf_in, sheets, by_sheet)
        pivot_sources = {d: _pivot_source(zf_in.read(d), by_sheet, named) for d in pivot_defs}
        source_cells = _SourceCells(list(pivot_sources.values()))

        # 6. Stream-write sanitized ZIP archive. Pivot caches come last, once the cells they copy have been decided.
        with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED, allowZip64=True) as zf_out:
            for info in zf_in.infolist():
                fname = info.filename
                if fname in dropped_parts or fname in pivot_records or fname in pivot_defs:
                    continue
                if fname == "[Content_Types].xml":
                    _write_entry(zf_out, fname, _clean_content_types(zf_in.read(fname), dropped_parts, rewrite_macro_ct))
                    continue
                if fname.endswith(".rels"):
                    _write_entry(zf_out, fname, _clean_rels(fname, zf_in.read(fname), dropped_parts, sheet_names))
                    continue
                if fname == "xl/workbook.xml":
                    _write_entry(zf_out, fname, _patch_workbook_xml(zf_in.read(fname), sheet_names, _dead_links(zf_in, fname, dropped_parts)))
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
                        source_cells, _dead_links(zf_in, fname, dropped_parts),
                    )
                    continue
                if types[fname].lower().startswith("image/"):
                    _write_entry(zf_out, fname, _clean_media(fname, zf_in.read(fname), settings, review, report))
                    continue
                if fname in drawings:
                    raw, dead = zf_in.read(fname), _dead_links(zf_in, fname, dropped_parts)
                    if dead:
                        raw = _drop_dead_links(raw.decode("utf-8"), dead).encode("utf-8")
                    _write_entry(zf_out, fname, _patch_drawing(raw, finder, adapter, sheet_names, settings, report))
                    continue
                if types[fname].endswith("pivotTable+xml"):
                    _write_entry(zf_out, fname, _patch_pivot_table(zf_in.read(fname), adapter))
                    continue
                if fname.startswith("xl/tables/"):
                    _write_entry(zf_out, fname, _patch_listed(sheet_names.loose_formulas(zf_in.read(fname).decode("utf-8")), id_pseudonymizer).encode("utf-8"))
                    continue
                _write_entry(zf_out, fname, zf_in.read(fname))

            pivot_rec_meta: dict[str, list[_PivotField]] = {}
            places: dict[str, str] = {}
            for number, def_path in enumerate(pivot_defs, 1):
                raw = zf_in.read(def_path)
                patched_def, meta = _patch_pivot_cache_definition(
                    raw, header_classifier, adapter, pivot_numbers, settings, source_cells.columns(pivot_sources[def_path]), f"PivotCache{number}",
                )
                _write_entry(zf_out, def_path, re.sub(
                    rb'(<(?:\w+:)?worksheetSource\b[^>]*?\bsheet=")([^"]*)(?=")',
                    lambda m: m[1] + _xml_escape(sheet_names.name(_xml_unescape(m[2].decode("utf-8")))).encode("utf-8"),
                    patched_def,
                ))
                if def_path in pivot_def_to_rec:
                    pivot_rec_meta[pivot_def_to_rec[def_path]] = meta
                    places[pivot_def_to_rec[def_path]] = f"PivotCache{number}"
            for info in zf_in.infolist():
                if info.filename in pivot_records:
                    _patch_pivot_cache_records_stream(
                        zf_in, zf_out, info, pivot_rec_meta.get(info.filename, []), adapter, pivot_numbers, settings, places.get(info.filename, "PivotCache"),
                    )

    review.save()

    # 7. Populate Report (zero original values).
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
    if left_out:
        shown = ", ".join(f"{place} ({count})" for place, count in left_out.most_common(8))
        extra = f" and {len(left_out) - 8} more fields" if len(left_out) > 8 else ""
        report.add(report.to_review, f"Numbers left out of pivot caches, because their cells were worked out by a formula, were not all treated one way, or could not be found: {shown}{extra}. Excel fills them in again when the pivot table is refreshed.")
    if any(n.startswith("xl/charts/") for n in names):
        report.add(report.to_review, "Charts have no saved copy of their cells, so original amounts cannot leak; Excel draws them from the cells when it opens the file.")

    # 8. Post-write leak verification.
    _check_stream(target, finder)
    report.checked.append("The result was opened again, and what was found is in none of its parts")
