"""Cell style, header classification, deterministic ID pseudonymization, and formula inspection for streaming workbooks."""

from __future__ import annotations

import hashlib
import math
import re
import xml.etree.ElementTree as ET
from collections.abc import Iterable, Mapping
from enum import Enum

from ..finders.patterns import SIN_WORDS
from ..sheets import words

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


class NumberFormatKind(str, Enum):
    DATE = "date"
    PERCENT = "percent"
    FINANCIAL_FMT = "financial_fmt"
    INTEGER_FMT = "integer_fmt"
    GENERAL = "general"


class ColumnRole(str, Enum):
    FINANCIAL = "financial"
    PSEUDONYM_ID = "pseudonym_id"
    NON_FINANCIAL = "non_financial"
    QUALIFIER = "qualifier"  # a heading that only says when or which one: "Year", "Period", "Version"
    PII_TEXT = "pii_text"
    UNKNOWN = "unknown"


# Standard OOXML built-in numFmtId categories.
_BUILTIN_DATE_IDS = frozenset(
    {14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58}
)
_BUILTIN_PERCENT_IDS = frozenset({9, 10})
_BUILTIN_FINANCIAL_IDS = frozenset({2, 3, 4, 5, 6, 7, 8, 37, 38, 39, 40, 41, 42, 43, 44})
_BUILTIN_INTEGER_IDS = frozenset({1})

_NO_CODE_RE = re.compile(r'"[^"]*"|\\.|[_*].|\[[^\]]*\]')
_LOCALE_TAG_RE = re.compile(r"\[\$-[^\]]*\]")
_ELAPSED_RE = re.compile(r"\[(?:h+|m+|s+)\]", re.IGNORECASE)
_DATE_ONLY_RE = re.compile(r"[ymdhsegb/\-.,:;@\s]*[ymdhsegb][ymdhsegb/\-.,:;@\s]*", re.IGNORECASE)
_AM_PM_RE = re.compile(r"am/pm|a/p|(?<=s)\.0+", re.IGNORECASE)

# Sensitive identifier columns pseudonymized 1-to-1 across all sheets and PivotCaches.
_DEFAULT_PSEUDONYM_ID_KEYWORDS = (
    "persno",
    "pin",
    "employee id",
    "emp id",
    "user id",
    "userid",
    "created by",
    "modified by",
    "co code",
    "company code",
    "g/l acct",
    "g/l s4 acct",
    "g/l ecc acct",
    "g/l account",
    "gl acct",
    "gl account",
    "s4 acct",
    "ecc acct",
    "account number",
    "account #",
    "acct #",
    "acct no",
)
_EXACT_PSEUDONYM_ID_HEADERS = frozenset({"id", "gl", "g/l", "acct id", "account id"})

_DEFAULT_NON_FINANCIAL_KEYWORDS = (
    "node#",
    "node #",
    "unique key",
    "cc+je",
    "je number",
    "je #",
    "je id",
    "document number",
    "document #",
    "doc number",
    "doc no",
    "doc #",
    "document reference",
    "reference id",
    "ref id",
    "ref #",
    "total lines",
    "line count",
    "row count",
    "count of",
    "count",
    "qty",
    "quantity",
    "units",
    "rate",
    "ratio",
    "percent",
    "pct",
    "%",
    "index",
    "rank",
    "phone",
    "zip",
    "postal",
)

# Words that say when an amount was, or which one it is. Alone, they head the years and periods themselves.
_DEFAULT_QUALIFIER_KEYWORDS = (
    "posting date",
    "creation date",
    "entry date",
    "doc date",
    "date",
    "fiscal year",
    "year",
    "period",
    "month",
    "quarter",
    "version",
    "level",
    "tier",
)

_DEFAULT_FINANCIAL_KEYWORDS = (
    "amount",
    "amt",
    "balance",
    "bal",
    "debit",
    "credit",
    "revenue",
    "sales",
    "income",
    "expense",
    "cost",
    "profit",
    "loss",
    "ebitda",
    "margin",
    "price",
    "value",
    "budget",
    "actual",
    "forecast",
    "variance",
    "net ",
    "gross ",
    "salary",
    "wage",
    "payroll",
    "tax",
    "asset",
    "liability",
    "equity",
    "cash",
    "payable",
    "receivable",
    "accrual",
    "depreciation",
    "amortization",
    "impact",
    "sum of",
    "global currency",
    "transaction currency",
    "local currency",
    "functional currency",
    "cad",
    "usd",
    "eur",
    "gbp",
    "total",
)

_PERSON_PII_KEYWORDS = (
    "first name",
    "last name",
    "full name",
    "username",
    "user name",
    "employee name",
    "emp name",
    "manager",
    "owner",
    "author",
    "contact",
    "email",
    "e-mail",
)
_JOB_TITLE_PII_KEYWORDS = ("position text", "job title")
_COMPANY_PII_KEYWORDS = (
    "company code name",
    "company name",
    "entity name",
    "legal entity",
    "organization unit",
    "org unit",
    "department",
    "dept",
    "vendor name",
    "customer name",
    "supplier name",
    "client name",
)
_ADDRESS_PII_KEYWORDS = ("address",)
_OTHER_PII_KEYWORDS = (
    "g/l account long name",
    "g/l acct name",
    "gl account name",
    "gl account long name",
    "account name",
    "account description",
    "consolidation financial statement",
    "parent id",
    "description",
    "ssn",
    "sin",
)
_DEFAULT_PII_KEYWORDS = (
    _PERSON_PII_KEYWORDS
    + _JOB_TITLE_PII_KEYWORDS
    + _COMPANY_PII_KEYWORDS
    + _ADDRESS_PII_KEYWORDS
    + _OTHER_PII_KEYWORDS
)

PROTECTED_TOKENS = frozenset(
    {
        "DR", "CR", "USD", "CAD", "EUR", "GBP", "MXN",
        "Y", "N", "YES", "NO", "TRUE", "FALSE", "N/A", "NA",
        "NR", "R", "ZI", "(ALL)", "ALL", "TOTAL", "GRAND TOTAL",
        "JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE",
        "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER",
        "JAN", "FEB", "MAR", "APR", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
        "Q1", "Q2", "Q3", "Q4", "YTD", "MTD", "QTD", "FY", "CY",
    }
)


def classify_format_code(num_fmt_id: int, format_code: str | None) -> NumberFormatKind:
    """Classify an Excel number format ID and optional custom formatCode."""
    if format_code:
        stripped = _NO_CODE_RE.sub("", format_code)
        if _ELAPSED_RE.search(format_code) or _DATE_ONLY_RE.fullmatch(_AM_PM_RE.sub("", stripped)):
            return NumberFormatKind.DATE
        if "%" in stripped:
            return NumberFormatKind.PERCENT
        if re.search(r"[$€£¥]", _LOCALE_TAG_RE.sub("", format_code)) or "#,##" in stripped or "0.0" in stripped:
            return NumberFormatKind.FINANCIAL_FMT
        if re.fullmatch(r"[0#]+", stripped.strip()):
            return NumberFormatKind.INTEGER_FMT
        if stripped.strip().lower() == "general":
            return NumberFormatKind.GENERAL

    if num_fmt_id in _BUILTIN_PERCENT_IDS:
        return NumberFormatKind.PERCENT
    if num_fmt_id in _BUILTIN_FINANCIAL_IDS:
        return NumberFormatKind.FINANCIAL_FMT
    if num_fmt_id in _BUILTIN_DATE_IDS:
        return NumberFormatKind.DATE
    if num_fmt_id in _BUILTIN_INTEGER_IDS:
        return NumberFormatKind.INTEGER_FMT
    return NumberFormatKind.GENERAL


class StyleClassifier:
    """Maps OOXML cell style index (`s="N"`) to `NumberFormatKind`."""

    def __init__(self, style_kinds: list[NumberFormatKind]) -> None:
        self._style_kinds = style_kinds

    @classmethod
    def from_styles_xml(cls, xml_bytes: bytes) -> StyleClassifier:
        """Parse `xl/styles.xml` and build the style index lookup table."""
        root = ET.fromstring(xml_bytes)
        custom_fmts: dict[int, str] = {}
        num_fmts_el = root.find(f"{{{NS_MAIN}}}numFmts")
        if num_fmts_el is not None:
            for nf in num_fmts_el.findall(f"{{{NS_MAIN}}}numFmt"):
                try:
                    fid = int(nf.attrib["numFmtId"])
                    custom_fmts[fid] = nf.attrib.get("formatCode", "")
                except (KeyError, ValueError):
                    continue

        style_kinds: list[NumberFormatKind] = []
        cell_xfs = root.find(f"{{{NS_MAIN}}}cellXfs")
        if cell_xfs is not None:
            for xf in cell_xfs.findall(f"{{{NS_MAIN}}}xf"):
                try:
                    fid = int(xf.attrib.get("numFmtId", "0"))
                except ValueError:
                    fid = 0
                fmt_code = custom_fmts.get(fid)
                style_kinds.append(classify_format_code(fid, fmt_code))

        return cls(style_kinds)

    def get_kind(self, style_idx: int | None) -> NumberFormatKind:
        if style_idx is None or style_idx < 0 or style_idx >= len(self._style_kinds):
            return NumberFormatKind.GENERAL
        return self._style_kinds[style_idx]


class HeaderClassifier:
    """Classifies column headers and PivotCache field names into semantic roles."""

    @staticmethod
    def _compile_keywords(keywords: Iterable[str]) -> tuple[re.Pattern[str], ...]:
        patterns: list[re.Pattern[str]] = []
        for raw in keywords:
            kw = raw.lower()
            if not kw:
                continue
            prefix = r"\b" if kw[0].isalnum() else ""
            suffix = r"\b" if kw[-1].isalnum() else ""
            patterns.append(re.compile(prefix + re.escape(kw) + suffix))
        return tuple(patterns)

    def __init__(
        self,
        extra_financial: Iterable[str] = (),
        extra_non_financial: Iterable[str] = (),
        extra_id: Iterable[str] = (),
        extra_pii: Iterable[str] = (),
    ) -> None:
        self._financial = self._compile_keywords((*extra_financial, *_DEFAULT_FINANCIAL_KEYWORDS))
        self._non_financial = self._compile_keywords((*extra_non_financial, *_DEFAULT_NON_FINANCIAL_KEYWORDS))
        self._pseudonym_id = self._compile_keywords((*extra_id, *_DEFAULT_PSEUDONYM_ID_KEYWORDS))
        self._pii = self._compile_keywords((*extra_pii, *_DEFAULT_PII_KEYWORDS))
        self._qualifier = self._compile_keywords(_DEFAULT_QUALIFIER_KEYWORDS)

    def classify_header(self, header_text: str) -> ColumnRole:
        """Determine the semantic role of a column header or PivotCache field name."""
        if not header_text:
            return ColumnRole.UNKNOWN
        norm = " ".join(header_text.strip().lower().split())
        if not norm:
            return ColumnRole.UNKNOWN

        if any(pat.search(norm) for pat in self._pii) or (SIN_WORDS.search(norm) and names_a_number(norm)):
            return ColumnRole.PII_TEXT

        if "amount" in norm or "sum of" in norm or "balance" in norm:
            return ColumnRole.FINANCIAL

        if norm in _EXACT_PSEUDONYM_ID_HEADERS:
            return ColumnRole.PSEUDONYM_ID
        for pat in self._pseudonym_id:
            if pat.search(norm):
                return ColumnRole.PSEUDONYM_ID

        for pat in self._non_financial:
            if pat.search(norm):
                return ColumnRole.NON_FINANCIAL

        if norm in ("currency", "transaction currency", "global currency", "local currency", "curr"):
            return ColumnRole.NON_FINANCIAL

        for pat in self._financial:
            if pat.search(norm):
                return ColumnRole.FINANCIAL

        # "Prior Year Revenue" is an amount, and so is "Period 1" over amounts: only a heading of nothing else holds no amount.
        if any(pat.fullmatch(norm.strip(" :#.()")) for pat in self._qualifier):
            return ColumnRole.QUALIFIER
        # "Company" or "Client" alone heads a column of names, as with --numbers shift. "Customer #" heads numbers, "Client:" a title.
        if words.name_head(norm) == "COMPANY" and not names_a_number(norm) and not norm.endswith(":"):
            return ColumnRole.PII_TEXT
        return ColumnRole.UNKNOWN

    def id_floor(self, header_text: str) -> int | None:
        """From which size on a whole number under this heading is an ID. None: it is none, at any size."""
        role = self.classify_header(header_text)
        if role == ColumnRole.PSEUDONYM_ID:
            return 1
        norm = " ".join((header_text or "").lower().split())
        if role == ColumnRole.PII_TEXT:
            # "Manager" over a number is somebody's number. "Department budget" is an amount, and "Contact count" counts.
            counted = any(pat.search(norm) for pat in (*self._financial, *self._non_financial, *self._qualifier))
            return None if counted and not names_a_number(norm) else 1
        return _LONG_ID if role != ColumnRole.FINANCIAL and names_a_number(norm) else None

    @staticmethod
    def pii_kind(header_text: str) -> str:
        """Return an Anonymizit label kind for a PII header."""
        norm = " ".join((header_text or "").strip().lower().split())
        if any(kw in norm for kw in _PERSON_PII_KEYWORDS):
            return "PERSON"
        if any(kw in norm for kw in _JOB_TITLE_PII_KEYWORDS):
            return "JOB_TITLE"
        if any(kw in norm for kw in _COMPANY_PII_KEYWORDS):
            return "COMPANY"
        if any(kw in norm for kw in _ADDRESS_PII_KEYWORDS):
            return "ADDRESS"
        return "COMPANY" if words.name_head(norm) == "COMPANY" else "NAME"


_LONG_ID = 10_000  # shorter invoice and line numbers say little and stay, like with --numbers shift


def names_a_number(heading: str) -> bool:
    """The list of the shift engine, which reads "Employee #" as "Employee"."""
    return words.is_code(heading.replace("#", " no "))


def is_id_number(value: float, fmt_kind: NumberFormatKind, col_role: ColumnRole, floor: int | None) -> bool:
    """Whether a numeric cell names a person, an account or a paper instead of counting something."""
    if floor is None or not math.isfinite(value) or value != math.trunc(value) or abs(value) < floor:
        return False
    if fmt_kind == NumberFormatKind.FINANCIAL_FMT:
        return col_role == ColumnRole.PSEUDONYM_ID  # elsewhere the format says that it is an amount
    return fmt_kind not in (NumberFormatKind.DATE, NumberFormatKind.PERCENT)


def should_scale_number(value: float, fmt_kind: NumberFormatKind, col_role: ColumnRole) -> bool:
    """Decide whether a numeric cell value is a financial figure that should be scaled."""
    if not math.isfinite(value) or value == 0.0:
        return False
    if fmt_kind in (NumberFormatKind.DATE, NumberFormatKind.PERCENT):
        return False
    if col_role in (ColumnRole.NON_FINANCIAL, ColumnRole.PSEUDONYM_ID):
        return False
    if col_role == ColumnRole.QUALIFIER:
        return fmt_kind == NumberFormatKind.FINANCIAL_FMT
    if col_role == ColumnRole.FINANCIAL:
        return True
    if fmt_kind == NumberFormatKind.FINANCIAL_FMT:
        return True

    is_int = value == math.trunc(value)
    if is_int:
        return False
    return abs(value) < 1e11


class IDPseudonymizer:
    """Deterministic, collision-free 1-to-1 numeric ID pseudonymizer.

    Maps sensitive numeric identifiers (GL account numbers, employee PINs /
    PersNo., Company Codes) to same-digit-length fake integers consistently
    across every worksheet and PivotCache so VLOOKUP / INDEX-MATCH joins stay intact.
    """

    def __init__(self, salt: str) -> None:
        self._salt = salt
        self._map: dict[int, int] = {}
        self._used: set[int] = set()

    def known(self, digits: str) -> str:
        """The new number of an ID that was replaced before, for lists and filters. Any other number stays."""
        return str(self._map.get(int(digits), digits))

    def pseudonymize_int(self, value: int) -> int:
        """Deterministically map an integer ID to a same-digit-length fake integer."""
        if value == 0:
            return 0
        cached = self._map.get(value)
        if cached is not None:
            return cached

        sign = -1 if value < 0 else 1
        abs_val = abs(value)
        digits = len(str(abs_val))
        lo = 10 ** (digits - 1) if digits > 1 else 1
        hi = (10**digits) - 1
        span = hi - lo + 1

        digest = hashlib.sha256(f"{self._salt}:ID:{abs_val}".encode()).digest()
        start = int.from_bytes(digest[:8], "big") % span
        new = value  # when every other number of its length is taken
        for step in range(span):
            candidate = sign * (lo + (start + step) % span)
            if candidate != value and candidate not in self._used:
                new = candidate
                break
        self._map[value] = new
        self._used.add(new)
        return new


# --- Formula string-literal sync & hardcoded constant detection ---

_EXCEL_STRING_LITERAL_RE = re.compile(r'"((?:""|[^"])*)"')
_QUOTED_SHEET_RE = re.compile(r"'(?:''|[^'])*'!")
_CRITERIA_PREFIX_RE = re.compile(r"^(=|<>|>=|<=|>|<)(.+)$")
_STANDALONE_NUMBER_RE = re.compile(r"(?<![A-Za-z0-9_$.])(\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?)(?![A-Za-z0-9_$.])")
_UNIT_SCALING_CONSTANTS = frozenset({1e3, 1e4, 1e5, 1e6, 1e9, 1e12})


def sync_formula_string_literals(formula: str, changed_mapping: Mapping[str, str]) -> tuple[str, int]:
    """Replace quoted string literals inside `formula` if they appear in `changed_mapping`.

    Also handles SUMIF/COUNTIF criteria prefixes such as `"=Mary Daughton"`.
    """
    if not changed_mapping or '"' not in formula:
        return formula, 0

    replacements = 0

    def _replace(match: re.Match[str]) -> str:
        nonlocal replacements
        raw_inner = match.group(1)
        unescaped = raw_inner.replace('""', '"')

        if unescaped in changed_mapping:
            replacements += 1
            escaped = changed_mapping[unescaped].replace('"', '""')
            return f'"{escaped}"'

        cm = _CRITERIA_PREFIX_RE.match(unescaped)
        if cm:
            op, payload = cm.group(1), cm.group(2)
            if payload in changed_mapping:
                replacements += 1
                escaped = (op + changed_mapping[payload]).replace('"', '""')
                return f'"{escaped}"'

        return match.group(0)

    updated = _EXCEL_STRING_LITERAL_RE.sub(_replace, formula)
    return updated, replacements


def find_hardcoded_numeric_constants(formula: str, threshold: float = 1000.0) -> list[float]:
    """Find standalone numeric literals inside `formula` with `abs(n) >= threshold`.

    Excludes quoted strings, quoted sheet names, cell references, and power-of-10 unit divisors.
    """
    if not formula:
        return []
    cleaned = _EXCEL_STRING_LITERAL_RE.sub('""', formula)
    cleaned = _QUOTED_SHEET_RE.sub("SHEET!", cleaned)
    found: list[float] = []
    for m in _STANDALONE_NUMBER_RE.finditer(cleaned):
        try:
            val = float(m.group(1))
        except ValueError:
            continue
        if abs(val) >= threshold and abs(val) not in _UNIT_SCALING_CONSTANTS:
            found.append(val)
    return found
