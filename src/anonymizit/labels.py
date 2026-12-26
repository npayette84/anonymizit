"""One shared list of names, so the same value gets the same label everywhere."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass

COMPANY_SUFFIXES = (
    r"inc(?:orporated)?|ltd|limited|llc|llp|lp|corp(?:oration)?|company|co|plc|gmbh|ag|bv|nv|sa|sas|sarl"
    r"|lt[ée]e|enr|senc(?:rl)?|s\.?e\.?n\.?c\.?(?:r\.?l\.?)?"
)
_SUFFIX = re.compile(rf"[\s,]+(?:{COMPANY_SUFFIXES})\.?$", re.I)
_LEAD = re.compile(
    r"^(?:the|la soci[ée]t[ée]|soci[ée]t[ée]|la compagnie|compagnie|groupe|l['’]entreprise|entreprise)\s+",
    re.I,
)

# Kinds that hide_details controls. All others always go.
DETAIL_KINDS = {"JOB_TITLE", "AMOUNT", "PERCENT", "REFERENCE", "DATE", "NUMBER"}

# Two deals can share an amount or a date by chance. A title or a contract number is one thing.
CHANCE_KINDS = DETAIL_KINDS - {"JOB_TITLE", "REFERENCE"}

NAME_KINDS = ("COMPANY", "PERSON", "PLACE", "PRODUCT", "NAME")


def plain(value: str) -> str:
    """Case, accents, punctuation and spacing do not make a value different."""
    text = unicodedata.normalize("NFKD", value)
    text = "".join(c for c in text if not unicodedata.combining(c)).casefold()
    return re.sub(r"[^\w%$€£]+", " ", text).strip()


def company_core(value: str) -> str:
    """'The Boreal Freight Inc.' and 'Boreal Freight' are one company."""
    value = value.strip().rstrip(",;:")
    previous = None
    while previous != value:
        previous = value
        value = _SUFFIX.sub("", value).strip()
    shorter = _LEAD.sub("", value).strip()
    return shorter or value


def _digits(value: str) -> str:
    return re.sub(r"\D", "", value)


def _number(value: str) -> str:
    """187,500 and 187 500 $ are one amount. So are 2.4 million and 2,4 M."""
    text = re.sub(r"[\u00a0\u202f]", " ", value.casefold())
    text = re.sub(r"(?<=\d)[ ,'’.](?=\d{3}(?!\d))", "", text)
    text = re.sub(r"(?<=\d),(?=\d)", ".", text)
    numbers = re.findall(r"\d+(?:\.\d+)?", text)
    if not numbers:
        return plain(value)
    numbers = [f"{float(n):g}" if len(n) < 15 else n for n in numbers]
    scale = re.search(r"\d\s*(k|m|b|bn|thousand|mille|million|milliard|billion)", text)
    return " ".join(numbers) + ({"mille": "k", "thousand": "k", "bn": "b", "billion": "b", "milliard": "b"}.get(scale.group(1), scale.group(1)[0]) if scale else "")


_MONTH = {
    m: i // 2 % 12 + 1
    for i, m in enumerate(
        "jan jan feb fev mar mar apr avr may mai jun juin jul juil aug aou sep sep oct oct nov nov dec dec".split()
    )
}


def _date(value: str) -> str:
    """March 4, 2024 and 4 mars 2024 are one day."""
    text = plain(value)
    month = next((_MONTH[w[:n]] for w in text.split() for n in (4, 3) if w[:n] in _MONTH), None)
    numbers = [int(n) for n in re.findall(r"\d+", text)]
    if month and numbers:
        year = next((n for n in numbers if n > 31), 0)
        day = next((n for n in numbers if n <= 31), 0)
        return f"{year}-{month}-{day}"
    if len(numbers) == 3 and numbers[0] > 31:
        return f"{numbers[0]}-{numbers[1]}-{numbers[2]}"
    return text


def _squashed(value: str) -> str:
    """DRT 1234, DRT-1234 and DRT1234 are one course."""
    return re.sub(r"[ -]", "", plain(value))


@dataclass(frozen=True)
class Known:
    kind: str
    label: str
    value: str
    # Short or everyday words only count when they are written with the same capitals.
    exact_case: bool = False


class Labels:
    def __init__(self) -> None:
        self._labels: dict[tuple[str, str], str] = {}
        self._counts: dict[str, int] = {}
        self.originals: dict[str, Known] = {}
        self._courses: dict[str, str | None] = {}  # squashed: the numbers and titles of courses, and their labels

    def show_as_reference(self, value: str) -> None:
        """What a model took for a name is a course. It stays a name for everything that looks for names, and only its label says REFERENCE."""
        self._courses.setdefault(_squashed(value), None)

    def _key(self, kind: str, value: str) -> str:
        if kind == "COMPANY":
            return plain(company_core(value))
        if kind in {"PHONE", "ID_NUMBER", "CARD"}:
            return _digits(value) or plain(value)
        if kind in {"AMOUNT", "PERCENT"}:
            return _number(value)
        if kind == "DATE":
            return _date(value)
        return plain(value)

    def label(self, kind: str, value: str, exact_case: bool = False, remember: bool = True) -> str:
        """The label for a value, made on first use. With remember=False it is not looked for anywhere else."""
        key = self._key(kind, value)
        found = self._labels.get((kind, key))
        if found is None and kind in NAME_KINDS:
            # A model can call the same name a company here and a place there. It stays one name.
            other = plain(company_core(value))
            found = next((v for (k, x), v in self._labels.items() if k in NAME_KINDS and x == other), None)
        if found is None and (course := _squashed(value)) in self._courses and kind in {*NAME_KINDS, "JOB_TITLE", "REFERENCE"}:
            found = self._courses[course] or self._labels.get(("REFERENCE", self._key("REFERENCE", value)))
            if found is None:
                self._counts["REFERENCE"] = self._counts.get("REFERENCE", 0) + 1
                found = f"REFERENCE_{self._counts['REFERENCE']}"
            self._courses[course] = self._labels[(kind, key)] = found
        if found is None:
            self._counts[kind] = self._counts.get(kind, 0) + 1
            found = f"{kind}_{self._counts[kind]}"
            self._labels[(kind, key)] = found
        if remember:
            self.remember(kind, found, value, exact_case)
        return found

    def alias(self, kind: str, label: str, value: str, exact_case: bool = False) -> None:
        self._labels.setdefault((kind, self._key(kind, value)), label)
        self.remember(kind, label, value, exact_case)

    def remember(self, kind: str, label: str, value: str, exact_case: bool = False) -> None:
        value = re.sub(r"\s+", " ", value).strip()
        if value and value not in self.originals:
            self.originals[value] = Known(kind, label, value, exact_case)

    def counts(self) -> dict[str, int]:
        return dict(sorted(self._counts.items()))

