"""Finds a known value again when it is written another way.

HELENE COTE is Hélène Côté. So is a name with soft hyphens in it, one that a line break cuts in two,
and one set with a space between all its letters. A search runs over simpler copies of the text,
and every hit is given back as a place in the text itself.
"""

from __future__ import annotations

import re
import unicodedata
from collections.abc import Iterator
from dataclasses import dataclass
from functools import lru_cache

_DASHES = dict.fromkeys(map(ord, "‐‑‒–—−"), "-")
_QUOTES = dict.fromkeys(map(ord, "’‘ʼ´`"), "'")
_SAME = {**_DASHES, **_QUOTES}
# A word that goes on after the line: "Trem-" and "blay", or "TREM-" and "BLAY".
_CUT = re.compile(r"(?<=[^\W\d_])-\s+(?=[a-z])|(?<=[A-Z]{2})-\s+(?=[A-Z]{2})")
# A number that goes on after the line: "FY2025-" and "26", "24-cv-" and "01187".
_CUT_NUMBER = re.compile(r"(?<=\w-)\s+(?=\d)")
# T R E M B L A Y
_SPREAD = re.compile(r"(?<![^\W_])(?:[^\W_]\s{1,4}){3,}[^\W_](?![^\W_])")


@dataclass(frozen=True)
class View:
    """A simpler copy of a text. places holds where each of its characters starts and ends in the original."""

    text: str
    places: tuple[tuple[int, int], ...] | None = None  # None when nothing moved

    def original(self, start: int, end: int) -> tuple[int, int]:
        if self.places is None:
            return start, end
        return self.places[start][0], self.places[end - 1][1]


@lru_cache(maxsize=4096)
def folded(text: str) -> View:
    """No accents, no joined letters, no invisible characters, one kind of dash and quote."""
    if text.isascii():
        return View(text)
    out: list[str] = []
    places: list[tuple[int, int]] = []
    for at, char in enumerate(text):
        plain = "" if unicodedata.category(char) == "Cf" else unicodedata.normalize("NFKD", char).translate(_SAME)
        kept = [c for c in plain if not unicodedata.combining(c)]
        if not kept and places:
            # An accent or an invisible character belongs to the letter before it.
            places[-1] = places[-1][0], at + 1
        out += kept
        places += [(at, at + 1)] * len(kept)
    return View("".join(out), tuple(places))


@lru_cache(maxsize=4096)
def tidied(text: str) -> View:
    """The same text for the patterns and the models: invisible characters out, letters and accents in one piece."""
    view = View(text) if text.isascii() else _composed(text)
    cuts = list(_CUT_NUMBER.finditer(view.text))
    return _without(view, cuts) if cuts else view


def _composed(text: str) -> View:
    out: list[str] = []
    places: list[tuple[int, int]] = []
    for m in re.finditer(r"(?s).[\u0300-\u036f\u00ad\u200b-\u200f\u2060\ufeff]*", text):
        kept = "".join(c for c in m.group() if unicodedata.category(c) != "Cf")
        if "\ufb00" <= kept[:1] <= "\ufb06":
            kept = unicodedata.normalize("NFKC", kept)
        # Non-breaking hyphens stand in most phone numbers that Word broke a line at once.
        kept = unicodedata.normalize("NFC", kept).translate({0x2010: "-", 0x2011: "-"})
        out.append(kept)
        places += [m.span()] * len(kept)
    return View("".join(out), tuple(places))


def fold(value: str) -> str:
    return folded(value).text


def squashed(value: str) -> str:
    """Only the letters and digits, all small. Two spellings of one value give the same."""
    return re.sub(r"[\W_]+", "", fold(value)).casefold()


def _without(view: View, gaps: list[re.Match]) -> View:
    text, places, at = "", [], 0
    old = view.places or tuple((i, i + 1) for i in range(len(view.text)))
    for gap in gaps:
        text += view.text[at : gap.start()]
        places += old[at : gap.start()]
        at = gap.end()
    return View(text + view.text[at:], tuple([*places, *old[at:]]))


@lru_cache(maxsize=4096)
def views(text: str) -> tuple[View, ...]:
    """The text to search in: as it reads, and with words that a line break cuts put together again."""
    first = folded(text)
    cuts = list(_CUT.finditer(first.text))
    return (first, _without(first, cuts)) if cuts else (first,)


def spread_out(text: str) -> Iterator[View]:
    """Stretches of single letters with spaces between them, without those spaces."""
    first = folded(text)
    for run in _SPREAD.finditer(first.text):
        at = [i for i in range(run.start(), run.end()) if not first.text[i].isspace()]
        yield View("".join(first.text[i] for i in at).casefold(), tuple(first.original(i, i + 1) for i in at))


def value_pattern(value: str) -> str:
    """Finds a value in a view when its spaces and dashes are written another way."""
    value = fold(value)
    out = []
    for piece in re.findall(r"\s+|-+|.", value, re.S):
        if piece.isspace():
            out.append(r"\s+")
        elif piece[0] == "-":
            out.append(r"[-\s]{0,3}")
        else:
            out.append(re.escape(piece))
    left = r"(?<![^\W_])" if value[:1].isalnum() else ""
    right = r"(?![^\W_])" if value[-1:].isalnum() else ""
    return left + "".join(out) + right


class Search:
    """Many values at once. loose ones match in any case, exact ones only as written or in capitals."""

    def __init__(self, loose: list[str], exact: list[str]) -> None:
        def together(values, flags=0):
            return re.compile("|".join(map(value_pattern, values)), flags) if values else None

        both = [form for value in exact for form in (value, value.upper())]
        self._patterns = [p for p in (together(loose, re.I), together(both)) if p]
        self._letters = {s: v for v in [*loose, *exact] if len(s := squashed(v)) >= 5}

    def find(self, text: str) -> Iterator[tuple[int, int, str]]:
        """Start, end and the squashed form of what stands there."""
        for view in views(text):
            for pattern in self._patterns:
                for m in pattern.finditer(view.text):
                    if m.end() > m.start():
                        yield *view.original(m.start(), m.end()), squashed(m.group())
        for view in spread_out(text):
            for letters in self._letters:
                at = view.text.find(letters)
                while at >= 0:
                    yield *view.original(at, at + len(letters)), letters
                    at = view.text.find(letters, at + 1)
