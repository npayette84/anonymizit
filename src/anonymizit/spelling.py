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
from itertools import accumulate
from typing import NamedTuple

_DASHES = dict.fromkeys(map(ord, "‐‑‒–—−"), "-")
_QUOTES = dict.fromkeys(map(ord, "’‘ʼ´`"), "'")
_SAME = {**_DASHES, **_QUOTES}
# A word that goes on after the line: "Trem-" and "blay", or "TREM-" and "BLAY".
_CUT = re.compile(r"(?<=[^\W\d_])-\s+(?=[a-z])|(?<=[A-Z]{2})-\s+(?=[A-Z]{2})")
# A number that goes on after the line: "FY2025-" and "26", "24-cv-" and "01187".
_CUT_NUMBER = re.compile(r"(?<=\w-)\s+(?=\d)")
# T R E M B L A Y
# Letters that Unicode does not take apart.
_PAIRS = str.maketrans({"ß": "ss", "ẞ": "SS", "œ": "oe", "Œ": "OE", "æ": "ae", "Æ": "AE", "ł": "l", "Ł": "L", "ø": "o", "Ø": "O", "đ": "d", "Đ": "D", "ı": "i"})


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
        plain = "" if unicodedata.category(char) == "Cf" else unicodedata.normalize("NFKD", char).translate(_SAME).translate(_PAIRS)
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


def value_pattern(value: str) -> str:
    """Finds a value in a view when its spaces and dashes are written another way."""
    value = fold(value)
    out = []
    for piece in re.findall(r"\s+|-+|.", value, re.S):
        if piece.isspace():
            out.append(r"(?:\s+|\s?[-_/]\s?)")
        elif piece[0] == "-":
            out.append(r"(?:\s{0,2}-\s{0,40}|\s{0,3})")  # a line can end behind the dash
        else:
            out.append(re.escape(piece))
    # A digit can follow a name: the number of a footnote, or "Dupuis2".
    left, right = (r"[^\W\d_]" if end.isalpha() else r"[^\W_]" if end.isalnum() else "" for end in (value[:1], value[-1:]))
    left, right = left and f"(?<!{left})", right and f"(?!{right})"
    return left + "".join(out) + right


_WORD = re.compile(r"[^\W_]+")
_PIECE = re.compile(r"[^\W\d_]+|\d+")
_HUMP = re.compile(r"[^\W\d_](?<![A-Z])[A-Z]")
# A capital can also stand in front of these because a sentence starts there: "La marche à suivre" for a Lamarche.
_EVERYDAY = frozenset(
    "a an the in on at to by of or no so we my he me it is as if up do go be am and for not but new old all any one two our out own day way man men may can see say set get let put big red top low high"
    " open work home land free good over under after down back main part real case each every some such then than that this with from into just more most next last same very well what when"
    " la le les l un une des du de d en au aux et ou où si sa son ses ma mon mes ta ton tes ce cet ces ne ni se on il elle par pour sur sous sans dans avec bon bonne beau belle bel mal"
    " grand grande petit petite gros long haut bas nouveau vieux tout tous que qui plus moins bien très peu"
    " now us force sales service services book face time times shop store house light field point line side stone wood mark ford bank air sea sun star net web blue green black white gold water".split()
)
_NEAR = re.compile(r"\s{1,4}|\s{0,3}[-'.]\s{0,3}")


class Search:
    """Many values at once. loose ones match in any case, exact ones only as written or in capitals.

    A pattern is only tried where the first word of its value stands, so a thousand names take little longer than one.
    """

    def __init__(self) -> None:
        self._at_word: dict[str, list[re.Pattern]] = {}
        self._anywhere: list[re.Pattern] = []  # values that start with a sign
        self._letters: dict[str, _Shape] = {}
        self._spelled: set[str] = set()  # for single letters
        self._longest = 0

    def add(self, loose: list[str], exact: list[str]) -> None:
        for value in loose:
            self._add(value, re.compile(value_pattern(value), re.I))
        for value in exact:
            self._add(value, re.compile("|".join(map(value_pattern, dict.fromkeys((value, value.upper()))))))
        letters = _shapes(loose)
        self._letters |= letters
        spelled = letters.keys() | _shapes(exact).keys()
        self._spelled |= spelled
        self._longest = max(self._longest, *map(len, spelled), 0)

    def _add(self, value: str, pattern: re.Pattern) -> None:
        folded_value = fold(value)
        if not folded_value[:1].isalnum():
            self._anywhere.append(pattern)
            return
        # "Jean-Paul" can stand there as one word too.
        parts = re.match(r"[^\W_]+(?:-+[^\W_]+)*", folded_value).group().split("-")
        for key in {_PIECE.match("".join(parts[: n + 1])).group().casefold() for n in range(len(parts))}:
            self._at_word.setdefault(key, []).append(pattern)

    def find(self, text: str) -> Iterator[tuple[int, int, str]]:
        """Start, end and the squashed form of what stands there."""
        for view in views(text):
            for word in _PIECE.finditer(view.text):
                for pattern in self._at_word.get(word.group().casefold(), ()):
                    m = pattern.match(view.text, word.start())
                    if m:
                        yield *view.original(m.start(), m.end()), squashed(m.group())
            for pattern in self._anywhere:
                for m in pattern.finditer(view.text):
                    if m.end() > m.start():
                        yield *view.original(m.start(), m.end()), squashed(m.group())
        yield from self._in_pieces(folded(text))

    def _is_cut(self, letters: str, pieces: list[str]) -> bool:
        """Whether these pieces are a cut name, like "Trem blay", or other words that only sound like it, like "La marche" or "Carl a"."""
        shape = self._letters[letters]
        if len(pieces) >= len(shape.words) + 3:
            return True  # too many to be anything else
        capitals = all(piece.isupper() for piece in pieces)
        at = 0
        for piece in pieces:
            end = at + len(squashed(piece))
            whole = at in shape.words and (end in shape.words or end == len(letters))
            if not whole and piece.casefold() in _EVERYDAY:
                return False
            if not capitals and (piece[0].islower() if at == 0 else piece[0].isupper() and at not in shape.words | shape.capitals):
                return False
            at = end
        return True

    def _in_pieces(self, view: View) -> Iterator[tuple[int, int, str]]:
        """Values with other spaces than usual: "J A N E", "BorealFreight", or "Bor eal" at the end of a line or in a PDF."""
        words = [(m.start(), m.end(), m.group().casefold()) for m in _WORD.finditer(view.text)]
        between = [view.text[one[1] : two[0]] for one, two in zip(words, words[1:])] + ["|"]
        near = [_NEAR.fullmatch(gap) is not None for gap in between]
        for first, (start, end, joined) in enumerate(words):
            if joined in self._letters and len(self._letters[joined].words) > 1 and (len(joined) >= 10 or _HUMP.search(view.text, start, end)):
                yield *view.original(start, end), joined
            single = _is_letter(joined)
            for at in range(first + 1, len(words)):
                if not near[at - 1] or len(joined) >= self._longest:
                    break
                joined += words[at][2]
                single = single and _is_letter(words[at][2])
                if joined not in self._spelled:
                    continue
                if not single:
                    # "Mario n'a pas" is no Marion.
                    hangs = _is_letter(words[at][2]) and re.match(r"-|'(?!s\b)", view.text[words[at][1] :], re.I)
                    if not hangs and joined in self._letters and "." not in "".join(between[first:at]) and self._is_cut(joined, [view.text[a:b] for a, b, _ in words[first : at + 1]]):
                        yield *view.original(start, words[at][1]), joined
                    continue
                # Three single letters are often initials. A short name has to be all that is spelled there.
                before = first > 0 and near[first - 1] and _is_letter(words[first - 1][2])
                after = near[at] and _is_letter(words[at + 1][2])
                if len(joined) >= 5 or (len(joined) >= 3 and not (before and after)):
                    yield *view.original(start, words[at][1]), joined


class _Shape(NamedTuple):
    words: frozenset[int]  # where each word of a value starts, counted in its letters
    capitals: frozenset[int]


def _shapes(values: list[str]) -> dict[str, _Shape]:
    """The values by their letters alone. Numbers are not looked for in pieces."""
    out: dict[str, _Shape] = {}
    for value in values:
        letters = squashed(value)
        if sum(c.isalpha() for c in letters) < 3:
            continue
        sizes = [len(squashed(word)) for word in _WORD.findall(value)]
        plain = re.sub(r"[\W_]+", "", fold(value))
        out[letters] = _Shape(frozenset([0, *accumulate(sizes[:-1])]), frozenset(i for i, c in enumerate(plain) if c.isupper()))
    return out


_USUAL_FONT = re.compile(
    r"(?:[A-Z]{6}\+)?(?:times|helvetica|courier|arial|symbol|zapf ?dingbats|wingdings|calibri|cambria|georgia|verdana|tahoma|garamond|liberation|dejavu|noto|roboto|open ?sans|lato)"
    r"(?:new|roman|sans|serif|mono|math|ps|mt|ms|bold|italic|oblique|regular|light|medium|narrow|black|condensed|unicode|neue|text|display|std|book|[-, \d])*",
    re.I,
)


def in_words(name: str) -> str:
    """The name of a font as words: "BorealSans-Bold" and "Borealsans" are "Boreal Sans" to a reader. Nothing for a font that everybody has."""
    if _USUAL_FONT.fullmatch(name):
        return ""
    apart = re.sub(r"(?<=[a-z])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])", " ", name)
    return re.sub(r"(?<=\w)(?=(?:sans|serif|slab|mono|text|display|head|pro|std|office|bold|light|regular)\b)", " ", apart, flags=re.I)


def _is_letter(word: str) -> bool:
    return len(word) == 1 or word in {"ss", "oe", "ae"}
