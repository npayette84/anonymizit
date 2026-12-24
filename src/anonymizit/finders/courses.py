"""Numbers of university courses, like DRT1234 or "MAT 1400". The models take them for companies, places or job titles.

They are references: replaced like a contract number, or left with --keep-details. But "NKRT360" and "NKRT 1000" look the
same, and names always go. So with --keep-details only a number that is called a course somewhere stays.
Where nothing is kept, a document about teaching is enough: the number goes in any case, and only its label changes.
"""

from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import replace

from ..labels import COMPANY_SUFFIXES, NAME_KINDS
from . import gliner, names
from .base import Span

# "NKRT 130,50 $" and "NKRT 1500 points" are prices.
_END = r"(?![\w-]|[.,]\d|[ \u00a0]?[$€£%]|[ \u00a0](?i:points?|pts?|dollars?|euros?|actions?|shares?)\b)"
CODE = re.compile(rf"(?<![\w-])(?P<letters>[A-Z]{{3,4}})(?P<gap>[ \u00a0-]?)(?P<digits>\d{{3,4}}[A-Z]{{0,2}}){_END}")
# In a French sentence, "Cours RCI 160" is a price too, so what stands apart needs four digits there.
_FRENCH, _ENGLISH = rf"[A-Z]{{3,4}}(?:-?\d{{3}}|[ \u00a0-]?\d{{4}})[A-Z]{{0,2}}{_END}", rf"[A-Z]{{3,4}}[ \u00a0-]?\d{{3,4}}[A-Z]{{0,2}}{_END}"
_AND = r"(?:,? (?:et|ou|and|or) |[,;] ?| ?/ ?)"
_CALLED = re.compile(
    rf"(?<!\w)(?:(?i:cours|pr[ée]alables?|pr[ée][ -]?requis|co-?requis)[ \u00a0]?:?[ \u00a0]?(?P<french>{_FRENCH}(?:{_AND}{_FRENCH})*)"
    rf"|(?i:courses?|(?:pre|co)-?requisites?)(?: (?i:number|code))?[ \u00a0]?:?[ \u00a0]?(?P<english>{_ENGLISH}(?:{_AND}{_ENGLISH})*))"
)
_NO_COURSE = re.compile(r"\b(?:en|la|une|of|due|golf|race|training|main)[\s-]+$", re.I)  # "en cours", "of course", "la course"
TEACHING = re.compile(r"\b(?:[ée]tudiante?s?|students?|enseignante?s?|professeure?s?|professors?|pr[ée]alables?|prerequisites?|corequis|syllabus|plan de cours|course outline|facult[ée]|faculty)\b", re.I)
_DEFINED = re.compile(r"\s*\([^)]*[\"“«]")  # NKRT360 (the "Halo") is a company
_ABOUT = set("cours course courses sigle sigles préalable préalables prérequis prerequisite prerequisites corequis code codes section sections groupe groupes group groups".split())
_FORM = re.compile(rf"(?<!\w)(?i:{COMPANY_SUFFIXES})(?!\w)")
# What the models answer. The rules know why they call something a company, so theirs stays.
_MODELS = {*names.KINDS.values(), *gliner.ASKED.values()}


def called(text: str, details: bool) -> set[tuple[str, str]]:
    """The letters and digits of what this text calls a course. "cours DRT 1234, VISA 4242" can go on with something else, so where
    details are kept, a list only counts as long as the letters are the same."""
    out = set()
    for m in _CALLED.finditer(text):
        if not _NO_COURSE.search(text, max(0, m.start() - 12), m.start()):
            codes = list(CODE.finditer(m["french"] or m["english"]))
            for code in codes:
                if not details and code["letters"] != codes[0]["letters"]:
                    break
                # "cours NKRT 2024" can be a training of that year.
                if not code["gap"] or not re.match(r"(?:19|20)\d\d", code["digits"]):
                    out.add((code["letters"], code["digits"]))
    return out


def alone(texts: Iterable[str]) -> set[str]:
    """Letters that also stand without such a number, like the NKRT of "NKRT Capital". They can be a name."""
    with_number = re.compile(r"(?<![^\W\d_])[A-Z]{3,4}[ \u00a0-]?\d{3,4}")  # also in DRT1234-01 and DRT1234_plan.pdf
    return {word for text in texts for word in re.findall(r"(?<![^\W\d_])[A-Z]{3,4}(?![^\W\d_])", with_number.sub(" ", text))}


def _around(text: str, span: Span, inside: list[re.Match]) -> list[Span]:
    """The finding without the courses at its edges. What is left of it stays a finding."""
    start, end = span.start, span.end
    for m in inside:
        if m.start() <= start < m.end():
            start = m.end()
    for m in reversed(inside):
        if m.start() < end <= m.end():
            end = m.start()
    if (start, end) == (span.start, span.end):
        return [span]
    kept = re.search(r"\w(?:.*\w)?", text[start:end], re.S) if start < end else None
    if not kept or all(word.islower() or word.casefold() in _ABOUT for word in re.findall(r"[^\W\d_]+", kept.group())):
        return []
    return [replace(span, start=start + kept.start(), end=start + kept.end(), value=kept.group())]


def corrected(text: str, spans: list[Span], courses: set[tuple[str, str]], can_be_names: set[str], teaching: bool, details: bool) -> list[Span]:
    """The findings, with each course number as a reference instead of a name or a job title."""
    codes = list(CODE.finditer(text))
    wrong = [m for m in codes if (m["letters"], m["digits"]) in courses and m["letters"] not in can_be_names]
    if details and teaching:
        # Written in one word, it is replaced all the same, under the right label. Not "NKRT 1000": there the models can mean the NKRT.
        whole = {(s.start, s.end) for s in spans if (s.kind, s.priority) in _MODELS}
        wrong += [m for m in codes if not m["gap"] and m.span() in whole and m not in wrong and not _DEFINED.match(text, m.end())]
    if not wrong:
        return spans
    if not details:
        spans = [s for s in spans if not (s.detail and any(m.start() <= s.start and s.end <= m.end() for m in wrong))]
    out = []
    for span in spans:
        inside = [m for m in wrong if m.start() < span.end and span.start < m.end()]
        by_rule = (span.kind, span.priority) not in _MODELS and span.kind != "PERSON"
        out += [span] if not inside or by_rule or _FORM.search(span.value) else _around(text, span, inside)
    if details:
        # A name that still holds the number keeps its own label.
        left = [s for s in out if s.kind in NAME_KINDS]
        out += [Span(m.start(), m.end(), "REFERENCE", 71, m.group(), detail="courses") for m in wrong if not any(s.start < m.end() and m.start() < s.end for s in left)]
    return out
