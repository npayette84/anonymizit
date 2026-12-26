"""Numbers of university courses, like DRT1234 or "MAT 1400". The models take them for companies, places or job titles.

They are references: replaced like a contract number, or left with --keep-details. But "NKRT360" and "NKRT 1000" look the
same, and names always go. So only a number that is called a course somewhere can stay, with --keep-details.

Any other one goes, and only its label is a question. The models decide by the sentence around it, and nearly any sentence
can mislead them. So their answer doesn't count: letters with a number are a reference, whatever the university writes them like,
unless the document itself shows a name: "NKRT360 Inc.", "our supplier NKRT360", or NKRT somewhere on its own.
"""

from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import replace

from ..labels import COMPANY_SUFFIXES, NAME_KINDS, company_core
from . import cells, gliner, names, titles
from .base import Span

# "NKRT 130,50 $" and "NKRT 1500 points" are prices.
_END = r"(?![\w-]|[.,]\d|[ \u00a0]?[$€£%]|[ \u00a0](?i:points?|pts?|dollars?|euros?|actions?|shares?)\b)"
CODE = re.compile(rf"(?<![\w-])(?P<letters>[A-Z]{{3,4}})(?P<gap>[ \u00a0-]?)(?P<digits>\d{{3,4}}[A-Z]{{0,2}}){_END}")
# In a French sentence, "Cours RCI 160" is a price too, so what stands apart needs four digits there.
_FRENCH, _ENGLISH = rf"[A-Z]{{3,4}}(?:-?\d{{3}}|[ \u00a0-]?\d{{4}})[A-Z]{{0,2}}{_END}", rf"[A-Z]{{3,4}}[ \u00a0-]?\d{{3,4}}[A-Z]{{0,2}}{_END}"
_AND = r"(?:,? (?:et|ou|and|or) |[,;] ?| ?/ ?)"
_CALLED = re.compile(
    rf"(?<!\w)(?:(?i:cours|pr[ée]alables?|pr[ée][ -]?requis|co-?requis)[ \u00a0]?:?[ \u00a0]?(?P<french>{_FRENCH}(?:{_AND}{_FRENCH})*)"
    rf"|(?i:courses?|(?:pre|co)-?requisites?)(?: (?i:number|code))?[ \u00a0]?:?[ \u00a0]?(?P<english>{_ENGLISH}(?:{_AND}{_ENGLISH})*)"
    rf"|(?i:courses? (?:numbers?|codes?)|(?:num[ée]ros?|sigles?|codes?) (?:de|du|des) cours(?: universitaires?)?) \((?P<inside>{_ENGLISH}(?:{_AND}{_ENGLISH})*)\))"
)
_NO_COURSE = re.compile(r"\b(?:en|la|une|of|due|golf|race|training|main)[\s-]+$", re.I)  # "en cours", "of course", "la course"
_DEFINED = re.compile(r"\s*\([^)]*[\"“«]")  # NKRT360 (the "Halo") is a company
_ABOUT = set("cours course courses sigle sigles préalable préalables prérequis prerequisite prerequisites corequis code codes section sections groupe groupes group groups".split())
_AS_A_FIRM = re.compile(rf",?[ \u00a0](?!(?:sa|co)[ \u00a0-][a-zà-ÿ])(?i:{COMPANY_SUFFIXES})(?!\w)")  # not "sa première partie"
_FORM = re.compile(rf"(?<!\w)(?i:{COMPANY_SUFFIXES})(?!\w)")
# What the models answer. The rules know why they call something a company, so theirs stays.
_MODELS = {*names.KINDS.values(), *gliner.ASKED.values()}
_GUESSES = _MODELS | {("NAME", 20)}  # and a word that no dictionary has

# The many ways to write one: CS 101, COMP1511, INFO-F-101, LINFO1101, 8INF259, CSC108H1, BIO 101L, MATH-101(a), CSCI-UA 101, 420-KB1-LG,
# 101-901-RE. Also in "BIO1153_notes.pdf". The short ones, CS50 and ASTRO 7A, only count where something was found there. "TX 75001" is an address.
_TAIL = r"(?:\d{3,5}[A-Z]{0,2}\d?(?:[-./][A-Z0-9]{1,4}){0,2}(?:\([a-z]\))?|\d[A-Z]\d\d|(?P<short>\d{1,2}[A-Z]|\d\d))"
SHAPE = re.compile(
    rf"(?<![^\W_]|[@/.-])(?:(?P<letters>\d?[A-Z]{{2,8}})(?:-[A-Z]{{2}}(?=[ \u00a0])|-[A-Z]{{1,2}}(?=-))?(?P<gap>[ \u00a0-]?)(?!(?<=[ \u00a0])\d{{5}}(?!\d)){_TAIL}"
    r"|[A-Z]{1,3}\d[A-Z]{1,3}\d{3}|\d{3}-(?=[\d-]*[A-Z])[A-Z0-9]{3}-[A-Z0-9]{2,3})"
    r"(?![^\W_]|@|-(?![a-zà-ÿ]{3})|[.,]\d|[ \u00a0]?[$€£%]|[ \u00a0]\d{3}(?!\d)|[ \u00a0](?i:points?|pts?|dollars?|euros?|actions?|shares?|staff|employees|people|units|employ[ée]s|personnes|unit[ée]s|postes|hrs)\b)"
)
_YEAR = re.compile(r"(?:199|20[0-3])\d")
# Not "in due course", "the ordinary course of business", "training course", "au cours de", "le cours de l'action" or "examen du dossier".
_TEACHING = re.compile(
    r"\b(?:[ée]tudiante?s?|students?|enseignante?s?|professeure?s?|professors?|pr[ée]alables?|prerequisites?|corequis|syllabus|syllabi|semesters?|semestres?|trimestres? d['’](?:automne|hiver|[ée]t[ée])"
    r"|(?<!of )(?<!due )(?<!ordinary )(?<!normal )(?<!usual )(?<!golf )(?<!race )(?<!training )courses?(?! (?:of|corrections?)\b)|(?<!en )(?<!au )cours(?! (?:du\b|de l['’]))|teach(?:es|ing)?|taught|enseigne(?:nt|r)?"
    r"|electives?|homework|midterms?|essays?|exams?|night class(?:es)?|lecture (?:list|notes|hall)|lecturers?|facult[ée] d|universit(?:y|[ée])|c[ée]gep)\b", re.I
)
# How a course is called, whatever its subject: "Introduction to ...", "Fondements de ...", "Calculus II", "the seminar on ...".
_TITLE_STARTS = re.compile(
    r"(?<!\w)(?:(?:introduction|initiation) (?:to|[àa]|aux?)|(?:principles|foundations?|fundamentals|elements|topics|issues|methods|readings|seminar|workshop|practicum|history|theory|philosophy|sociology) (?:of|in|on)"
    r"|(?:principes|fondements|[ée]l[ée]ments|notions|m[ée]thodes|s[ée]minaire|atelier|histoire|th[ée]ories?|philosophie|sociologie|didactique) (?:de|du|des|d['’]|en|sur)"
    r"|(?:(?:courses?|class|seminar|module|lecture)(?: (?:in|on|called|titled))|(?:cours|s[ée]minaire|unit[ée] d['’]enseignement)(?: (?:de|en|sur|intitul[ée]))?)[ \u00a0]?:?[ \u00a0]?[\"“«]?[ \u00a0]?)[^.;:!?()\n]{0,50}$", re.I
)
_TAUGHT = re.compile(
    r"\b(?:teach(?:es|ing)?|taught|enseigne(?:nt|r)?|enrolled in|registered for|inscrite?s? (?:[àa]|en|aux?)|passed|failed|dropped|r[ée]ussi|[ée]chou[ée])[ \u00a0](?:(?:[A-ZÀ-Ý][\w'’-]*+|and|et|of|de|du|des|the|le|la|les)(?:,?[ \u00a0]))*$"
)
_LEVEL = re.compile(r"[ \u00a0](?:I{1,3}|IV|V)$")
_FIRM_WORDS = re.compile(
    r"\b(?:services?|group|groupe|solutions?|consulting|consultants?|conseils?|partners|partenaires|associates|associ[ée]s|holdings?|capital|enterprises?|entreprises?|agency|agence|studios?|labs?|foundation inc|bank|banque"
    r"|systems|syst[èe]mes|industries|technologies|universit(?:y|[ée])|college|coll[èe]ge|school|[ée]cole|institute?|c[ée]gep|academy|acad[ée]mie|cent(?:er|re))\b", re.I
)
# "USD 1500" says how much, and "LOT 1500" which one. Short words like LAW and BIO are left out, because they are courses too.
_NO_LETTERS = set(
    "CAD USD EUR GBP CHF TEL FAX EXT POSTE BP CP PO KM KG KW ML MW PM AM NET MAX MIN QTY QTE LOT PAGE ROOM UNIT ITEM FORM LINE CODE PLAN NOTE YEAR WEEK STEP TAX TVA TPS TVQ GST HST QST VAT APT BOX RUE LIGNE LOCAL AVEC POUR SUR DANS PAR"
    " KPI BLDG FLR STE HRS HR AT TO IN ON BY OF OR NB REV MOQ SQM SQFT EBIT WITH FROM THE AND FOR OVER UNDER PAID SOLD DATE JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC JANV AVR MAI JUIN JUIL SOX ISO IFRS IAS".split()
)
_ACTS = re.compile(
    r"[ \u00a0](?:(?:has |have |will |shall |a |ont |nous a )?(?:sign|agree|sent|suppl|bill|invoic|deliver|paid|pays|owe|suppl|fourni|factur|livr|pay|envoy|embauch|hire)|shall|will|s['’]engage|doit)", re.I
)
_WITH = re.compile(r"\b(?:from|by|with|between|par|avec|entre)[ \u00a0]$", re.I)
_LINKS = set("of the and in on for to at an de des du la le les et en à au aux un une dans sur pour par avec of".split())
_A_FIRM_IS = re.compile(
    r"(?<!\w)(?:compan(?:y|ies)|firms?|suppliers?|vendors?|contractors?|subcontractors?|customers?|clients?|landlord|tenant|employer|bank|group|inc"
    r"|soci[ée]t[ée]s?|entreprises?|compagnies?|firmes?|fournisseurs?|sous-traitants?|clientes?|locateur|locataire|employeur|banque|groupe|chez)(?:[ \u00a0](?:is|was|est))?[ \u00a0]?:?[ \u00a0]?$", re.I
)


def called(text: str, details: bool) -> set[tuple[str, str]]:
    """The letters and digits of what this text calls a course. "cours DRT 1234, VISA 4242" can go on with something else, so where
    details are kept, a list only counts as long as the letters are the same."""
    out = set()
    for m in _CALLED.finditer(text):
        if not _NO_COURSE.search(text, max(0, m.start() - 12), m.start()):
            codes = list(CODE.finditer(m["french"] or m["english"] or m["inside"]))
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
    return {word for text in texts for word in re.findall(r"(?<![^\W\d_])[A-Z]{2,8}(?![^\W\d_])", with_number.sub(" ", SHAPE.sub(" ", text)))}


def firms(texts: Iterable[str]) -> set[str]:
    """Those that the document shows to be a company: "NKRT360 Inc.", NKRT360 (the "Halo") and "our supplier NKRT360"."""
    return {
        _plain(m.group()) for text in texts for m in SHAPE.finditer(text)
        if _DEFINED.match(text, m.end()) or _AS_A_FIRM.match(text, m.end()) or _A_FIRM_IS.search(text, max(0, m.start() - 24), m.start())
    }


def words_of_names(kind: str, value: str) -> set[str]:
    """In small letters, the words that stand for somebody: Acme of "Acme Inc.", and both words of Sarah Miller.

    Not the history of "Department of History" or the bio of "Bio Lab Inc.", and nothing in capitals: these can be the letters of a course.
    """
    if kind == "PERSON":
        words = re.findall(r"[^\W\d_]{3,}", value)
    else:
        core = company_core(value)
        words = core.split()[:1]
        if words and names.ordinary(words[0]) and (" " in core or core == value.strip()):
            words = []
    return {word.casefold() for word in words if not word.isupper()}


def families(texts: Iterable[str]) -> set[str]:
    """Letters that come with a number that is no year. Beside HIST 3001, HIST 2020 is a course too."""
    return {m["letters"] for text in texts for m in SHAPE.finditer(text) if m["letters"] and not is_year(m)}


def about_teaching(text: str) -> bool:
    return bool(_TEACHING.search(text))


def is_year(code: re.Match) -> bool:
    return bool(code["gap"] and _YEAR.fullmatch(code.string, code.end("gap"), code.end()))


def _plain(code: str) -> str:
    return re.sub(r"[ \u00a0-]", "", code)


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
    if not kept or len(kept.group()) == 1 or all(word.islower() or word.casefold() in _ABOUT for word in re.findall(r"[^\W\d_]+", kept.group())):
        return []
    return [replace(span, start=start + kept.start(), end=start + kept.end(), value=kept.group())]


def corrected(
    text: str, spans: list[Span], courses: set[tuple[str, str]], can_be_names: set[str], companies: set[str], like_courses: set[str], proper: set[str], teaching: bool, details: bool, header: str = ""
) -> tuple[list[Span], set[str], set[str]]:
    """The findings, the values among them that are courses, and the letters that a model took for a name on their own.

    Most courses that a model called a name stay names here, and only get another label. So a short form, another file or
    a macro still finds them, in case they were names after all.
    """
    called = [m for m in CODE.finditer(text) if (m["letters"], m["digits"]) in courses and m["letters"] not in can_be_names]
    if called:
        spans = _as_courses(text, spans, called, details)
    taken = {m.start() for m in called}
    others = [m for m in SHAPE.finditer(text) if m.start() not in taken and _plain(m.group()) not in companies]
    spans, values, letters = _as_references(text, spans, others, like_courses, can_be_names, proper, teaching)
    here = about_teaching(text)  # a title needs it in the same text, because any contract can mention students somewhere
    titles_here = [s for s in spans if _is_a_title(text, s, header, here)]
    people = [s for s in spans if s.kind == "PERSON" and s not in titles_here]
    values |= {s.value for s in titles_here if not any(p.start < s.end and s.start < p.end for p in people)}
    return spans, values, letters


def _is_a_title(text: str, span: Span, header: str, teaching: bool) -> bool:
    """Whether a model took the name of a course for something else. Everyday words only: "Introduction to Shakespeare" has a real name in it."""
    if (span.kind, span.priority) not in _GUESSES and span.kind != "JOB_TITLE" or _FORM.search(span.value) or _FIRM_WORDS.search(span.value) or _AS_A_FIRM.match(text, span.end):
        return False
    words = re.findall(r"[^\W\d_]+(?:['’-][^\W\d_]+)*", _LEVEL.sub("", span.value))
    if not words or not all(names.ordinary(word, unsure=False) for word in words):
        return False
    if span.kind == "PERSON" and not any(word.islower() and word not in _LINKS for word in words):
        return False  # "Sarah Miller" is made of everyday words too
    before, after = text[max(0, span.start - 80) : span.start], text[span.end : span.end + 30]
    if _DEFINED.match(after) or _A_FIRM_IS.search(before) or _WITH.search(before) or _ACTS.match(after):
        return False  # "Green Leaf ("Leaf")", "our supplier Green Leaf", "Green Leaf signed"
    beside = any(m.end() == len(before) for m in re.finditer(rf"{SHAPE.pattern}\)?[ \u00a0]?[-–—:|,]?[ \u00a0]?[\"“«]?[ \u00a0]?", before)) or re.match(rf"[ \u00a0]?[-–—|,]?[ \u00a0]?\(?{SHAPE.pattern}", after)
    if span.kind == "JOB_TITLE":
        # "dean" and "Professor" are jobs. "Nursing Leadership" is none, and no rule calls it one.
        return " " in span.value and span.value[0].isupper() and not titles.titles(span.value) and span.priority == gliner.ASKED["job title"][1] and bool(beside or teaching or _TITLE_STARTS.search(before + span.value))
    if beside or span.kind == "PLACE":
        return bool(beside)
    return bool(teaching or _TITLE_STARTS.search(before + span.value) or _TAUGHT.search(before) or _LEVEL.search(span.value) or header and _TEACHING.search(header))


def _as_references(text: str, spans: list[Span], codes: list[re.Match], like_courses: set[str], can_be_names: set[str], proper: set[str], teaching: bool) -> tuple[list[Span], set[str], set[str]]:
    """Whatever looks like a course and was found, in whole or in part, goes as a whole. Nothing that was hidden shows."""
    out, values, alone_too = list(spans), set(), set()
    rest = SHAPE.sub(" ", text) if codes else ""
    in_capitals = rest.isupper() and len(re.findall(r"[^\W\d_]{3,}", rest)) > 1
    for m in codes:
        start, end = m.span()
        letters = m["letters"] or ""
        for s in spans:
            if (s.kind, s.priority) == ("REFERENCE", 30) and s.start <= start and s.end >= end:
                start, end = s.start, s.end  # BIO1153_notes in "BIO1153_notes.pdf"
        touching = [s for s in out if s.start < end and start < s.end]
        guesses = [s for s in touching if (s.kind, s.priority) in _GUESSES or s.kind == "JOB_TITLE"]
        inside = [s for s in guesses if start <= s.start and s.end <= end]
        wider = [s for s in guesses if s not in inside and _is_apart(text, s, m, teaching)]
        number = [s for s in touching if s.kind in {"NUMBER", "REFERENCE"} and s.start >= start and s.end <= end]
        if m["short"] and not guesses:
            continue
        if letters.casefold() in proper and not any(s.start <= start and s.end >= end for s in guesses):
            continue  # the ACME of "Acme Inc.", and a number
        if is_year(m):
            whole = any(s.start <= start and s.end >= end for s in guesses)  # of "NKRT 2024" the models give NKRT alone
            if m["letters"] not in like_courses and not whole and not (teaching and guesses):
                continue  # NKRT 2024
            number += [s for s in touching if s.kind == "DATE" and s.start >= start and s.end <= end]
        elif m["gap"]:
            number += [s for s in touching if s.kind == "DATE" and s.start == m.end("gap") and s.end == end]  # 2090 is no year yet
        # Beside the word "budget", any number is an amount.
        number += [s for s in touching if s.kind == "AMOUNT" and s.priority == 40 and letters not in _NO_LETTERS and s.end == end and s.start >= start]
        if any(s not in inside and s not in wider and s not in number for s in touching):
            continue  # a price, a date, an address, or a longer name like "NKRT360 Capital"
        if not (inside or wider):
            a_word = letters in _NO_LETTERS or letters.casefold() in cells.ORDINARY or (len(letters) > 4 or in_capitals) and names.ordinary(letters) and not teaching
            if not number or a_word or letters in can_be_names or any(s.kind == "AMOUNT" for s in number):
                continue  # "TOTAL 1500" and "COGS 3000" are a word and a number
        out = [s for s in out if s not in inside and s not in wider] + [piece for s in wider for piece in _around(text, s, [m])]
        a_name = any(s.kind in NAME_KINDS for s in inside + wider)
        out.append(Span(start, end, "COMPANY" if a_name else "REFERENCE", 71, text[start:end]))
        values.add(text[start:end])
        alone_too |= {s.value for s in inside if s.kind in NAME_KINDS and s.end <= m.end("letters")} if letters else set()
    return out, values, alone_too


def _is_apart(text: str, span: Span, code: re.Match, teaching: bool) -> bool:
    """Whether the number only stands beside the rest: "MAT1400 - Calcul", or a person or a place next to it."""
    if span.kind not in {"COMPANY", "NAME"}:
        return True
    if _FORM.search(span.value) or _FIRM_WORDS.search(span.value):
        return False
    if " " not in span.value or not re.search(r"[^\W\d_]{3}", SHAPE.sub(" ", span.value)):
        return True  # "INF1563_plan.pdf", "MAT 1400 A" and "DRT 1234, MAT 1400"
    return teaching or bool(re.match(r"[ \u00a0]?[-–—:|,(]", text[code.end() : span.end]) or re.search(r"[-–—:|,()][ \u00a0]?$", text[span.start : code.start()]))


def _as_courses(text: str, spans: list[Span], wrong: list[re.Match], details: bool) -> list[Span]:
    """The same for numbers that the document calls a course. These stay where details are kept."""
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
