from __future__ import annotations

import re
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Iterator
from dataclasses import replace
from itertools import islice

from ..errors import AnonymizitError
from ..labels import CHANCE_KINDS, NAME_KINDS, Known, Labels, company_core, plain
from ..settings import Settings
from ..spelling import Search, View, squashed, tidied
from . import cells, courses, gliner, keep, names, patterns, titles
from .base import Block, Span, merge

# (the "Client") names a role, ("BFI") names a company.
_DEFINED = re.compile(r"\s*\(\s*(?:the |la |le |l['’])?[\"“”«']\s*(?P<v>[^\"“”»']{2,40}?)\s*[\"“”»']\s*\)")
_CAPITALS = re.compile(r"(?<![\w])[A-ZÀ-ÖØ-Þ][\w'’&.-]*\w(?:[ \u00a0](?:(?:de|du|des|la|le|of|and|et|&)[ \u00a0])?[A-ZÀ-ÖØ-Þ][\w'’&.-]*\w)*")
_COMMON_WORDS = {
    "will", "may", "mark", "grace", "rose", "hope", "bill", "frank", "grant", "art", "page", "price", "young", "long", "short", "black", "white", "brown", "green",
    "bell", "best", "case", "cook", "field", "ford", "hall", "hill", "king", "lane", "law", "north", "west", "power", "sharp", "stone", "wood", "blanc", "petit", "grand", "roy", "marin",
}

_TITLES = {"dre", "mrs", "miss", "mme", "mlle", "prof", "maitre", "sir", "docteur", "docteure", "madame", "monsieur", "professor", "doctor"}

_PERIOD = re.compile(
    rf"(?:{patterns.MONTHS})\.?(?:[ ,\u00a0'’-]*(?:19|20)?\d\d)?|(?:(?:[QTHS][1-4]|FY|EF|fiscal(?: year)?|exercice)[ \u00a0'’-]?)?(?:19|20)?\d\d(?:[ /–-]{{1,3}}(?:(?:19|20)?\d\d|[QTHS][1-4]))?"
    r"|[QTHS][1-4]|(?:spring|summer|fall|autumn|winter|printemps|été|automne|hiver)(?: (?:19|20)\d\d)?",
    re.I,
)

_NO_CURRENCY = str.maketrans("$€£", "   ")


def all_ordinary(value: str) -> bool:
    """Without a dictionary a word counts as a name: replacing one too many is better than leaving one."""
    return all(word.casefold() in cells.ORDINARY or names.ordinary(word, unsure=False) for word in re.findall(r"[^\W\d_]+(?:['’-][^\W\d_]+)*", value))


class _Values:
    """Some of the values that got a label, to look for in a text. A new one is added to them, because there can be thousands."""

    def __init__(self, wanted: Callable[[Known], bool]) -> None:
        self._wanted = wanted
        self._start({})

    def _start(self, originals: dict[str, Known]) -> None:
        self._originals, self._read = originals, 0
        self._search = Search()
        self._known: dict[str, Known] = {}

    def find(self, text: str, labels: Labels) -> Iterator[tuple[int, int, Known]]:
        if labels.originals is not self._originals:
            self._start(labels.originals)  # another list, also when it is an earlier one that was put back
        if self._read < len(labels.originals):
            # The longest value comes first, so that a full name wins over the surname in it.
            new = sorted(filter(self._wanted, islice(labels.originals.values(), self._read, None)), key=lambda known: -len(known.value))
            careful = [known.exact_case or known.kind == "PLACE" for known in new]
            self._search.add([k.value for k, c in zip(new, careful) if not c], [k.value for k, c in zip(new, careful) if c])
            for known in new:
                self._known.setdefault(squashed(known.value), known)
            self._read = len(labels.originals)
        for start, end, key in self._search.find(text):
            if key in self._known:
                yield start, end, self._known[key]


class Finder:
    """Reads the whole document first, then says what to replace in each piece of it.

    Reading first matters: a name spotted on page 9 is then also replaced on page 1.
    """

    def __init__(self, settings: Settings, labels: Labels | None = None) -> None:
        self.settings = settings
        self.labels = labels or Labels()
        self._cache: dict[Block, list[Span]] = {}
        self._short: set[str] = set()  # listed names of two letters, like TD
        self._names = _Values(self._is_name)  # to replace everywhere
        self._gone = _Values(self._has_to_go)  # no result may hold these
        # Possible names left in, for the private review folder only.
        self.candidates: Counter = Counter()
        self.pictures: dict[str, tuple[str, bool]] = {}  # covered ones by their code: why, and whether the review folder shows it
        self.spots: list[tuple[str, str]] = []  # what looked a little like a face: the picture in the review folder, and the place
        # Words the document writes in small letters somewhere.
        self._everyday: set[str] = set()
        self._courses: set[tuple[str, str]] = set()  # numbers that were called a course, like DRT and 1234
        self._firms: set[str] = set()  # numbers that look like a course and are a company here
        self._families: set[str] = set()  # letters of numbers that look like a course
        self._teaching = False  # whether a text was about courses
        self._course_letters: set[str] = set()  # those that a model took for a name in front of a number, and that are no name so far
        self._proper: set[str] = set()  # words of names, like the acme of "Acme Inc.", so ACME 2500 is Acme and a number
        self._letters: set[str] = set()  # capitals that stood alone, so that they can be a name
        self.uses_models = self._want_models()
        self.uses_gliner = settings.find_names is not False and gliner.available()
        self._answers: dict[str, list[Span]] = {}  # what GLiNER found in each text
        # Exact values that stay. Not a part of something longer: "Phase 2" is not in "Phase 2.5", nor "demo.ca" in an address.
        values = "|".join(r"\s+".join(map(re.escape, value.split())) for value in sorted(settings.keep_values, key=len, reverse=True))
        self._stays = re.compile(rf"(?<!\w)(?<!\w[-./\\,@])(?<!\d:)(?<![^\WldcjmnstuLDCJMNSTU]['’])(?:{values})(?!\w|[-./\\,@:]\w)") if values else None
        self._kept: dict[Block, list[Span]] = {}
        self.stayed: set[tuple[str, str]] = set()  # which setting, and what it left. The report only says how many
        self._shown: tuple[int, str, str] = (0, "", "")  # the same as one text, for shown_anyway
        self._personal: set[str] = set()  # numbers that belong to somebody, wherever they stand
        self._explained: set[str] = set()  # codes that were called a contract, an invoice or the like
        self._add_known()

    def start_file(self) -> None:
        """What stayed is counted for each file."""
        self.stayed, self._shown = set(), (0, "", "")

    def _want_models(self) -> bool:
        want = self.settings.find_names
        if want == "auto":
            return names.available()
        if want and not names.available():
            raise AnonymizitError("find_names needs: pip install 'anonymizit[names]' and a language model, see README")
        return bool(want)

    def _add_known(self) -> None:
        for line in self.settings.known_names:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            kind = "COMPANY"
            m = re.match(r"(company|person|product|place|address)\s*:\s*", line, re.I)
            if m:
                kind, line = m.group(1).upper(), line[m.end() :]
            first, *others = [v.strip() for v in line.split("|") if v.strip()] or [""]
            if not first:
                continue
            label = self.labels.label(kind, first)
            for value in [first, *others]:
                if self.keeps(value):
                    raise AnonymizitError("a name cannot be on the list of names that go and among the values that stay")
                self._letters |= courses.alone([value])
                self._alias(kind, label, value, listed=True)

    def _alias(self, kind: str, label: str, value: str, listed: bool = False) -> None:
        """Register a value and the shorter ways people write it."""
        self._proper |= courses.words_of_names(kind, value)
        shorts = [value]
        if kind == "COMPANY":
            core = company_core(value)
            if len(core) >= 3:
                shorts.append(core)
        if kind == "PERSON":
            words = [w for w in re.split(r"\s+", value) if len(w.strip(".")) >= 3 and plain(w) not in _TITLES]
            if len(words) >= 2:
                shorts += [words[0], words[-1]]
        for short in shorts:
            single = " " not in short
            if single and not listed and short.casefold() in _COMMON_WORDS:
                continue
            if listed and len(short) == 2:
                self._short.add(short)
            self.labels.alias(kind, label, short, exact_case=single and (len(short) < 4 or not listed))

    def teach(self, kind: str, value: str) -> None:
        """A name that is known from where it stands, like a list of customers in a workbook."""
        self._alias(kind, self.labels.label(kind, value, exact_case=" " not in value), value)

    # --- reading ---------------------------------------------------------------------------

    def _detect(self, block: Block, view: View, lang: str) -> tuple[list[Span], list[Span]]:
        """What goes, and the details that stay."""
        text = view.text
        spans = patterns.always(text)
        spans += names.named(text) + names.cities(text)
        details, stay = keep.divide(text, block.context, patterns.details(text, block.context), self.settings.keep)
        spans += details
        roles = titles.titles(text)
        if self.settings.hides("job-titles"):
            spans += roles
        else:
            stay += [replace(s, detail="job-titles") for s in merge(roles)]
        if block.cell:
            spans += cells.named(text)
        if self.uses_models:
            found = names.names(text, lang, self._everyday) + names.unknown(text, self._everyday)
            spans += [s for s in found if not (block.cell and all_ordinary(s.value))]
        if self._for_gliner(block):
            spans += gliner.apart(self._answers.get(text, []), spans)
        if self.settings.hides("job-titles"):
            spans += titles.titles_near(text, [s for s in spans if s.kind == "PERSON"])
        if block.cell:
            # The dates in the other cells stay, because formulas count with them. So "March 2024" above a column tells nothing new.
            spans = [s for s in spans if not (s.kind == "DATE" and _PERIOD.fullmatch(s.value))]
        return spans, stay

    # --- values that stay --------------------------------------------------------------------

    def keeps(self, value: str) -> bool:
        """Whether somebody chose this very value to stay."""
        return bool(self._stays and self._stays.fullmatch(" ".join(value.split())))

    def where_kept(self, text: str) -> list[tuple[int, int]]:
        """The places of the values that somebody chose to keep."""
        return [m.span() for m in self._stays.finditer(text)] if self._stays else []

    def where_details_stay(self, text: str) -> list[tuple[int, int]]:
        """The places of the amounts, dates and so on that stay because their kind was chosen."""
        return [(span.start, span.end) for span in self._details_kept(text)]

    def _without_kept(self, text: str, spans: list[Span]) -> list[Span]:
        """A finding inside a value that stays is none. One that reaches out of it, like "Marie Roy" for "Marie", goes as a whole."""
        places = self.where_kept(text) if spans else []
        out = []
        for span in spans:
            inside = [(start, end) for start, end in places if start < span.end and span.start < end]
            if any(start <= span.start and span.end <= end for start, end in inside):
                continue
            if span.kind != "JOB_TITLE" or not inside:
                out.append(span)
                continue
            # "director at Quill Demo" is one answer, but the company in it can stay. What is around it still goes.
            edges = [span.start, *(at for place in inside for at in place), span.end]
            for start, end in zip(edges[::2], edges[1::2]):  # a slice that ends before it starts is empty
                if word := re.search(r"\w(?:.*\w)?", text[start:end], re.S):
                    out.append(replace(span, start=start + word.start(), end=start + word.end(), value=word.group()))
        return out

    def _details_kept(self, text: str, context: str = "") -> list[Span]:
        return keep.divide(text, context, patterns.details(text, context), self.settings.keep)[1] if self.settings.keep else []

    def contact_left(self, text: str) -> list[str]:
        """What still plainly looks like a way to reach somebody, apart from what stays."""
        return patterns.contact_left(self._stays.sub("\ufffc", text) if self._stays else text)

    def read_labels(self, lines: list[str]) -> None:
        """A label like "Badge number:" says whose number stands in the next line."""
        if self.settings.keep and self.settings.hide_details:
            self._personal |= {plain(value) for value in keep.under_labels(lines)}

    def learn(self, blocks: Iterable[Block]) -> None:
        blocks = list(blocks)
        if len(blocks) > 1:
            self.read_labels([b.text for b in blocks if not b.context])
        blocks = [b for b in dict.fromkeys(blocks) if b.text.strip()]
        overall = names.language("\n".join(b.text for b in blocks))
        views = {block: tidied(block.text) for block in blocks}
        for block in blocks:
            self._courses |= courses.called(views[block].text, self.settings.hides("courses"))
            self._everyday.update(re.findall(r"(?<![\w@./-])[a-zà-öø-ÿ][\w'’-]+(?![\w@/])", block.text))
        if self.uses_gliner:
            # All at once, because the model is much faster with several texts together.
            unread = dict.fromkeys(views[b].text for b in blocks if b not in self._cache and self._for_gliner(b))
            self._answers.update(gliner.read([text for text in unread if text not in self._answers], self.settings.hides("job-titles")))
        self._letters |= courses.alone(view.text for view in views.values())
        self._firms |= courses.firms(view.text for view in views.values())
        self._families |= courses.families(view.text for view in views.values())
        self._teaching = self._teaching or any(courses.about_teaching(view.text) for view in views.values())
        new, alone = [], set()
        found = {block: self._detect(block, views[block], names.language(block.text, overall)) for block in blocks if block not in self._cache}
        for spans, _ in found.values():
            self._proper |= {word for s in spans if s.kind in NAME_KINDS for word in courses.words_of_names(s.kind, s.value)}
        for block, (spans, stay) in found.items():
            view = views[block]
            # This waits until the whole document is read, because the letters of a course can stand alone somewhere, as a name.
            spans, named, letters = courses.corrected(view.text, spans, self._courses, self._letters, self._firms, self._families, self._proper, self._teaching, self.settings.hides("courses"), block.context)
            for value in named:
                self.labels.show_as_reference(value)
            alone |= letters
            self._cache[block], stay = ([replace(s, start=start, end=end) for s in some for start, end in [view.original(s.start, s.end)]] for some in (spans, stay))
            new.append(block)
            self._personal |= {plain(s.value) for s in self._cache[block] if s.detail == keep.PERSONAL and sum(c.isdigit() for c in s.value) >= 4}
            self._explained |= {plain(s.value) for s in stay if s.detail == "references"}
            if not self.settings.hides("courses"):
                stay = stay + [Span(*view.original(*m.span()), "REFERENCE", 71, m.group(), detail="courses") for m in courses.CODE.finditer(view.text) if (m["letters"], m["digits"]) in self._courses]
            self._kept[block] = stay + ([Span(start, end, "", 0, block.text[start:end], detail="values") for start, end in self.where_kept(block.text)])
        for block in new if self.settings.keep and self.settings.hide_details else []:
            self._compare(block)
        votes: dict[str, Counter] = defaultdict(Counter)
        for block in blocks:
            for span, _ in self._to_learn(block):
                if span.kind in NAME_KINDS:
                    votes[plain(company_core(span.value))][span.kind] += 3 if span.priority > 60 else 1
        self._course_letters |= alone
        for letters in sorted(alone):  # NKRT in "NKRT 1000" can stand alone, in another file too
            self._alias("COMPANY", self.labels.label("COMPANY", letters, exact_case=True), letters)
        for block in blocks:
            for span, whole in self._to_learn(block):
                if span.kind in {"JOB_TITLE", "REFERENCE"}:
                    # Known from the start, so that a mention on page 1 is found from its reading on page 9.
                    self.labels.label(span.kind, span.value)
                if span.kind not in NAME_KINDS:
                    continue
                kind = votes[plain(company_core(whole))].most_common(1)[0][0]
                label = self.labels.label(kind, whole, exact_case=" " not in whole)
                self._alias(kind, label, span.value)
                if kind == "COMPANY":
                    defined = _DEFINED.match(block.text, span.end)
                    if defined and not self._role_word(defined.group("v")):
                        self._alias("COMPANY", label, defined.group("v"))

    def _compare(self, block: Block) -> None:
        """Every mention of a number is treated like the one that says what it is.

        "The guard saw 48213" goes when "Badge 48213" stands on another page, and C-2024-311 stays with "Contract C-2024-311".
        """
        theirs = [s for s in self._kept[block] if s.detail != "values" and plain(s.value) in self._personal]
        same = [s for s in self._cache[block] if s.detail == keep.UNCLEAR and plain(s.value) in self._explained - self._personal]
        inside = [s for s in self._cache[block] if s.detail and any(one.start <= s.start and s.end <= one.end for one in same)]
        self._cache[block] = [s for s in self._cache[block] if s not in inside] + theirs
        self._kept[block] = [s for s in self._kept[block] if s not in theirs] + [replace(s, detail="references") for s in same]

    @staticmethod
    def _for_gliner(block: Block) -> bool:
        """A sentence, also in a workbook. One or two words there say too little: "Overtime" would be a job title."""
        return not (block.cell or block.aside) or len(block.text.split()) >= 5

    def _to_learn(self, block: Block) -> list[tuple[Span, str]]:
        """The findings, and the names inside a wider answer of GLiNER, because they can stand alone elsewhere.

        "directeur de La Bonne Table" holds a company, and "Petrichor Foods in Kapuskasing" holds two names. With each
        comes the name that its label stands for: "Sherbrooke" gets the one of "City of Sherbrooke".
        """
        every = self._cache[block]
        found = merge(every)
        out = [(s, s.value) for s in found]
        if not any(s.priority in gliner.ALL for s in every):
            return out
        alone = merge([s for s in every if s.priority not in gliner.ALL]) + [s for s in every if s.priority in gliner.NAMES]
        for f in found:
            inside = list(dict.fromkeys(s for s in alone if s.kind in NAME_KINDS and f.start <= s.start and s.end <= f.end and s.value != f.value))
            one = len(merge(inside)) == 1 and all(s.kind == f.kind for s in inside)
            out += [(s, f.value if one else s.value) for s in inside]
        return out

    @staticmethod
    def _role_word(value: str) -> bool:
        return all(w in names._NOT_NAMES or w in {"the", "le", "la", "les"} for w in plain(value).split())

    def _is_name(self, known: Known) -> bool:
        return known.kind not in CHANCE_KINDS and (len(known.value) >= 3 or known.value in self._short)

    def _has_to_go(self, known: Known) -> bool:
        # A bare "2024" was an amount in its own column. Elsewhere it is just a number.
        return known.kind != "NUMBER" and (len(known.value) >= 3 or known.value in self._short) and not re.fullmatch(r"\d{3,4}", known.value)

    def _known(self, text: str) -> list[Span]:
        return self._without_kept(text, [Span(start, end, known.kind, 80, text[start:end], known.label) for start, end, known in self._names.find(text, self.labels)])

    # --- answering ---------------------------------------------------------------------------

    def spans(self, text: str, context: str = "", cell: bool = False, aside: bool = False, but: frozenset[str] = frozenset(), numbers_go: bool = False) -> list[Span]:
        """Everything to replace in this text, in order, each with its label.

        but: kinds that stay here for another reason. numbers_go: also those that somebody keeps in sentences.
        """
        if not text.strip():
            return []
        block = Block(text, context, cell, aside)
        if block not in self._cache:
            self.learn([block])
        found = self._cache[block] + ([s for s in self._kept[block] if s.detail in {"amounts", "numbers", "counts"}] if numbers_go else [])
        out = []
        found = [s for s in self._without_kept(text, found) if s.kind not in but]
        for span in merge(found + self._beside_courses(text, found, [s for s in self._kept[block] if s.detail == "courses"], self._known(text))):
            label = span.label or self.labels.label(span.kind, span.value)
            covered = text[span.start : span.end]
            for value in dict.fromkeys([covered, span.value]):
                # One word counts as it is written: "Peakwise" and "PEAKWISE" are the company, "peakwise" can be a word.
                self.labels.remember(span.kind, label, value, exact_case=span.kind in NAME_KINDS and " " not in value)
            out.append(Span(span.start, span.end, span.kind, span.priority, span.value, label))
        self.stayed |= {(s.detail, plain(s.value)) for s in self._kept[block] if not any(o.start < s.end and s.start < o.end for o in out)}
        return out

    def _beside_courses(self, text: str, found: list[Span], kept: list[Span], known: list[Span]) -> list[Span]:
        """The DRT of a program can be a name, and DRT 1234 is still one of its courses."""
        numbers = [m for m in courses.SHAPE.finditer(text) if m["letters"]] if known else []
        out = []
        for k in known:
            m = next((m for m in numbers if m.start() == k.start and m.end("letters") <= k.end < m.end()), None)
            if m and any(s.start <= m.start() and s.end >= m.end() for s in found):
                continue
            letters = m["letters"] if m else ""
            if letters not in self._course_letters or letters in self._letters or letters.casefold() in self._proper or m["short"] or courses.is_year(m):
                out.append(k)
            elif not any(s.start <= m.start() and s.end >= m.end() for s in kept):
                self.labels.show_as_reference(m.group())
                out.append(replace(k, end=m.end(), value=m.group(), label=self.labels.label("COMPANY", m.group())))
        return out

    def numbers_left(self, text: str, context: str = "", cell: bool = False, found: list[Span] | None = None) -> int:
        """found: what was replaced in this text, when that is known. Reading it again can find a name nobody replaced."""
        stay = self._details_kept(text, context) + [Span(*place, "", 0, "") for place in self.where_kept(text)]
        return patterns.numbers_left(text, [*(self.spans(text, context, cell) if found is None else found), *stay])

    def replacement(self, span: Span) -> str:
        if self.settings.text == "remove":
            return ""
        if self.settings.text == "box":
            return "█" * max(3, min(12, span.end - span.start))
        return span.label or span.kind

    def clean(self, text: str, context: str = "") -> str:
        """The text with every finding replaced. For places with no formatting to keep."""
        for span in reversed(self.spans(text, context)):
            text = text[: span.start] + self.replacement(span) + text[span.end :]
        return text

    def known(self, text: str) -> list[Span]:
        """Where values stand that were listed or found before."""
        return merge(self._known(text)) if len(text) > 1 else []

    def sweep(self, text: str) -> str:
        """Replace known names only. For names of styles, bookmarks and other places nobody reads."""
        for span in reversed(self.known(text)):
            text = text[: span.start] + self.replacement(span) + text[span.end :]
        return text

    def maybe_names(self, text: str, context: str = "", cell: bool = False, found: list[Span] | None = None) -> list[str]:
        """Capitalized words that stay in the text and could be a name nobody recognized."""
        rest = text
        for s in self.spans(text, context, cell) if found is None else found:
            rest = rest[: s.start] + "\0" * (s.end - s.start) + rest[s.end :]
        out = []
        if self._stays:
            rest = self._stays.sub(lambda m: "\0" * len(m.group()), rest)
        for m in _CAPITALS.finditer(rest):
            words = [w for w in m.group().split() if w.strip(".").casefold() not in names._NOT_NAMES and w.casefold() not in names._COUNTRIES]
            before = text[: m.start()].rstrip()
            opens = not before or before[-1] in ".!?:•\n\t"
            if len(words) >= (2 if opens else 1) and not (len(words) == 1 and len(words[0]) < 4):
                out.append(m.group())
                self.candidates[m.group()] += 1
        return out

    # --- checking ----------------------------------------------------------------------------

    def leaks(self, text: str) -> list[str]:
        """Labels whose original value can still be read in this text."""
        if not text.strip():
            return []
        found = [Span(start, end, known.kind, 0, "", known.label) for start, end, known in self._gone.find(text, self.labels)]
        return sorted({span.label for span in self._without_kept(text, found) if not self.shown_anyway(span.kind, text[span.start : span.end])})

    def shown_anyway(self, kind: str, value: str) -> bool:
        """Whether this is a part of something that stays, and so tells nothing new.

        "March 2024" was replaced in one place, and "4 March 2024" stays in another. A PDF can also cut a kept name in two.
        """
        def spaced(text: str) -> str:
            return f" {' '.join(text.translate(_NO_CURRENCY).split())} "

        if self._shown[0] != len(self.stayed):  # it only grows while a file is read
            chosen, others = ("\n".join(spaced(whole) for which, whole in self.stayed if (which == "values") is wanted) for wanted in (True, False))
            self._shown = len(self.stayed), chosen, others
        return spaced(plain(value)) in self._shown[1] or (kind in CHANCE_KINDS and spaced(plain(value)) in self._shown[2])
