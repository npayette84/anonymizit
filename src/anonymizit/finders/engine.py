from __future__ import annotations

import re
from collections import Counter, defaultdict
from collections.abc import Iterable

from ..errors import AnonymizitError
from ..labels import DETAIL_KINDS, NAME_KINDS, Labels, company_core, plain, value_pattern
from ..settings import Settings
from . import names, patterns, titles
from .base import Block, Span, merge

# (the "Client") names a role, ("BFI") names a company.
_DEFINED = re.compile(r"\s*\(\s*(?:the |la |le |l['’])?[\"“”«']\s*(?P<v>[^\"“”»']{2,40}?)\s*[\"“”»']\s*\)")
_CAPITALS = re.compile(r"(?<![\w])[A-ZÀ-ÖØ-Þ][\w'’&.-]*\w(?:[ \u00a0](?:(?:de|du|des|la|le|of|and|et|&)[ \u00a0])?[A-ZÀ-ÖØ-Þ][\w'’&.-]*\w)*")
_COMMON_WORDS = {
    "will", "may", "mark", "grace", "rose", "hope", "bill", "frank", "grant", "art", "page", "price", "young", "long", "short", "black", "white", "brown", "green",
    "bell", "best", "case", "cook", "field", "ford", "hall", "hill", "king", "lane", "law", "north", "west", "power", "sharp", "stone", "wood", "blanc", "petit", "grand", "roy", "marin",
}


class Finder:
    """Reads the whole document first, then says what to replace in each piece of it.

    Reading first matters: a name spotted on page 9 is then also replaced on page 1.
    """

    def __init__(self, settings: Settings, labels: Labels | None = None) -> None:
        self.settings = settings
        self.labels = labels or Labels()
        self._cache: dict[Block, list[Span]] = {}
        self._loose: re.Pattern | None = None
        self._exact: re.Pattern | None = None
        self._lookup: dict = {}
        # Possible names left in, for the private review folder only.
        self.candidates: Counter = Counter()
        # Words the document writes in small letters somewhere.
        self._everyday: set[str] = set()
        self.uses_models = self._want_models()
        self._add_known()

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
                self._alias(kind, label, value, listed=True)

    def _alias(self, kind: str, label: str, value: str, listed: bool = False) -> None:
        """Register a value and the shorter ways people write it."""
        shorts = [value]
        if kind == "COMPANY":
            core = company_core(value)
            if len(core) >= 3:
                shorts.append(core)
        if kind == "PERSON":
            words = [w for w in re.split(r"\s+", value) if len(w.strip(".")) >= 3]
            if len(words) >= 2:
                shorts += [words[0], words[-1]]
        for short in shorts:
            single = " " not in short
            if single and not listed and short.casefold() in _COMMON_WORDS:
                continue
            self.labels.alias(kind, label, short, exact_case=single and (len(short) < 4 or not listed))

    # --- reading ---------------------------------------------------------------------------

    def _detect(self, block: Block, lang: str) -> list[Span]:
        text = block.text
        spans = patterns.always(text)
        spans += names.named(text) + names.cities(text)
        if self.settings.hide_details:
            spans += patterns.details(text, block.context)
            spans += titles.titles(text)
        if self.uses_models:
            spans += names.names(text, lang, self._everyday) + names.unknown(text, self._everyday)
        if self.settings.hide_details:
            spans += titles.titles_near(text, [s for s in spans if s.kind == "PERSON"])
        return spans

    def learn(self, blocks: Iterable[Block]) -> None:
        blocks = [b for b in dict.fromkeys(blocks) if b.text.strip()]
        overall = names.language("\n".join(b.text for b in blocks))
        for block in blocks:
            self._everyday.update(re.findall(r"(?<![\w@./-])[a-zà-öø-ÿ][\w'’-]+(?![\w@/])", block.text))
        for block in blocks:
            if block in self._cache:
                continue
            spans = self._detect(block, names.language(block.text, overall))
            self._cache[block] = spans
        votes: dict[str, Counter] = defaultdict(Counter)
        for block in blocks:
            for span in merge(self._cache[block]):
                if span.kind in NAME_KINDS:
                    votes[plain(company_core(span.value))][span.kind] += 3 if span.priority > 60 else 1
        for block in blocks:
            for span in merge(self._cache[block]):
                if span.kind in {"JOB_TITLE", "REFERENCE"}:
                    # Known from the start, so that a mention on page 1 is found from its reading on page 9.
                    self.labels.label(span.kind, span.value)
                if span.kind not in NAME_KINDS:
                    continue
                kind = votes[plain(company_core(span.value))].most_common(1)[0][0]
                label = self.labels.label(kind, span.value, exact_case=" " not in span.value)
                self._alias(kind, label, span.value)
                if kind == "COMPANY":
                    defined = _DEFINED.match(block.text, span.end)
                    if defined and not self._role_word(defined.group("v")):
                        self._alias("COMPANY", label, defined.group("v"))
        self._loose = self._exact = None

    @staticmethod
    def _role_word(value: str) -> bool:
        return all(w in names._NOT_NAMES or w in {"the", "le", "la", "les"} for w in plain(value).split())

    def _patterns(self) -> tuple[re.Pattern | None, re.Pattern | None]:
        if self._loose is None and self._exact is None:
            loose, exact = [], []
            self._lookup = {plain(v): k for v, k in reversed(self.labels.originals.items())}
            for value, known in sorted(self.labels.originals.items(), key=lambda kv: -len(kv[0])):
                # Two deals can share an amount or a date by chance. A title or a contract number is one thing.
                if known.kind in DETAIL_KINDS - {"JOB_TITLE", "REFERENCE"} or len(value) < 3:
                    continue
                if known.exact_case or known.kind == "PLACE":
                    exact += [value_pattern(value), value_pattern(value.upper())]
                else:
                    loose.append(value_pattern(value))
            self._loose = re.compile("|".join(loose), re.I) if loose else None
            self._exact = re.compile("|".join(exact)) if exact else None
        return self._loose, self._exact

    def _known(self, text: str) -> list[Span]:
        out = []
        for pattern in self._patterns():
            if pattern is None:
                continue
            for m in pattern.finditer(text):
                known = self._lookup.get(plain(m.group()))
                if known:
                    out.append(Span(m.start(), m.end(), known.kind, 80, m.group(), known.label))
        return out

    # --- answering ---------------------------------------------------------------------------

    def spans(self, text: str, context: str = "") -> list[Span]:
        """Everything to replace in this text, in order, each with its label."""
        if not text.strip():
            return []
        block = Block(text, context)
        if block not in self._cache:
            self.learn([block])
        out = []
        for span in merge(self._cache[block] + self._known(text)):
            label = span.label or self.labels.label(span.kind, span.value)
            covered = text[span.start : span.end]
            if covered != span.value:
                self.labels.remember(span.kind, label, covered)
            self.labels.remember(span.kind, label, span.value)
            out.append(Span(span.start, span.end, span.kind, span.priority, span.value, label))
        return out

    def numbers_left(self, text: str, context: str = "") -> int:
        return patterns.numbers_left(text, self.spans(text, context))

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

    def sweep(self, text: str) -> str:
        """Replace known names only. For names of styles, bookmarks and other places nobody reads."""
        spans = [s for s in merge(self._known(text))] if len(text) > 2 else []
        for span in reversed(spans):
            text = text[: span.start] + self.replacement(span) + text[span.end :]
        return text

    def maybe_names(self, text: str, context: str = "") -> list[str]:
        """Capitalized words that stay in the text and could be a name nobody recognized."""
        rest = text
        for s in self.spans(text, context):
            rest = rest[: s.start] + "\0" * (s.end - s.start) + rest[s.end :]
        out = []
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
        found = set()
        if not hasattr(self, "_check") or self._check[0] != len(self.labels.originals):
            compiled = []
            for value, known in self.labels.originals.items():
                # A bare "2024" was an amount in its own column. Elsewhere it is just a number.
                if known.kind == "NUMBER" or len(value) < 3 or re.fullmatch(r"\d{3,4}", value):
                    continue
                flags = 0 if known.exact_case or known.kind == "PLACE" else re.I
                compiled.append((re.compile(value_pattern(value), flags), known.label))
            self._check = (len(self.labels.originals), compiled)
        for pattern, label in self._check[1]:
            if pattern.search(text):
                found.add(label)
        return sorted(found)
