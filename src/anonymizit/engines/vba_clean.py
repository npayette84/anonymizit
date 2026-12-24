"""Takes names, passwords, paths and amounts out of macros, and keeps the macros working.

The compiled copies, all comments, the protection and the forms go. Texts and names in the code read afterwards like the cells
they belong to. clean_project does it for a project on its own. A workbook gives its own Outside, which knows the cells.
"""

from __future__ import annotations

import random
import re
from collections import Counter, defaultdict
from collections.abc import Callable, Iterable, Iterator
from decimal import Decimal, InvalidOperation
from itertools import pairwise

from ..errors import AnonymizitError, Unsupported
from ..finders import Block, Finder, courses, names, patterns
from ..finders.keep import identifies
from ..finders.base import merge
from ..finders.engine import all_ordinary
from ..labels import NAME_KINDS
from ..report import Report
from ..settings import Settings
from ..sheets.formula import NotReadable, pieces, quote_sheet, rewrite, unquote_sheet
from ..sheets.words import DAY
from ..spelling import fold, in_words, squashed
from . import vba, vba_code, vba_forms, vba_order, vba_secrets
from . import vba_about as about
from .sheet_text import AMOUNT_AS_TEXT, HEADER_CODES, says_nothing
from .vba_code import Around, Statement, Token
from .vba_words import ENVIRONMENT, FOLDERS, KNOWN_FILES, LANGUAGE, PROGRAMS_INSIDE, is_constant, is_program_word

_LONGEST_LINE = 4_000  # the editor takes 1,023 letters
_LONGEST_WORD = 255
_SHOWN = 12  # lines that the report names for each module before it only counts

_KEEPS_ATTRIBUTE = {
    "vb_base": re.compile("|".join(re.escape(f'"{base}"') for base in sorted({*vba.DOCUMENTS, vba.CLASS_BASE})), re.I),
    "vb_invoke_func": re.compile(r'"[A-Za-z ]\\n14"'),
    "vb_usermemid": re.compile(r"-?\d{1,5}"),
    **{key: re.compile("True|False", re.I) for key in ("vb_globalnamespace", "vb_creatable", "vb_predeclaredid", "vb_exposed", "vb_templatederived", "vb_customizable", "vb_mnemonic")},
}
_PIECES = re.compile(r"[A-Z]+(?=[A-Z][a-z])|[A-Z]?[a-z]+|[A-Z]+|\d+")
_SETTING = re.compile(r"[^;=]*=\s*(?:'[^']*'|\"[^\"]*\")\s*(?=;|$)|[^;]*")  # Password='a;b' is one
_BOOK = re.compile(r"^(?:(?:\[\d+\]|'(?:[^']|'')*'|[^'!\"]*|')!)+")
_COMPARED = {"<", ">", "<=", ">=", "is", "to"}
_ATTRIBUTE = re.compile(r"Attribute\s+(?:(?P<owner>[\w.]+)\.)?(?P<key>VB_\w+)\s*=\s*(?P<value>.*)", re.I)

# --- the world outside the macros ---------------------------------------------------------------------------------------


class Outside:
    """What the macros share with the file around them. Alone, a project shares nothing."""

    def __init__(self, finder: Finder) -> None:
        self.finder = finder

    def name(self, text: str, call: str) -> str | None:
        """The new name of a sheet, a table, a named cell or a shape. None when nothing is called so."""
        return None

    def holds(self, text: str) -> bool:
        """Whether a cell reads like this."""
        return False

    def word(self, text: str) -> str:
        """A text, as the cells write it now."""
        if says_nothing(text):
            return text  # Sheet1
        for span in reversed(self.finder.spans(text, cell=True)):
            text = text[: span.start] + self.finder.replacement(span) + text[span.end :]
        return text

    def formula(self, text: str) -> str | None:
        """A formula or a place, with the new names in it. None when it cannot be read."""

        def change(piece, _) -> str:
            if piece.kind == "string":
                return '"' + self.word(piece.text[1:-1].replace('""', '"')).replace('"', '""') + '"'
            if piece.kind == "sheet":
                old = unquote_sheet(piece.text)
                new = self.name(old, "sheets") or self.word(old)
                return piece.text if new == old else quote_sheet(new)
            if piece.kind in {"name", "table", "function"} and self.finder.leaks(in_words(piece.text) or piece.text):
                found = re.search(r"\w[\w.]*", piece.text)
                return piece.text.replace(found[0], self.finder.labels.label("NAME", found[0], remember=False))
            return piece.text

        try:
            return rewrite(text, change)
        except NotReadable:
            return None

    def number(self, value: Decimal) -> Decimal | None:
        """What a typed number of a cell is now. None when no cell holds it, or when cells with it differ now."""
        return None


class _Names:
    """Looks for known names inside the names that somebody gave to macros and variables, also in "acmebudget"."""

    def __init__(self, finder: Finder) -> None:
        self._at: dict[str, list[str]] = defaultdict(list)
        self._pieces: set[str] = set()  # 3M and TD are in too many words, so they only count between capitals and digits
        for known in finder.labels.originals.values():
            # NKRT360 can have been taken for a course number, which is a reference.
            letters = squashed(known.value) if known.kind in NAME_KINDS or (known.kind == "REFERENCE" and courses.CODE.fullmatch(known.value)) else ""
            if len(letters) >= 4 and not letters.isdigit():
                self._at[letters[:4]].append(letters)
            elif 2 <= len(letters) < 4 and not letters.isdigit():
                self._pieces.add(letters)
            first = squashed(known.value.split()[0]) if letters and " " in known.value.strip() else ""
            if len(first) >= 4 and not first.isdigit() and not all_ordinary(known.value.split()[0]) and not is_program_word(first):
                self._pieces.add(first)  # LOrealTotal, when L'Oreal Demo is on the list
        self._longest = max(map(len, self._pieces), default=0)

    def inside(self, word: str) -> bool:
        letters = squashed(word)
        return self._in_pieces(word) or any(letters.startswith(name, at) for at in range(len(letters) - 3) for name in self._at.get(letters[at : at + 4], ()))

    def at_an_end(self, word: str) -> bool:
        """In front of or behind another word, as in "borealtotal". Shorter names are in too many words: quill is in tranquille."""
        letters = squashed(word)
        return self._in_pieces(word) or any(len(name) >= 6 and (at == 0 or at + len(name) == len(letters)) and letters.startswith(name, at) for at in range(len(letters) - 5) for name in self._at.get(letters[at : at + 4], ()))

    def _in_pieces(self, word: str) -> bool:
        """The 3M of Import3M: whole pieces, cut where capitals and digits begin."""
        pieces = [piece.casefold() for piece in _PIECES.findall(fold(word))] if self._pieces else []
        return any("".join(pieces[i:k]) in self._pieces for i in range(len(pieces)) for k in range(i + 1, min(i + self._longest, len(pieces)) + 1))


class Macros:
    """One project, from the first reading to the new file. The steps are those of a workbook: read all, name all, write all."""

    def __init__(self, data: bytes, finder: Finder, settings: Settings, report: Report, seed: bytes = b"") -> None:
        self.project = vba.read(data)
        self._old_project = self.project.name.casefold()
        self.file = ""  # the name of the workbook they are in, which the code can say too
        if any(len(line) > _LONGEST_LINE for module in self.project.modules for line in module.code.split("\n")):
            raise Unsupported("a line of the macros is longer than Excel allows")
        self.code = {module.name: list(vba_code.read(module.code)) for module in self.project.modules}
        if any(token.kind == "word" and len(token.text) > _LONGEST_WORD for code in self.code.values() for statement in code for token in statement.tokens):
            raise Unsupported("a name in the macros is longer than Excel allows")
        self.finder, self.settings, self.report = finder, settings, report
        self.outside = Outside(finder)
        self.chance = random.Random(seed or data)
        self.forms = {module.name.casefold(): module.name for module in self.project.modules if module.kind == vba.FORM}
        self.new: dict[str, str] = {}  # in small letters: the names that somebody gave, and what they are called now
        self._own, self._words = self._given_names()
        self.procedures = self._procedures()
        self._shadowed = self._where_the_project_is_a_variable()
        self._known_names: _Names | None = None
        self._secrets: dict[str, str] = {}
        self._users: set[str] = set()
        self.declared = self._declared()
        self._counters: set[str] = set()  # of the module that is read
        self._moved: dict[Decimal, Decimal] | None = None  # None while they are only counted
        self._moving: set[Decimal] = set()
        self._fixed: dict[Decimal, Decimal] = {}  # those of a cell
        self._anchors: set[Decimal] = set()  # numbers that stay, and that others are compared beside
        self._turned: set[Decimal] = set()  # those of cells that do not come in the old order any more
        self._at: tuple[str, int] = ("", 0)
        self._holds_place = False  # while the value behind the name of a macro is read, notes belong to the line around it
        self.started: dict[str, str | None] = {}  # what buttons start, and how that reads now. None for a macro that is not here
        self._lines: dict[str, dict[str, set[int]]] = defaultdict(lambda: defaultdict(set))  # what the report says, by module and line
        self._counts: Counter = Counter()
        self._gone: dict[str, str] = {}  # forms and controls that the macros still name
        self._dropped = 0  # references
        self._small = 0  # numbers below 100 that stay
        self._module_name = ""
        self._asks: list[set[str]] = []  # for each Select Case that is open: whether it asks for a password or who is there
        self._maybe: Counter = Counter()

    # --- reading -------------------------------------------------------------------------------------------------------

    def _statements(self) -> Iterator[tuple[vba.Module, Statement]]:
        for module in self.project.modules:
            self._enter(module)
            for statement in self.code[module.name]:
                self._follow(statement)
                yield module, statement

    def _enter(self, module: vba.Module) -> None:
        self._asks = []
        self._module_name = self.new.get(module.name.casefold(), module.name)
        self._counters = _counters(self.code.get(module.name, []))

    def _follow(self, statement: Statement) -> None:
        """Select Case Environ("username") says what the lines below it compare."""
        if statement.first == "select":
            self._asks.append(vba_secrets.asked(statement))
        elif statement.first == "end" and "select" in statement.words and self._asks:
            self._asks.pop()

    def _given_names(self) -> tuple[set[str], dict[str, str]]:
        """All names in the code. Own ones stand somewhere without a dot in front: a dot can lead into another program."""
        own = {module.name.casefold() for module in self.project.modules}
        found = {module.name.casefold(): module.name for module in self.project.modules}
        for code in [*self.code.values(), vba_code.read(self.project.constants.replace(":", "\n"))]:
            for statement in code:
                before = ""
                for token in statement.tokens:
                    if token.kind == "word":
                        found.setdefault(token.small, token.text)
                        if before not in {".", "!"}:
                            own.add(token.small)
                    before = token.text
        found.setdefault(self.project.name.casefold(), self.project.name)
        return own, found

    def _procedures(self) -> dict[str, str]:
        """What a button or another macro can start."""
        out = {}
        for module in self.project.modules:
            for statement in self.code[module.name]:
                shown = [t for t in statement.tokens if t.kind == "word"]
                for i, token in enumerate(shown[:-1]):
                    if token.small in {"sub", "function"} and (not i or shown[i - 1].small in {"public", "private", "static", "friend"}):
                        out.setdefault(shown[i + 1].small, module.name)
                    if token.small not in {"public", "private", "static", "friend"}:
                        break
        return out

    def _declared(self) -> set[str]:
        """Functions of Windows and of other libraries. A number for one of them is a size, a time or a message."""
        out = set()
        for statement in (s for code in self.code.values() for s in code if "declare" in s.words):
            spoken = [t.small for t in statement.tokens if t.kind == "word"]
            out |= {name for kind, name in pairwise(spoken) if kind in {"sub", "function"}}
        return out

    def taken(self) -> set[str]:
        """Names that nothing else in the file may get."""
        return set(self._words) | LANGUAGE

    def blocks(self) -> Iterator[Block]:
        """What the finder reads before it answers. Comments are read too: who wrote a macro mostly stands in one."""
        for module, statement in self._statements():
            for token in statement.tokens:
                if token.kind == "comment":
                    text = about.prose(token.text)
                    if text:
                        yield Block(text)
            for text, around in self._texts(statement):
                for part in self._read_parts(text, around, statement):
                    if not part.islower() or " " in part:  # a name in small letters alone would count as an everyday word
                        yield Block(part, cell=True)

    def settle(self) -> None:
        """After the finder has read everything, and before any cell is written: each finding gets its label now."""
        for _, statement in self._statements():
            for text, around in self._texts(statement):
                self._learn_secret(text, around, statement)
                for found in patterns.HOME_FOLDER.finditer(text):
                    if found["v"].casefold() not in FOLDERS:
                        self.finder.labels.label("ACCOUNT_NAME", found["v"])
        self._rehearse()
        self._moving.clear()
        self._anchors.clear()

    def _learn_secret(self, text: str, around: Around, statement: Statement) -> None:
        """A password or a user counts in every line, also where nothing says what it is."""
        kind = vba_secrets.suspicion(text, around, statement, self._asked)
        if kind == "secret" and (vba_secrets.is_everywhere(text) or vba_secrets.is_secret(text, around, statement, self._asked)):
            self._secrets.setdefault(text, self._label("PASSWORD", text))
        if kind == "user":
            self._users |= {name.casefold() for name in vba_secrets.users(text) if vba_secrets.is_everywhere(name)}

    def _rehearse(self) -> None:
        """Cleans everything once and keeps none of it. What it finds has its label then, and it is known which numbers move."""
        for _, statement in self._statements():
            self._cleaned(statement)
        self._start_all()
        self._forget()

    def _start_all(self) -> None:
        self._at = ("", 0)
        self.started = {text: self.target(text) for text in self.started}

    def _forget(self) -> None:
        for held in (self._counts, self._lines, self._maybe):
            held.clear()
        self._small = 0

    def _texts(self, statement: Statement) -> Iterator[tuple[str, Around]]:
        """The texts of a statement, each as the macro puts it together from its constant pieces."""
        for chain in vba_code.chains(statement):
            yield chain.text, chain.around

    def _read_parts(self, text: str, around: Around, statement: Statement) -> list[str]:
        """What the finder reads of a text: all of it, or the words in quotes and the sheets when it is a formula."""
        parts = [text]
        if about.is_formula(text, around):
            try:
                whole = pieces(text.removeprefix("="))
                parts = [p.text[1:-1].replace('""', '"') for p in whole if p.kind == "string"] + [unquote_sheet(p.text) for p in whole if p.kind == "sheet" and "[" not in p.text]
            except NotReadable:
                parts = [part[1:-1] for part in re.findall('"[^"]*"', text)] if text.startswith("=") else parts
        elif about.is_sql(text):
            parts = [part[1:-1].replace("''", "'") for part in re.findall("'(?:[^']|'')*'", text)]
        elif around.named in about.HEADERS:
            parts = HEADER_CODES.split(text)
        else:
            parts = [next(vba_secrets.readings(text), text)]  # the A9al of Bor%C3%A9al is no word
        return [self._spaced(part) for part in parts if self._is_read(part, around, statement)]

    def _is_read(self, text: str, around: Around, statement: Statement) -> bool:
        """Whether the finder reads this text. Words of a program would only teach it wrong names."""
        if not any(c.isalpha() for c in text) or says_nothing(text) or self._stays(text, around, statement) or about.is_path(text) or about.STRONG.search(text):
            return False
        return not (about.is_address(text, around) or about.is_format(text, around) or is_program_word(text) or text.casefold() in self.procedures)

    @staticmethod
    def _spaced(text: str) -> str:
        """"CustomerID" are two ordinary words, and so are those of "Button12"."""
        if not re.fullmatch(r"\w+", text):
            return text
        letters = text.rstrip("0123456789")
        if not letters.strip("_") or len(text) - len(letters) > 3 or any(c.isdigit() for c in letters):
            return text
        return " ".join((in_words(letters) or letters).replace("_", " ").split())

    # --- names that somebody gave --------------------------------------------------------------------------------------------

    def rename(self, taken: set[str], given: dict[str, str]) -> None:
        """New names for macros, variables and modules that name somebody. given holds those of named cells and tables, which can be the same words."""
        known = self._known_names = _Names(self.finder)
        number = 0
        for small, word in self._words.items():
            if small in given:
                self.new[small] = given[small]
                continue
            if small == self.project.name.casefold() or not self._names_somebody(small, word, known):
                continue
            number += 1
            while f"name_{number}" in taken:
                number += 1
            taken.add(f"name_{number}")
            self.new[small] = f"Name_{number}"
        for small, word in self._words.items():
            self._rename_event(small, word, taken)
        self.project.name = "VBAProject"
        for small in self.procedures:
            if small in self.new:
                given.setdefault(small, self.new[small])

    def _rename_event(self, small: str, word: str, taken: set[str]) -> None:
        """AcmeButton_Click belongs to AcmeButton, and Excel only finds it by both names."""
        for at in [m.start() for m in re.finditer("_", word)][:8]:
            owner, event = small[:at], word[at + 1 :]
            if owner in self.new and event and owner != small:
                new = f"{self.new[owner]}_{self.new.get(event.casefold(), event)}"
                if new.casefold() not in taken and not self.finder.known(in_words(event) or event):
                    taken.add(new.casefold())
                    self.new[small] = new
                return

    def _names_somebody(self, small: str, word: str, known: _Names) -> bool:
        if is_program_word(word) or word.startswith("_"):
            return False
        spaced = " ".join(piece.lower() if is_program_word(piece) else piece for piece in re.split(r"[\s_]+", in_words(word) or word))
        if any(self.finder.known(text) or self.finder.leaks(text) for text in (word, spaced)):
            return True
        if small not in self._own or is_constant(word) and not known.inside(word):
            return False  # it belongs to another program, and would not be found under a new name
        if known.inside(word) or names.named(spaced) or names.cities(spaced):
            return True
        if self.settings.hide_details and any(not re.fullmatch(r"(?:19|20)\d\d", number) for number in re.findall(r"\d{4,}", word)):
            return True
        return self.finder.uses_models and bool(names.unknown(spaced, self.finder._everyday))

    # --- texts ---------------------------------------------------------------------------------------------------------------

    def _label(self, kind: str, value: str) -> str:
        """A label that is only used here. The words of a path are ordinary words elsewhere."""
        return self.finder.labels.label(kind, value, remember=False)

    def _hide(self, kind: str, value: str, what: str) -> str:
        self._counts[kind] += 1
        self._note(what)
        return self._label(kind, value)

    def _note(self, what: str) -> None:
        if self._at[1]:
            self._lines[what][self._at[0]].add(self._at[1])

    def _leaks(self, text: str) -> bool:
        held = PROGRAMS_INSIDE.sub("\ufffc", text)
        return bool(self.finder.leaks(held)) or any(self.finder.leaks(way) or self.finder.contact_left(way) for way in vba_secrets.readings(held))

    def _is_escaped(self, text: str, around: Around) -> bool:
        """Bor%C3%A9al is a name in an address. Nothing can take it out of its signs, so the whole text goes. SQL and formulas have rules of their own."""
        if about.is_sql(text) or about.is_formula(text, around):
            return False
        plain = set(self.finder.leaks(text))
        return any(set(self.finder.leaks(way)) - plain for way in vba_secrets.readings(text))

    def _stays(self, text: str, around: Around, statement: Statement) -> bool:
        """Words of a program, which it has to get as they are."""
        return about.is_of_a_program(text, around, statement) and not self.finder.known(PROGRAMS_INSIDE.sub("\ufffc", text))

    @property
    def _asked(self) -> set[str]:
        return self._asks[-1] if self._asks else set()

    def _text(self, text: str, around: Around, statement: Statement) -> str:
        """What a text in the code reads now."""
        kind = vba_secrets.suspicion(text, around, statement, self._asked)
        if text.strip() and (text in self._secrets or kind == "secret"):
            self._counts["PASSWORD"] += 1
            self._note("secret")
            return self._secrets.get(text) or self._label("PASSWORD", text)
        if not any(c.isalnum() for c in text):
            return text
        if kind == "user" or text.casefold() in self._users:
            return vba_secrets.each_user(text, lambda name: self._user(name, around, statement))
        if self._is_escaped(text, around):
            return self._hide("HIDDEN", text, "hidden")
        if kind == "message":
            self._note("beside")
        new = vba_secrets.without_keyed(self._changed(text, around, statement), self._keyed)
        if self._leaks(new):
            new = self.finder.sweep(new)
            if self._leaks(new):
                return self._hide("HIDDEN", text, "hidden")
        if len(text) > 3 and self.finder.leaks(new[::-1]):
            return self._hide("HIDDEN", text, "hidden")  # StrReverse("laeroB")
        kept = self.finder.where_kept(new) if new.casefold() not in self.new else []  # Application.Run "BorealImport" needs the new name
        return re.sub(r"[^\W\d]\w*", lambda m: m[0] if any(start <= m.start() and m.end() <= end for start, end in kept) else self._inside_a_word(m), new).replace("█", "#")

    def _user(self, name: str, around: Around, statement: Statement) -> str:
        """Somebody the finder knows keeps the label from the cells."""
        new = self._changed(name, around, statement) if len(name) > 1 else ""
        return new if new and (self._is_label(new) or not any(c.isalnum() for c in new)) else self._hide("ACCOUNT_NAME", name, "user")

    def _keyed(self, kind: str, value: str) -> str:
        if self._is_label(value):
            return value
        return self._hide("ACCOUNT_NAME", value, "user") if kind == "user" else self._hide("PASSWORD", value, "secret")

    def _is_label(self, text: str) -> bool:
        kind, _, number = text.rpartition("_")
        return number.isdecimal() and 0 < int(number) <= self.finder.labels.counts().get(kind, 0)

    def _inside_a_word(self, found: re.Match) -> str:
        """The Boreal of "BorealImport failed" and "tbl_boreal". Whole words are the work of the finder."""
        word = found[0]
        if word.casefold() in self.new:
            return self.new[word.casefold()]
        spaced = " ".join((in_words(word) or word).replace("_", " ").split())
        if is_program_word(word) or not (spaced != word and self.finder.known(spaced) or self._known_names and self._known_names.at_an_end(word)):
            return word
        self._counts["NAME"] += 1
        return self._label("NAME", word)

    def _changed(self, text: str, around: Around, statement: Statement) -> str:
        if self._stays(text, around, statement):
            return text
        if (around.named or around.call).endswith("pattern"):
            return self._pattern(text)
        renamed = self._renamed(text, around)
        if renamed is not None:
            return renamed
        if "\n" in text or "\r" in text:
            return "".join(piece if piece.isspace() else self._changed(piece, around, statement) if piece else "" for piece in re.split(r"([\r\n]+)", text))
        if around.named in about.HEADERS and "&" in text:  # &"Arial,Bold"&12 is a font and its size
            codes = [*HEADER_CODES.findall(text), ""]
            return "".join((self._words_of(piece) if any(c.isalnum() for c in piece) else piece) + code for piece, code in zip(HEADER_CODES.split(text), codes))
        if about.in_format(around) and not self.outside.holds(text):
            return self._format(text)
        if about.is_format(text, around) or (about.is_address(text, around) and not self.outside.holds(text) and not self.finder.known(text)):
            return text
        if around.call in {"range", "rows", "columns", "cells"} and text.strip().isdigit():  # Range("A" & x & "5000")
            return self._digits(text, around, statement)
        if about.is_formula(text, around):
            new = self._formula(text, statement)
            if new is not None:
                return new
            if text.startswith("="):  # a piece of one, like =IF(A1="
                return self._around_quotes(text, '"', statement)
        limit = re.fullmatch(r"(\s*(?:<=|>=|<>|[=<>])\s*)([\d.,]+)", text, re.ASCII)
        if limit:  # ">=5000" for a filter
            return limit[1] + self._changed(limit[2], around, statement)
        if re.fullmatch(r"\s*[-+]?(?:\d+(?:\.\d+|,\d{1,2})?|[.,]\d+)\s*", text, re.ASCII):
            return self._digits(text, around, statement)
        if DAY.fullmatch(text.strip()) and not self.outside.holds(text):
            return self._day(text, statement)
        if about.STRONG.search(text):
            return self._connection(text, around, statement)
        if about.is_sql(text):
            return self._around_quotes(text, "'", statement)
        if about.is_path(text):
            return self._path(text)
        return self._words_of(text)

    def _pattern(self, text: str) -> str:
        """What a macro searches with, like "^\\d{3,120}$". Its numbers and signs are a language, and only its words can be names."""
        for span in reversed(merge([*self.finder.known(text), *patterns.always(text)])):
            text = text[: span.start] + self._label(span.kind, span.value) + text[span.end :]
        if any(c.isdigit() for c in text):
            self._note("kept")
        return re.sub(r"\\.|[^\W\d_]{3,}(?:[ '-][^\W\d_]{3,})*", lambda m: m[0] if m[0].startswith("\\") else self._words_of(m[0]), text)

    def _renamed(self, text: str, around: Around) -> str | None:
        """The name of something: a sheet, a macro, a module, a table, a shape."""
        if around.call in about.RUNS or around.named in about.RUNS:
            return self._reference(text)
        name = self.outside.name(text, around.call)
        if name is not None:
            if not around.call and self.outside.holds(text) and self.outside.word(text) != name:
                self._note("two")
            return name
        if self.outside.holds(text):
            return None
        if text.casefold() in self.code_names or text.casefold() in self.procedures:
            return self.new.get(text.casefold(), text)
        pieces = text.split(".")
        if len(pieces) == 2 and pieces[0].casefold() in self.code_names and pieces[1].casefold() in self.procedures:
            return self._reference(text)
        return None

    @property
    def code_names(self) -> set[str]:
        return {module.name.casefold() for module in self.project.modules}

    def _reference(self, text: str) -> str | None:
        """The name of a macro in a text. None when it is no macro of this project, and no other file either."""
        book, sign, _ = text.partition("!")
        new = self.target(text)
        if new and sign and not any(c.isalnum() for c in book):
            return book + sign + new  # "'" & ThisWorkbook.Name & "'!Import"
        return new or (self._hide("PATH", text, "path") if "!" in text and '"' not in text else None)

    def target(self, text: str) -> str | None:
        """'Budget tools.xlsm'!Import, or 'Import "x"' with a value for the macro. The file in front goes when it is this one. None for a macro of another file."""
        name = text.strip()
        if self._is_elsewhere(name):
            return None
        if '"' in name:  # the value for the macro can hold a ! too, so only what stands in front goes: [0]! or 'Tools.xlsm'!
            name = _BOOK.sub("", _BOOK.sub("", name).strip("'"))
        name = name.rpartition("!")[2].strip("'") if '"' not in name else name
        head = re.match(r"[\w.]+", name)
        parts = head[0].split(".") if head else [""]
        if parts[-1].casefold() not in self.procedures:
            return None
        out = ".".join(self.new.get(part.casefold(), part) for part in parts if part.casefold() not in {self._old_project, "vbaproject"})
        rest = name[head.end() :]
        if not rest.strip():
            return out
        held, self._holds_place = self._holds_place, True
        inner = "".join(token.text for statement in vba_code.read("x" + rest) for token in self._cleaned(statement))
        self._holds_place = held
        return f"'{out}{inner[1:]}'"

    def _is_elsewhere(self, name: str) -> bool:
        """[0]! is this file, and [1]! the first one that it is linked to."""
        front = _BOOK.match(name) or _BOOK.match(name.strip("'"))
        books = [book.strip("'").replace("''", "'") for book in re.findall(r"'(?:[^']|'')*'|[^!]+", front[0])] if front else []
        own = {"", "[0]", self._old_project, self.file.casefold(), self.file.rpartition(".")[0].casefold(), *self.code_names}
        return any(any(c.isalnum() for c in book) and re.split(r"[\\/]", book)[-1].casefold() not in own and book.casefold() not in own for book in books)

    def _format(self, text: str) -> str:
        """Words in quotes inside a number format are texts. The signs around them say how a number looks."""
        out = []
        for piece in re.split(r'("[^"]*")', text):
            if piece.startswith('"') and len(piece) > 2:
                piece = f'"{self._words_of(piece[1:-1])}"'
            elif not about.FORMAT.fullmatch(piece):
                piece = self._words_of(piece)
            out.append(piece)
        return "".join(out)

    def _formula(self, text: str, statement: Statement) -> str | None:
        head, body = ("=", text[1:]) if text.startswith("=") else ("", text)
        if about.ELSEWHERE.search(body):  # a cell of another file
            self._note("path")
            return "=NA()" if head else self._label("PATH", text)
        new = self.outside.formula(body)
        if new is None:
            return None
        before = ""
        calls: list[list] = [["", 0]]  # the function around each place, and the number of the argument

        def change(piece, _) -> str:
            nonlocal before
            around = Around(calls[-1][0], calls[-1][1], before=before)
            if piece.kind != "space":
                before = piece.text.casefold()
            if piece.kind == "function" or piece.text == "(":
                calls.append([piece.function.casefold(), 0])
            elif piece.text == ")" and len(calls) > 1:
                calls.pop()
            elif piece.text in {",", ";"}:
                calls[-1][1] += 1
            if piece.kind == "number":
                return self._number(piece.text, around, statement) or piece.text
            if piece.kind == "string" and piece.text in unchanged:  # a path or an amount in quotes, which nobody has looked at yet
                return '"' + self._text(piece.text[1:-1].replace('""', '"'), around, statement).replace('"', '""') + '"'
            return piece.text

        try:
            unchanged = {piece.text for piece in pieces(body) if piece.kind == "string"}
            return head + rewrite(new, change)
        except NotReadable:
            return None

    def _digits(self, text: str, around: Around, statement: Statement) -> str:
        """"5145550199" counts like the number itself."""
        if self.outside.holds(text):
            return self.outside.word(text)
        digits = text.strip().lstrip("+-")
        new = self._number(digits.replace(",", "."), around, statement)
        return text if new is None else text.replace(digits, new.zfill(len(digits)) if digits.startswith("0") and digits.isdigit() else new)

    def _day(self, text: str, statement: Statement) -> str:
        if about.is_birth(statement) and self.settings.hides("dates"):
            return self._hide("DATE", text, "birth")
        self._note("kept")
        return text

    def _connection(self, text: str, around: Around, statement: Statement) -> str:
        """Provider=...;Data Source=...;User ID=...: the kind of database stays, where it is and who opens it goes."""
        out, pieces, at = [], [], 0
        while at <= len(text):
            pieces.append(_SETTING.match(text, at)[0])
            at += len(pieces[-1]) + 1
        for piece in pieces:
            head, sign, value = piece.partition("=")
            if not re.fullmatch(r"[\w :.-]{0,60}", head):  # no setting, but something like an address with a question in it
                out.append(self._words_of(piece))
                continue
            if not sign:
                out.append(self._changed(piece, Around(), statement) if any(c.isalnum() for c in piece) and not re.fullmatch(r"OLEDB|ODBC|TEXT|URL|FINDER", piece, re.I) else piece)
                continue
            key = head.strip().casefold()
            bare = value.strip(" '\"")
            secret = vba_secrets.SECRET.search(key) or "password" in key
            if bare in {"", "?"} or not secret and (not any(c.isalnum() for c in bare) or (about.HARMLESS_KEYS.fullmatch(key) and not self._leaks(piece))):  # a password can be signs only
                out.append(piece)
                continue
            if secret:
                out.append(head + sign + value.replace(bare, self._hide("PASSWORD", bare, "secret")))
            elif key in {"user id", "uid", "user", "username"}:
                out.append(head + sign + value.replace(bare, self._hide("ACCOUNT_NAME", bare, "user")))
            else:
                out.append(head + sign + value.replace(bare, self._path(bare) if about.is_path(bare) else self._hide("SERVER", bare, "path")))
        return ";".join(out)

    def _around_quotes(self, text: str, sign: str, statement: Statement) -> str:
        """SELECT ... WHERE Client = 'Boreal' AND Total > 5000: what stands in quotes is a text, and the rest is a language with words of its own."""
        out, at = [], 0
        for quoted in [*re.finditer(f"{sign}(?:[^{sign}]|{sign}{sign})*{sign}", text), None]:
            plain = text[at : quoted.start() if quoted else len(text)]
            plain = re.sub(r"[^\W\d]\w*", lambda m: self._label("NAME", m[0]) if self._known_names and self._known_names.inside(m[0]) else m[0], self.finder.sweep(plain))
            out.append(re.sub(r"(?<![\w.])\d+(?:\.\d+)?(?![\w.])", lambda m: self._number(m[0], Around(), statement) or m[0], plain))
            if quoted:
                inside = self._changed(quoted[0][1:-1].replace(sign * 2, sign), Around(), statement).replace(sign, sign * 2)  # 'L''Oreal'
                out.append(sign + inside + sign if len(quoted[0]) > 2 else quoted[0])
                at = quoted.end()
        return "".join(out)

    def _path(self, text: str) -> str:
        """Every folder and every file gets a label, the same one each time, so that pieces of a path still fit together."""
        sign = "\\" if "\\" in text else "/"
        return sign.join(self._folder(part) for part in text.split(sign))

    def _folder(self, part: str) -> str:
        name = part.strip()
        drive = re.fullmatch(r"(.*?)(?<![A-Za-z])([A-Za-z]:)", name)
        if drive:
            return (self._words_of(drive[1]) if any(c.isalnum() for c in drive[1]) else drive[1]) + drive[2]
        if not any(c.isalnum() for c in name) or (re.sub(r"^%|%$", "", name.casefold()) in FOLDERS | KNOWN_FILES | ENVIRONMENT and not self.finder.known(name)):
            return part
        file = about.FILE.fullmatch(name)
        stem, end = (file["stem"], file["end"]) if file else (name, "")
        if not any(c.isalnum() for c in stem):
            return part
        return self._hide("PATH", stem.strip("*? "), "path") + ("*" if "*" in stem else "") + end

    def _words_of(self, text: str) -> str:
        """Everything else is read like the text of a cell."""
        if self.outside.holds(text):
            return self.outside.word(text)
        if says_nothing(text) or (is_program_word(text) and not self.finder.known(text)):
            return text
        if about.OPAQUE.search(text):
            return self._hide("HIDDEN", text, "hidden")
        spaced = self._spaced(text)
        if spaced != text and not (self.finder.known(text) or self.finder.known(spaced) or self.finder.spans(spaced, cell=True)):
            return text
        if not any(c.isalpha() for c in text):  # "520,000.50" and "4500 1234 5678 9010"
            new = Outside.word(self.outside, text)
            stays = self.finder.where_kept(text)
            if not (self.settings.hides("cell-numbers") and AMOUNT_AS_TEXT.fullmatch(text)):  # a number alone is treated like one in a cell
                stays += self.finder.where_details_stay(text)
            digits = sum(c.isdigit() and not any(start <= at < end for start, end in stays) for at, c in enumerate(text))
            many = new == text and digits >= 3 and (self.settings.hides("amounts", "numbers") or (self.settings.hide_details and digits > 6))
            return self._hide("NUMBER", text, "moved") if many else new
        new = about.FILE_INSIDE.sub(lambda m: m[0] if m[0].casefold() in KNOWN_FILES else self._folder(m[0]), text)
        spans = self.finder.spans(new, cell=True)
        self._counts.update(Counter(span.kind for span in spans))
        if new == text and self._moved is not None:
            for name in self.finder.maybe_names(self._spaced(text), cell=True):
                if not is_program_word(name):
                    self._maybe[name] += 1
        return self.outside.word(new)

    # --- numbers ----------------------------------------------------------------------------------------------------------------

    def _number(self, text: str, around: Around, statement: Statement, typed: bool = False) -> str | None:
        """The new number, or None for one that stays. Whoever wrote an amount into a macro cannot see that it is still there."""
        ends = re.search(r"(?<!^)[%&!#@^]$", text) if not text.startswith("&") else re.search(r"[&%^]$", text[1:])
        suffix = ends[0] if ends else ""
        bare = text[: len(text) - len(suffix)]
        try:
            value = Decimal(int(bare[2:], 16 if bare[1] in "Hh" else 8)) if bare.startswith("&") else Decimal(re.sub("[dD]", "E", bare))
        except (InvalidOperation, ValueError):
            return None
        if value.adjusted() > 25 or value.as_tuple().exponent < -25:
            return None
        fate = self._fate(value, suffix, bare.startswith("&"), around, statement)
        if fate is None or fate == value:
            return None
        self._note("moved")
        if bare.startswith("&") and fate == int(fate):
            return f"&H{int(fate):X}{suffix}"
        return about.plain(fate) + (_type_of(bare, value, fate, suffix) if typed else suffix)

    def _fate(self, value: Decimal, suffix: str, is_code: bool, around: Around, statement: Statement) -> Decimal | None:
        whole = value == value.to_integral_value()
        person = whole and value >= 100_000_000 and any(s.kind in {"PHONE", "CARD", "ID_NUMBER"} for s in patterns.always(about.plain(value)))
        name = self._words.get(around.named, around.named)
        person = person or bool(self.settings.keep and self.settings.hide_details and whole and value >= 1000 and (identifies(name) or identifies(around.named)))
        if whole and value < 100 and not (value > 1 and suffix == "@") and not (value >= 10 and about.is_money(name)):
            self._small += 1
            self._keep_between(value, around, statement)
            return None
        counts = whole and (around.call in self.declared or self._is_loop(around, statement)) or about.is_count(value, around, statement, name)
        in_cells = None if counts else self.outside.number(value)
        if in_cells is not None:
            self._fixed[value] = in_cells
            if in_cells == value and self.settings.hides("cell-numbers"):
                self._note("kept")
            if value in self._turned:
                self._note("turned")
            return in_cells
        if not person and (not self.settings.hides("cell-numbers") or is_code or counts or about.says_little(value, around, statement, name)):
            if self.settings.hides("cell-numbers"):
                self._note("kept")
            self._keep_between(value, around, statement)
            return None
        self._moving.add(value)
        self._counts["NUMBER_IN_CODE"] += 1
        new = (self._moved or {}).get(value, value + 1)
        if new == value:  # no room between the numbers of two cells
            self._note("kept")
        return new

    def _is_loop(self, around: Around, statement: Statement) -> bool:
        """Do While i < 4500, where i goes up by one each time."""
        return statement.first in {"do", "while", "loop"} and around.named in self._counters and not around.indexed

    def _keep_between(self, value: Decimal, around: Around, statement: Statement) -> None:
        """Case Is < 50 stays, so what comes after it has to stay above 50."""
        if statement.first in {"case", "if", "elseif"} and {around.before, around.after} & _COMPARED:
            self._anchors.add(value)

    def _line_up(self) -> None:
        fixed = {**{value: value for value in self._anchors - self._moving}, **self._fixed}
        self._turned = set(self._fixed) - {old for old, _ in vba_order.in_order(fixed)}
        self._moved = vba_order.line_up(self._moving, fixed, self.chance)

    # --- writing ------------------------------------------------------------------------------------------------------------------

    def write(self) -> bytes:
        """The new project. Everything outside has its new name by now."""
        self._rehearse()
        self._line_up()

        code = [(module, self.code[module.name]) for module in self.project.modules]
        owners = vba_forms.owners(code)
        parts, controls = vba_forms.parts(code, owners), vba_forms.controls(code)
        self._gone = {**dict.fromkeys(owners, "form"), **dict.fromkeys((name.casefold() for held in controls.values() for name in held), "control")}
        done = []
        for module in self.project.modules:
            name = self.new.get(module.name.casefold(), module.name)
            if module.kind == vba.FORM:
                done.append(vba.Module(name, vba.CLASS, vba_forms.stand_in(name, [self.new.get(part, word) for part, word in sorted(parts.items())])))
            else:
                done.append(vba.Module(name, module.kind, self._module(module, controls.get(module.name, []))))
        self._start_all()
        libraries = [vba.neutral_library(address) for address in self.project.references]
        self._dropped = libraries.count(None) + len(self.project.others)
        project = vba.Project(self.project.page, self.project.system, "VBAProject", self._constants(), list(dict.fromkeys(a for a in libraries if a)), done)
        data = vba.write(project)
        self._look_again(data, project)
        self._tell()
        return data

    def _module(self, module: vba.Module, controls: list[str]) -> str:
        out: list[str] = []
        line: list[Token] = []
        waiting = [f"Public {self.new.get(name.casefold(), name)} As Variant\n" for name in controls]
        self._enter(module)
        for statement in self.code[module.name]:
            self._follow(statement)
            first = statement.tokens[0] if statement.tokens else None
            if waiting and not line and first and first.kind not in {"attribute", "comment"} and statement.first not in {"option", "", "\n"}:
                out += waiting  # a control that is gone. Without its name the whole module would not start
                waiting = []
            line += self._cleaned(statement)
            if line and line[-1].text.endswith("\n"):
                out.append(vba_code.joined(line))
                line = []
        return ("".join(out) + vba_code.joined(line)).rstrip("\n") + "\n" + "".join(waiting)

    def _constants(self) -> str:
        """The switches for #If, like DEBUG_ON=1, that stand in the settings of the project."""
        self._enter(vba.Module("VBAProject", vba.MODULE, ""))
        pieces = [piece.strip() for piece in self.project.constants.split(":") if re.fullmatch(r"\s*\w+\s*=\s*-?\d{1,9}\s*", piece)]
        return " : ".join("".join(token.text for statement in vba_code.read(piece) for token in self._cleaned(statement)) for piece in pieces)

    def _cleaned(self, statement: Statement) -> list[Token]:
        """One statement, as it is written now."""
        tokens = statement.tokens
        if tokens and tokens[0].kind == "attribute":
            return self._attribute(tokens[0])
        chains = {chain.first: chain for chain in vba_code.chains(statement)}
        spelled = self._spelled(statement)
        out: list[Token] = []
        lines, at, formula = 0, 0, False
        while at < len(tokens):
            token = tokens[at]
            if not self._holds_place:
                self._at = (self._module_name, token.line)
            around = statement.around.get(at) or Around()
            new = token.text
            if at in chains:
                chain = chains[at]
                around = chain.around
                if formula and around.before == "&":
                    around = Around(call="formula", before="&")
                formula = formula or (chain.text.startswith("=") and len(chain.text) > 1)
                read = self._text(chain.text, around, statement)
                if read == chain.text:
                    out += tokens[at : chain.last + 1]
                else:
                    out += vba_code.as_tokens(read, self.project.codec, token.line)
                    lines += sum(t.text.count("\n") for t in tokens[at : chain.last + 1])
                at = chain.last + 1
                continue
            if token.kind == "comment":
                while out and out[-1].kind == "space":
                    out.pop()
                new = "\n" * new.count("\n")
            elif token.kind == "number":
                new = "63" if at in spelled else self._number(new, around, statement, typed=True) or new
            elif token.kind == "date":
                new = self._date(new, statement)
            elif token.kind == "bracket":
                new = self._bracket(new, around, statement)
            elif token.kind == "word":
                if token.small in self._gone:
                    self._note(self._gone[token.small])
                new = "VBAProject" if self._is_project(tokens, at) else self.new.get(token.small, new)
            if new:
                out.append(token if new == token.text else Token(token.kind, new, token.line))
            at += 1
        self._put_together(out, statement)
        if lines and out and out[-1].text.endswith("\n"):
            out.append(Token("sign", "\n" * lines, out[-1].line))  # the lines below keep their numbers
        return out

    def _where_the_project_is_a_variable(self) -> set[int]:
        """The statements that see a variable with the name of the project. Only a variable stands somewhere without a dot behind it."""
        alone = lambda one: any(t.kind == "word" and t.small == self._old_project and "".join(x.text for x in one.tokens[i + 1 : i + 2]) != "." for i, t in enumerate(one.tokens))  # noqa: E731
        found: set[int] = set()
        for code in self.code.values():
            above: list[Statement] = []  # what stands in no macro, and holds for the whole module
            macros: list[list[Statement]] = []
            inside = False
            for statement in code:
                start = [t.small for t in statement.tokens if t.kind == "word"][:4]
                while start and start[0] in {"public", "private", "static", "friend"}:
                    start.pop(0)
                if start and start[0] in {"sub", "function", "property"}:
                    macros.append([])
                    inside = True
                (macros[-1] if inside else above).append(statement)
                if start[:1] == ["end"] and set(start[1:2]) & {"sub", "function", "property"}:
                    inside = False
            held = [one for one in above if alone(one)]
            if any(one.first in {"public", "global"} for one in held):
                return {id(one.tokens) for every in self.code.values() for one in every}
            for part in [code] if held else macros:
                if held or any(map(alone, part)):
                    found |= {id(one.tokens) for one in part}
        return found

    def _is_project(self, tokens: list[Token], at: int) -> bool:
        """MyProject in MyProject.Module1.Update. A variable can have the same name."""
        if tokens[at].small != self._old_project or id(tokens) in self._shadowed or len(tokens) < at + 3 or tokens[at + 1].text != "." or (at and tokens[at - 1].text in {".", "!"}):
            return False
        return tokens[at + 2].small in self.code_names or tokens[at + 2].small in self.procedures

    def _put_together(self, tokens: list[Token], statement: Statement) -> None:
        """Array("Bor", "eal") spells a name too."""
        texts = [token for token in tokens if token.kind == "string"]
        if len(texts) > 1 and self._leaks("".join(vba_code.value_of(token.text) for token in texts)):
            for token in texts:
                if any(c.isalpha() for c in token.text):
                    token.text = f'"{self._hide("HIDDEN", token.text, "hidden")}"'

    def _spelled(self, statement: Statement) -> set[int]:
        """Array(66, 111, 114, 101, 97, 108) is Boreal in the numbers of its letters."""
        found: set[int] = set()
        run: list[int] = []
        for i, token in [*enumerate(statement.tokens), (-1, Token("end", "", 0))]:
            if token.kind == "number" and token.text.isdigit() and 32 <= int(token.text[:9]) < 256:
                run.append(i)
            elif token.kind != "space" and token.text != ",":
                text = "".join(chr(int(statement.tokens[k].text)) for k in run)
                if len(run) >= 3 and (self.finder.known(text) or self.finder.leaks(text)):
                    found.update(run)
                    self._note("hidden")
                run = []
        return found

    def _date(self, text: str, statement: Statement) -> str:
        if not self.settings.hides("dates"):
            return text
        if about.is_birth(statement):
            day = re.search(r"(\d{1,2})([-/])(\d{1,2})[-/](\d{4})", text)
            self._counts["DATE"] += 1
            self._note("birth")
            return f"#{self.chance.randint(1, 12)}/{self.chance.randint(1, 28)}/{int(day[4]) + self.chance.choice((-2, -1, 1, 2)) if day else 1990}#"
        self._note("kept")
        return text

    def _bracket(self, text: str, around: Around, statement: Statement) -> str:
        """[A1] and [Total] are short for Evaluate, and rs![Client name] is a column of a database."""
        inside = text[1:-1]
        if inside.startswith("_") or not any(c.isalnum() for c in inside) or about.ADDRESS.fullmatch(inside):
            return text
        new = None if around.before in {"!", "."} else self._formula(inside, statement)
        if new is None:
            new = self._words_of(inside)
        if self._leaks(new):
            new = self._hide("HIDDEN", inside, "hidden")
        return "[" + re.sub(r"[\[\]\r\n]", " ", new) + "]"

    def _attribute(self, token: Token) -> list[Token]:
        """Settings of a module that the editor does not show. Descriptions, controls and names of people hide in them."""
        found = _ATTRIBUTE.fullmatch(token.text.strip())
        if not found:
            return []
        key, value = found["key"], found["value"]
        if key.casefold() == "vb_name" and not found["owner"]:
            value = f'"{self._module_name}"'
        elif not (allowed := _KEEPS_ATTRIBUTE.get(key.casefold())) or not allowed.fullmatch(value):
            return []
        owner = "".join(self.new.get(part.casefold(), part) + "." for part in (found["owner"] or "").split(".") if part)
        return [Token("attribute", f"Attribute {owner}{key} = {value}\n", token.line)]

    # --- looking at the result ------------------------------------------------------------------------------------------------------------

    def _look_again(self, data: bytes, project: vba.Project) -> None:
        again = vba.read(data)
        if again != project or vba.write(again) != data:
            raise AnonymizitError("the macros of the result cannot be read again. Nothing was written.")
        old = set(self.new) - {name.casefold() for name in self.new.values()}
        if any(token.kind == "word" and token.small in old for module in again.modules for statement in vba_code.read(module.code) for token in statement.tokens):
            raise AnonymizitError("a name in the macros did not get its new name everywhere. Nothing was written.")
        check(data, self.finder)

    def _places(self, what: str) -> str:
        out = []
        for module, found in self._lines[what].items():
            lines = sorted(found)
            shown = ", ".join(map(str, lines[:_SHOWN])) + (f" and {len(lines) - _SHOWN} more" if len(lines) > _SHOWN else "")
            out.append(f"{module} {'lines' if len(lines) > 1 else 'line'} {shown}")
        return "; ".join(out)

    def _tell(self) -> None:
        report = self.report
        report.replaced.update(self._counts)
        if self.new:
            report.replaced["NAME_IN_CODE"] += len(self.new)
        report.add(report.hidden_parts, "Comments in the macros, all of them")
        report.add(report.hidden_parts, "Compiled copies of the macros, their protection, descriptions, help files, signatures and the places of the libraries on somebody's computer")
        report.add(report.to_review, f"The macros are in the file, cleaned: {len(self.project.modules)} modules. Nobody ran them, and nobody opened the result in Excel itself. Open the copy, choose Debug and Compile in the editor, and try the macros you need.")
        for what, line in _SENTENCES.items():
            if self._lines[what]:
                report.add(report.to_review, f"{line}: {self._places(what)}.")
        if self._small and self.settings.hides("cell-numbers"):
            report.add(report.limits, f"{self._small} numbers below 100 stay in the macros.")
        if self.forms:
            report.add(report.to_review, f"{len(self.forms)} forms with their fields, texts and pictures were taken out. An empty stand-in has their name, so that the other macros still start. It holds nothing, and what a form did is gone.")
        if self._dropped:
            report.add(report.to_review, f"{self._dropped} references to other workbooks or to libraries that are not on the list were taken out. Macros that use them stop until you add your own.")
        if self._maybe:
            report.add(report.to_review, f"Capitalized words that could be names, in texts of macros: {sum(self._maybe.values())}. The review folder lists them.")
        report.checked.append("The macros were taken out of the result, unpacked and read again")


def _counters(code: Iterable[Statement]) -> set[str]:
    """Variables that count how often a loop ran: i = i + 1."""
    out = set()
    for statement in code:
        small = [t.small for t in statement.tokens if t.kind not in {"space", "comment"} and t.text not in {"\n", ":"}]
        if len(small) == 5 and small[0] == small[2] and small[1] == "=" and small[3] in {"+", "-"} and small[4] == "1" and not about.is_money(small[0]):
            out.add(small[0])
    return out


def _type_of(old: str, value: Decimal, new: Decimal, suffix: str) -> str:
    """The sign that keeps a number what it was. 40000 * 3 is worked out as a Long, and 31000 * 3 would stop as an Integer."""
    whole = new == new.to_integral_value()
    if suffix in {"%", "&", "^"} and not whole:
        return ""
    if suffix:
        return "&" if suffix == "%" and new > vba_order.TYPES[0] else suffix
    if whole and ("." in old or "E" in old.upper() or "D" in old.upper() or value > vba_order.TYPES[1] >= new):
        return "#"
    return "&" if whole and value > vba_order.TYPES[0] >= new else ""


_SENTENCES = {
    "moved": "Numbers in macros that could be an amount or could point to somebody are other numbers now",
    "kept": "Numbers, dates and rates that stay in macros. They look like rows, sizes, colours, limits of Excel, rates or years, or a cell still shows them",
    "path": "Files, folders and servers in macros have a label now. Write yours in their place",
    "secret": "Passwords and keys in macros have a label now",
    "user": "Names of users in macros have a label now",
    "beside": "Texts that stand beside a password or a user in macros, or speak of one, and stay because they read like a message. Look whether one of them says too much",
    "turned": "Numbers that stand in a cell, and do not come in the same order as before, because each cell moves on its own. Look whether limits still fit",
    "birth": "Dates of birth in macros are other dates now",
    "hidden": "Texts in macros that nobody can read, or that spell a name in pieces, were replaced as a whole",
    "two": "Texts that are the name of a sheet or a table and also stand in a cell. The two read differently now, and the macro has the name of the sheet or the table",
    "form": "These lines use a form that was taken out",
    "control": "These lines use a control that was taken out of its sheet",
}


# --- the last look ------------------------------------------------------------------------------------------------------------------------------

_SURE = 6  # letters. A shorter value can stand in packed bytes by chance
_OWN_WORDS = " ".join(" ".join(held) for held in vba.LIBRARIES.values()).casefold() + " attribute vb_name vb_base this form was taken out of the copy public variant optional modal"


def check(data: bytes, finder: Finder) -> None:
    """Unpacks the macros of a result, and looks for everything that was found, in the code and in the bytes of the file."""
    from ..pipeline import stop_on_leaks

    project = vba.read(data)
    for code in [project.constants.replace(":", "\n"), *(module.code for module in project.modules)]:
        texts = []
        for statement in vba_code.read(code):
            for chain in vba_code.chains(statement):
                text = PROGRAMS_INSIDE.sub("\ufffc", chain.text)
                texts += [text, *vba_secrets.readings(text), *(in_words(word) for word in re.findall(r"[^\W\d]\w*", text) if not is_program_word(word))]
            for token in statement.tokens:
                if token.kind == "word" and not is_program_word(token.text):
                    texts += [token.text, in_words(token.text)]
                elif token.kind in {"bracket", "comment", "attribute"}:  # each number and each date was looked at on its own, and the report lists those that stay
                    texts += [token.text, *vba_secrets.readings(token.text)]
        text = "\n\ufffc\n".join(dict.fromkeys(texts))
        stop_on_leaks(finder.leaks(text), "a macro")
        stop_on_leaks(finder.contact_left(text), "a macro")
    stop_on_leaks(_in_bytes(data.lower(), finder, project.codec, finder.shown_anyway), "the bytes of the macros")
    if finder.settings.keep_values:  # a part of a kept name was no reason to stop there, and here it is one, outside that name
        code = "\n".join([project.name, project.constants, *(text for module in project.modules for text in (module.name, module.code))])
        for start, end in reversed(finder.where_kept(code)):
            code = f"{code[:start]}\ufffc{code[end:]}"
        stop_on_leaks(_in_bytes(code.casefold().encode(), finder, project.codec), "a macro")


def _in_bytes(raw: bytes, finder: Finder, codec: str, fine: Callable[[str, str], bool] = lambda kind, value: False) -> set[str]:
    """Values that can be read in the file as it is, unpacked or not. One walk over the bytes, however many values there are."""
    wanted: dict[bytes, list[tuple[bytes, str]]] = defaultdict(list)
    for known in finder.labels.originals.values():
        value = known.value.casefold()
        if len(value) >= _SURE and finder._has_to_go(known) and value not in _OWN_WORDS and not is_program_word(value) and not fine(known.kind, known.value):
            for written in {value.encode(way, "replace") for way in ("utf-8", "utf-16-le", codec)}:
                wanted[written[:_SURE]].append((written, known.label))
    return {label for at in range(len(raw) - _SURE + 1) for written, label in wanted.get(raw[at : at + _SURE], ()) if raw.startswith(written, at)}


def clean_project(data: bytes, finder: Finder, settings: Settings, report: Report) -> bytes:
    """Clean macros from the bytes of a project alone, with no workbook around it."""
    macros = Macros(data, finder, settings, report)
    finder.learn(macros.blocks())
    macros.settle()
    macros.rename(macros.taken(), {})
    return macros.write()
