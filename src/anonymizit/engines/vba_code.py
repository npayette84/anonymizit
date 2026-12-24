"""Reads the text of a macro: words, texts in quotes, numbers, dates and comments, and what stands around each of them."""

from __future__ import annotations

import re
from collections.abc import Iterator
from dataclasses import dataclass, field, replace

from ..errors import Unsupported

_TOKENS = re.compile(
    r"(?P<space>[ \t]+_[ \t]*\n[ \t]*|[ \t]+)"  # a line that goes on below counts as a space
    r"|(?P<string>\"(?:[^\"\n]|\"\")*\"?)"
    r"|(?P<comment>'.*)"
    r"|(?P<date>\#[ \t]*(?:\d{1,4}[-/]\d{1,2}[-/]\d{1,4}(?:[ \t]+\d{1,2}:\d\d(?::\d\d)?(?:[ \t]*[AP]M)?)?|\d{1,2}:\d\d(?::\d\d)?(?:[ \t]*[AP]M)?)[ \t]*\#)"
    r"|(?P<number>&H[0-9A-F]+[&%^]?|&O[0-7]+[&%^]?|(?:\d+\.?\d*|\.\d+)(?:[ED][+-]?\d+)?[%&!\#@^]?)"
    r"|(?P<word>[^\W\d]\w*)"
    r"|(?P<bracket>\[[^\]\n]*\])"
    r"|(?P<sign>:=|<=|>=|<>|.)",
    re.I | re.S,
)
ATTRIBUTE = re.compile(r"[ \t]*attribute[ \t]", re.I)
_LONGEST_LINE = 1000  # the editor takes 1023
_MOST_LINES = 24
_STARTS = {"call", "let", "set", "case", "print", "debug", "if", "elseif", "until", "while", "and", "or", "not", "xor", "in", "to", "step", "is", "like", "mod", "then", "else", "return", "write", "do", "loop", "for", "each", "next", "new", "const", "dim"}


@dataclass(slots=True)
class Token:
    kind: str
    text: str
    line: int  # as the editor counts them

    @property
    def small(self) -> str:
        return self.text.casefold()


@dataclass(slots=True)
class Around:
    """What a text, a number or a date is there for."""

    call: str = ""  # Range in Range("A1"), and OnTime in Application.OnTime t, "Import"
    place: int = 0  # which argument of it
    named: str = ""  # Password in Password:="x" and in Password = "x"
    before: str = ""  # the sign or word in front of it
    after: str = ""
    indexed: bool = False  # named has brackets behind it: Cells(2, 5) = 125000 fills a cell, and .Width = 120 is a size


@dataclass(slots=True)
class Statement:
    tokens: list[Token]
    words: set[str] = field(default_factory=set)
    around: dict[int, Around] = field(default_factory=dict)  # for each text, number, date and [name]

    @property
    def first(self) -> str:
        return next((t.small for t in self.tokens if t.kind != "space"), "")


def value_of(text: str) -> str:
    """What stands between the quotes."""
    return text[1 : -1 if len(text) > 1 and text.endswith('"') else None].replace('""', '"')


def read(code: str) -> Iterator[Statement]:
    """The code, statement by statement. All tokens together are the whole code again."""
    line = 1
    for text in _whole_lines(code):
        if ATTRIBUTE.match(text):  # a setting that the editor does not show and does not count
            yield Statement([Token("attribute", text, line)])
            continue
        tokens, starts = [], True
        for m in _TOKENS.finditer(text):
            kind = m.lastgroup
            if kind == "word" and starts and m[0].casefold() == "rem" and text[m.end() : m.end() + 1] in {"", " ", "\t", "\n"}:
                tokens.append(Token("comment", text[m.start() :], line))
                break
            tokens.append(Token(kind, m[0], line))
            if kind != "space":
                starts = m[0] in {":", "\n"} or m[0].casefold() in {"then", "else"}
            line += m[0].count("\n")
        else:
            yield from _statements(tokens)
            continue
        line += tokens[-1].text.count("\n")
        yield from _statements(tokens)


def _whole_lines(code: str) -> Iterator[str]:
    """Lines of the editor, with those that go on below in one piece."""
    held: list[str] = []
    for text in re.findall(r"[^\n]*\n|[^\n]+", code):
        held.append(text)
        if len(held) > 200:
            raise Unsupported("a line of the macros goes on longer than Excel allows")
        if not text.endswith("\n") or text.rstrip(" \t\n")[-2:] not in {" _", "\t_"}:
            yield "".join(held)
            held = []
    if held:
        yield "".join(held)


def _statements(tokens: list[Token]) -> Iterator[Statement]:
    start = depth = 0
    for i, token in enumerate(tokens):
        if token.kind == "sign":
            depth += (token.text in "([") - (token.text in ")]" and depth > 0)
            if token.text == ":" and not depth:
                yield _statement(tokens[start : i + 1])
                start = i + 1
        elif token.small in {"then", "else"} and not depth:  # what follows is a statement of its own
            yield _statement(tokens[start : i + 1])
            start = i + 1
    if start < len(tokens):
        yield _statement(tokens[start:])


def _statement(tokens: list[Token]) -> Statement:
    out = Statement(tokens)
    shown = [i for i, token in enumerate(tokens) if token.kind not in {"space", "comment"}]
    calls: list[list] = [["", 0]]  # the function around each pair of brackets, and the number of the argument
    last: dict[int, str] = {}  # the last word at each depth
    owner = named = ""  # who gets a value
    indexed = False
    for n, i in enumerate(shown):
        token = tokens[i]
        before = tokens[shown[n - 1]] if n else None
        after = tokens[shown[n + 1]].small if n + 1 < len(shown) else ""
        depth = len(calls) - 1
        if token.kind != "sign" and depth == 0 and not calls[0][0] and before is not None and before.kind == "word" and before.small not in _STARTS:
            calls[0][0] = before.small  # ws.Unprotect "x"
        if token.kind in {"string", "number", "date", "bracket"}:
            out.around[i] = Around(calls[-1][0], calls[-1][1], named, before.small if before else "", after, indexed)
        if token.kind == "word":
            out.words.add(token.small)
            if token.small == "as":
                owner = last.get(depth, "")
            elif not (before and before.small in {"as", "new"}):
                last[depth] = token.small
        elif token.text == "(":
            back = shown[n - 1] if n else 0
            if n > 1 and tokens[back].text == "$":  # Format$(
                back = shown[n - 2]
            calls.append([tokens[back].small, 0] if n and tokens[back].kind == "word" else [*calls[-1]])
        elif token.text == ")" and depth:
            last.pop(depth, None)
            calls.pop()
        elif token.text in {"=", ":="}:
            named, owner, indexed = owner or last.get(depth, ""), "", before is not None and before.text == ")"
        elif token.text == ",":
            calls[-1][1] += 1
            named = owner = ""
        elif token.text in {"<>", "<", ">", "<=", ">="}:
            named, indexed = last.get(depth, ""), before is not None and before.text == ")"
    return out


# --- writing ---------------------------------------------------------------------------------------------------


_CONSTANTS = {"\r\n": "vbCrLf", "\r": "vbCr", "\n": "vbLf", "\t": "vbTab"}


def quoted(text: str, codec: str) -> str:
    """A text as the code of a macro writes it. Line ends and letters that the project cannot hold need a function."""
    out = []
    for piece in re.findall(r"\r\n|[\x00-\x1f]|[^\x00-\x1f]+", text):
        if piece in _CONSTANTS:
            out.append(_CONSTANTS[piece])
        elif ord(piece[0]) < 32:
            out.append(f"Chr({ord(piece)})")
        else:
            run = ""
            for char in piece:
                if char.encode(codec, "ignore"):
                    run += char
                    continue
                out += [_in_quotes(run)] if run else []
                units = char.encode("utf-16-le")
                out += [f"ChrW({int.from_bytes(units[at : at + 2], 'little')})" for at in range(0, len(units), 2)]
                run = ""
            out += [_in_quotes(run)] if run else []
    return " & ".join(out) or '""'


def _in_quotes(text: str) -> str:
    return '"' + text.replace('"', '""') + '"'


def joined(tokens: list[Token]) -> str:
    """The code of one line. A label can be longer than the name it stands for, so a line that gets too long goes on below."""
    out, width, lines = [], 0, 1
    for i, token in enumerate(tokens):
        after = tokens[i + 1].text if i + 1 < len(tokens) else ""
        if token.kind == "space" and "\n" not in token.text and width + len(token.text) + len(after) > _LONGEST_LINE and lines < _MOST_LINES and after not in {"", "\n"}:
            out.append(" _\n")
            width, lines = 0, lines + 1
            continue
        out.append(token.text)
        ends = token.text.rfind("\n")
        lines += token.text.count("\n")
        width = width + len(token.text) if ends < 0 else len(token.text) - ends - 1
    return "".join(out)


class Chain:
    """Constant pieces that a macro puts together: "Bor" & "eal", or Chr(66) & "oreal"."""

    def __init__(self, first: int, last: int, text: str, around: Around) -> None:
        self.first, self.last, self.text, self.around = first, last, text, around


_SIGNS = {"vbcrlf": "\r\n", "vbnewline": "\r\n", "vbcr": "\r", "vblf": "\n", "vbtab": "\t", "vbnullstring": ""}


def chains(statement: Statement) -> list[Chain]:
    tokens = statement.tokens
    shown = [i for i, token in enumerate(tokens) if token.kind != "space"]
    out = []

    def piece(n: int) -> tuple[str, int] | None:
        """One constant text, and where the next token stands."""
        if n >= len(shown):
            return None
        token = tokens[shown[n]]
        if token.kind == "string":
            return value_of(token.text), n + 1
        if token.kind == "word" and token.small in _SIGNS:
            return _SIGNS[token.small], n + 1
        if token.kind == "word" and token.small in {"chr", "chrw", "chrb"}:
            at = n + 2 if n + 1 < len(shown) and tokens[shown[n + 1]].text == "$" else n + 1
            inside = [tokens[i] for i in shown[at : at + 3]]
            if len(inside) == 3 and inside[0].text == "(" and inside[2].text == ")" and re.fullmatch(r"\d{1,5}[&%]?|&H[0-9A-F]{1,4}&?", inside[1].text, re.I):
                digits = inside[1].text.rstrip("&%")
                code = int(digits[2:], 16) if digits.startswith("&") else int(digits)
                if token.small != "chrw" and 128 <= code < 256:
                    return bytes([code]).decode("cp1252", "replace"), at + 3
                return (chr(code) if code < 0xD800 else "?"), at + 3
        return None

    n = 0
    while n < len(shown):
        found = piece(n)
        if found is None:
            n += 1
            continue
        first, text = n, [found[0]]
        n = found[1]
        while n < len(shown) and tokens[shown[n]].text in {"&", "+"} and (more := piece(n + 1)):
            text.append(more[0])
            n = more[1]
        inside = range(shown[first], shown[n - 1] + 1)
        around = next((statement.around[i] for i in inside if tokens[i].kind == "string"), None)
        if around is None:  # spelled with Chr() alone. The numbers in it know who gets the text
            around = replace(next((statement.around[i] for i in inside if i in statement.around), Around()), call="", place=0)
        before, after = (tokens[shown[k]].small if 0 <= k < len(shown) else "" for k in (first - 1, n))
        around = replace(around, before=before, after=after)  # what stands around all the pieces together
        out.append(Chain(inside[0], inside[-1], "".join(text), around))
    return out


def as_tokens(text: str, codec: str, line: int) -> list[Token]:
    """A long text in pieces, so that its line can go on below."""
    out: list[Token] = []
    for start in range(0, len(text) or 1, 600):
        out += [Token("space", " ", line), Token("sign", "&", line), Token("space", " ", line)] if out else []
        out.append(Token("string", quoted(text[start : start + 600], codec), line))
    return out
