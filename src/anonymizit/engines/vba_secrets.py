"""Passwords and names of users in the code of a macro.

A statement that speaks of a password or a user is suspect as a whole: every text in it counts as one, unless it is plainly
something else, like the word "password" itself or the name of a sheet.
"""

from __future__ import annotations

import html
import re
from collections.abc import Callable, Iterator
from urllib.parse import unquote

from ..finders.engine import all_ordinary
from ..spelling import in_words
from . import vba_about as about
from .sheet_text import says_nothing
from .vba_code import Around, Statement, value_of

SECRET = re.compile(r"pass(?:word|wd|phrase|code)|pwd|mot_?de_?passe|mdp|secret|token|api_?key|cle_?api|credential|authori[sz]ation|bearer|(?<![a-z])(?:str|s|c|k)?_?pw(?![a-z])|(?<![a-z])pin(?![a-z])", re.I)
USER = re.compile(r"user_?(?:name|id)|utilisateur|usager|login|logon|logged|(?<![a-z])(?:str|s|c|g|allowed|current|valid|power|super|app|win|nt)?(?:users?|uid|usr)(?![a-z])", re.I)
_ADMIN = re.compile(r"(?<![a-z])admins?(?![a-z])", re.I)
_UNLOCKS = re.compile(r"(?<![a-z])(?:un_?lock|log_?[io]n|sign_?in|authenti|decrypt|encrypt|deverrouill|déverrouill)", re.I)

_PROTECTS = {"protect", "unprotect", "protectsharing", "unprotectsharing"}
_OPENS = {"open", "opentext", "saveas", "opendatabase", "opencurrentdatabase", "mapnetworkdrive"}  # behind the file stand a user and a password
_QUESTIONS = {"if", "elseif", "#", "while", "do", "loop", "case", "debug"}
_COMPARES = {"=", "<>", "<", ">", "<=", ">=", "like"}
_TELLS = {"msgbox", "inputbox", "print", "statusbar", "caption", "title", "popup", "description"}
# What stands in these brackets is the name of a sheet, a cell, a shape or a macro, or how something looks.
_PLACES = about.RANGES | about.RUNS | about.FORMATS | {
    "sheets", "worksheets", "workbooks", "charts", "shapes", "chartobjects", "buttons", "listobjects", "listcolumns", "pivottables", "pivotfields", "controls", "fields", "createobject", "getobject", "oleobjects", "styles", "commandbars", "pictures",
    "textboxes", "windows", "dir", "kill", "mkdir", "chdir", "rmdir", "filecopy",
}
_SENTENCE = re.compile(r"[^\W\d_]+(?:(?:[ '’/-]|[:,.?!()]+ \(?)[^\W\d_]+)+[ :.?!()]*")
_SPLIT = re.compile(r"[^;,|\r\n\t]+")


def _speaks(statement: Statement, text: str, shape: re.Pattern, own: re.Pattern | None = None) -> bool:
    """Whether a name in the statement, or another text of it, says that this is about a password or a user."""
    for word in (t.text for t in statement.tokens if t.kind in {"word", "bracket"}):
        if any(p.search(way) for p in (shape, own) if p for way in (word.casefold(), in_words(word) or word)):
            return True
    texts = [(value_of(t.text), statement.around.get(i, Around())) for i, t in enumerate(statement.tokens) if t.kind == "string"]
    for held, around in texts:
        # A row of headings, a path below C:\Users and a message name no user.
        if held != text and shape.search(held) and not (around.call == "msgbox" or around.call == "array" and len(texts) > 2 or about.is_path(held) or about.is_sql(held)):
            return True
    return False


def _is_the_word(text: str, shape: re.Pattern) -> bool:
    """"username" and "Enter your password", and not "MySecret7"."""
    return bool(shape.search(text)) and not re.match(r"\s*bearer\s", text, re.I) and (shape.fullmatch(text.strip(" :?.=;&")) is not None or bool(_SENTENCE.fullmatch(text.strip())))


def _asks(statement: Statement) -> bool:
    signs = sum(t.text in _COMPARES or t.small == "like" for t in statement.tokens)
    return statement.first in _QUESTIONS or signs > 1 or any(t.text == "<>" or t.small == "like" for t in statement.tokens)


def _is_sure(text: str, around: Around, statement: Statement, shape: re.Pattern) -> bool:
    """It is given to a password, or compared with one."""
    if around.named and shape.search(around.named) and around.call not in _PLACES:
        return True
    beside = {around.before, around.after} & (_COMPARES - {"="} if statement.first not in _QUESTIONS else _COMPARES)
    return bool(beside) and around.call not in _PLACES and _speaks(statement, text, shape) and not _is_the_word(text, shape)


def _is_something_else(text: str, around: Around, statement: Statement) -> bool:
    signs = text.strip() if not any(c.isalnum() for c in text) else ""
    if "declare" in statement.words or 0 < len(signs) < 3 or says_nothing(text) or any(_is_the_word(text, shape) for shape in (SECRET, USER)) or about.is_of_a_program(text, around, statement):
        return True
    if around.call in _PLACES or around.named in about.FORMATS | about.FORMULAS | about.RUNS | {"pattern"}:
        return True
    return text.startswith("=") or about.is_path(text) or about.is_sql(text) or about.STRONG.search(text) is not None


def is_secret(text: str, around: Around, statement: Statement, asked: set[str]) -> bool:
    """A password without a doubt: it opens something, or it is given to a password or compared with one."""
    if not text.strip():
        return False
    if around.call in _PROTECTS or (around.call in _OPENS and around.place >= 1 and not around.named):
        return True
    return _is_sure(text, around, statement, SECRET) or (statement.first == "case" and "secret" in asked)


def suspicion(text: str, around: Around, statement: Statement, asked: set[str]) -> str:
    """secret, user, message for a text that only stands beside one of them, or nothing. asked says what the Select Case around it compares."""
    if not text.strip():
        return ""
    if is_secret(text, around, statement, asked):
        return "secret"
    secret = _speaks(statement, text, SECRET) or _UNLOCKS.search(in_words(around.call) or around.call) is not None
    user = (statement.first == "case" and "user" in asked) or _is_sure(text, around, statement, USER)
    if not user and _is_something_else(text, around, statement):
        return ""
    if not user and (secret or _speaks(statement, text, USER, _ADMIN)):
        joined = "&" in {around.before, around.after} and not _asks(statement)  # "Hello " & strUser
        if joined or {around.call, around.named} & _TELLS or statement.first in {"debug", "print"} or (not secret and len(text.split()) > 3):
            return "message"
    if secret:
        return "secret"
    if user or _speaks(statement, text, USER, _ADMIN):
        return "user"
    return "message" if SECRET.search(text) and re.search(r"\s(?=\S*[^\W\d_])\S*(?:\d|[!-/]\w)", text) else ""  # "The password is maple7"


def is_everywhere(text: str) -> bool:
    """Whether a password counts wherever it stands. "Yes" would be hidden in every other line too."""
    return len(text) > 2 and not all_ordinary(text)


def users(text: str) -> list[str]:
    return [name for part in _SPLIT.findall(text) if (name := part.strip(" *?"))]


def each_user(text: str, label: Callable[[str], str]) -> str:
    """"ovass;jdoe" are two users, and "OVASS*" is one with a star behind it."""
    def change(found: re.Match) -> str:
        name = found[0].strip(" *?")
        return found[0].replace(name, label(name)) if any(c.isalnum() for c in name) else found[0]

    return _SPLIT.sub(change, text)


def asked(statement: Statement) -> set[str]:
    """What a Select Case compares."""
    return {kind for kind, shape in (("user", USER), ("secret", SECRET)) if _speaks(statement, "", shape)}


# --- values behind a name, in one text ------------------------------------------------------------------------------------

_KEY = r"(?P<user>user(?:_?(?:name|id))?|uid|usr|login|utilisateur|usager)|pass(?:word|wd|phrase|code)?|pwd|mdp|mot_?de_?passe|(?:access_?|api_?|client_?|auth_?|refresh_?)?(?:key|token|secret)|pin|sig"
_KEYED = re.compile(
    rf"(?<![^\W_])(?:{_KEY})(?:[\"']?\s*=\s*(?P<quote>[\"']?)|[\"']\s*:\s*[\"']|\s*>)(?P<v>(?<=[\"'])[^\"'\r\n]+(?=[\"'])|(?<=>)[^<\r\n]+|[^\s&;,\"'<>]+)|(?<![^\W_])(?:pass(?:word|wd|code)|pwd|mdp|pin)\s*:\s*(?P<told>(?=\S*[^\W\d_])(?=\S*[\d!@#$%*])\S+)", re.I
)


# @password and {0} are places that the program fills in.
_PLACE = re.compile(r"[@:?]\w*|%\w*%?|[({\[].*|[?=:.…)}\]]+")


def without_keyed(text: str, hide: Callable[[str, str], str]) -> str:
    """?user=jdoe&pwd=maple7, {"password": "maple7"} and <password>maple7</password>. hide gets the kind and the value."""
    def change(found: re.Match) -> str:
        group = "told" if found["told"] else "v"
        value = found[group]
        if _PLACE.fullmatch(value) or not any(c.isalnum() for c in value) and (found["user"] or len(value) < 2):
            return found[0]
        at = found.start(group) - found.start()
        return found[0][:at] + hide("user" if found["user"] else "secret", value) + found[0][at + len(value) :]

    return _KEYED.sub(change, text)


# --- other ways to write a text -----------------------------------------------------------------------------------------------

_ESCAPED = re.compile(r"''|&&|&#?\w{1,30};|%[0-9A-Fa-f]{2}|\\u[0-9A-Fa-f]{4}|\\x[0-9A-Fa-f]{2}|\\['\"/&]")


def _undone(text: str, page: str) -> str:
    text = text.replace("''", "'").replace("&&", "&")
    text = re.sub(r"\\u([0-9A-Fa-f]{4})|\\x([0-9A-Fa-f]{2})", lambda m: chr(int(m[1] or m[2], 16)), text)
    text = re.sub(r"\\(['\"/&])", r"\1", text)
    return unquote(html.unescape(text), page, "replace")


def readings(text: str) -> Iterator[str]:
    """What a database, a page or an address makes of a text: O''Neil is O'Neil there, and Bor%C3%A9al is Boréal."""
    if not _ESCAPED.search(text):
        return
    seen = {text}
    for page in ("utf-8", "cp1252"):
        now = text
        for _ in range(3):  # an escaped text can be escaped again
            now = _undone(now, page)
            for way in (now, now.replace("+", " ")):
                if way not in seen:
                    seen.add(way)
                    yield way
