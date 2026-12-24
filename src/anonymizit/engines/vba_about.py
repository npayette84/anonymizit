"""What a text, a number or a date in a macro is there for: a password, a path, a place in a sheet, a colour, an amount.

Nothing here knows the names that have to go. vba_clean.py asks, and decides.
"""

from __future__ import annotations

import random
import re
from collections.abc import Iterable
from decimal import Decimal

from ..sheets import words
from ..spelling import in_words
from . import vba
from .format_words import FORMAT_ADDRESSES
from .vba_code import Around, Statement, value_of
from .vba_words import ENVIRONMENT, LIBRARIES, PROGRAMS, TECHNICAL, is_program_word

# --- what the words around a text say about it ---------------------------------------------------------------

SECRET = re.compile(r"pass(?:word|wd|phrase|code)|pwd|mot_?de_?passe|mdp|secret|token|api_?key|cle_?api|credential|(?<![a-z])(?:str|s|c|k)?_?pw(?![a-z])|(?<![a-z])pin(?![a-z])", re.I)
USER = re.compile(r"user_?(?:name|id)|utilisateur|usager|login|logon|logged|(?<![a-z])(?:str|s|c|g)?(?:user|uid)(?![a-z])", re.I)
_QUESTIONS = {"if", "elseif", "#", "while", "do", "loop", "case", "debug"}
HEADERS = {"leftheader", "centerheader", "rightheader", "leftfooter", "centerfooter", "rightfooter"}
_PROTECTS = {"protect", "unprotect", "protectsharing", "unprotectsharing"}
_OPENS = {"open", "opentext", "saveas", "opendatabase", "opencurrentdatabase", "mapnetworkdrive"}  # behind the file stand a user and a password
RUNS = {"run", "ontime", "onkey", "onaction", "onrepeat", "onundo", "callbyname", "macro", "macrooptions", "onsheetactivate", "onsheetdeactivate", "onentry", "oncalculate", "ondoubleclick", "onwindow", "ondata"}
RANGES = {"range", "names", "goto", "evaluate", "union", "intersect", "columns", "rows", "cells", "xvalues", "values", "refersto", "referstolocal", "referstor1c1", "source", "sourcedata", "rowsource", "controlsource", "linkedcell",
    "listfillrange", "printarea", "printtitlerows", "printtitlecolumns", "subaddress", "reference", "setsourcedata", "destination", "criteriarange", "copytorange", "consolidate", "inputrange"}
FORMULAS = {"formula", "formula2", "formulalocal", "formular1c1", "formula2r1c1", "formulaarray", "formula1", "formula2local", "formular1c1local"}
FORMATS = {"format", "numberformat", "numberformatlocal", "displayformat", "formatdatetime", "formatnumber"}
_KEYS = {"sendkeys", "onkey"}

ADDRESS = re.compile(r"\$?[A-Z]{0,3}\$?\d{0,7}(?:\s{0,3}[:,]\s{0,3}\$?[A-Z]{0,3}\$?\d{0,7}){0,200}", re.I)
_MONEY_LIKE = re.compile(r"[A-Z]{0,3}\$\d.*", re.I)  # US$500 is a cell too, but rarely
ELSEWHERE = re.compile(r"\[[^\[\]]{1,260}\][\w .]{0,60}'?!")  # [Budget.xlsx]Sheet1!
FORMAT = re.compile(r"(?:\[[^\]\"]{1,20}\]|[#0?.,%$€£ ()/:;_*+@&<>\\-]|[ymdhsaepYMDHSAEP]|General|Standard)+")
_SCHEMA = re.compile(r"https?://schemas\.(?:microsoft\.com|openxmlformats\.org|xmlsoap\.org)/[\w./-]*", re.I)
_LIBRARY_ID = re.compile(r"(?:new:)?\{([0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12})\}", re.I)
_DATA_OBJECT = "1C3B4210-F441-11CE-B9EA-00AA006B1A69"

_ENDING = (
    r"(?:xl(?:s|sx|sm|sb|a|am|t|tx|tm)|csv|txt|pdf|docx?|docm|dotx?|pptx?|pptm|pps|mdb|accdb|xml|xsd|xslt?|json|dll|exe|bat|cmd|ps1|vbs|js|zip|7z|rar|html?|mht|jpe?g|png|gif|bmp|tiff?|ico|wmf|emf|ini|cfg|config|log|dat|db|sql|bas|cls|frm|eml|msg|ics|vcf|rtf|odc|dsn|udl|iqy|lnk|tmp|prn|bak|lck|xps|one|vsdx?|mpp)"
)
FILE = re.compile(rf"(?P<stem>[^\\/:*?\"<>|\r\n]{{0,200}}?)(?P<end>\.{_ENDING})", re.I)
FILE_INSIDE = re.compile(rf"(?<![\w.-])[^\W_][\w-]{{0,100}}\.{_ENDING}(?![\w.])", re.I)
_PATTERN_SIGNS = re.compile(r"(?:\\(?:[dwsbDWSBnrt](?![A-Za-z])|[^\w\s\\])|[^\\])*")  # "^\d{3}-\w+$" is no path
_UNIX_PATH = re.compile(r"(?:~|\.\.?)?/[^\s/][^\r\n]*/[^\r\n]*|/(?:Users|home|Volumes|mnt|srv)/.*", re.I)

STRONG = re.compile(r"(?:data source|initial catalog|user id|uid|password|pwd|provider|driver|dbq|dsn|database|server)\s*=", re.I)
HARMLESS_KEYS = re.compile(
    r"provider|driver|extended properties|integrated security|persist security info|trusted_connection|mode|hdr|imex|jet oledb:(?!database password).*|(?:ace )?oledb:(?!database password).*|connect(?:ion)? timeout|encrypt|trustservercertificate"
    r"|driverid|maxbuffersize|pagetimeout|fil|readonly|exclusive|language|option|multipleactiveresultsets|maxscanrows|characterset|fmt|firstrowhasnames", re.I,
)
SQL = re.compile(r"\s*(?:select|insert into|update|delete from|exec|execute|create table|drop table|truncate table|alter table|merge|from|where|and|or|order by|group by|inner join|left join|join|on|set|values|having|union)\b.*(?:=|<|>|\bfrom\b|\bset\b|\blike\b|\bin\b|\bby\b|\()", re.I | re.S)
# A long row of letters and digits: a key, a file as text, something scrambled.
OPAQUE = re.compile(r"(?<![\w+/=-])(?:(?=[A-Za-z+/=_-]{0,60}\d)[A-Za-z0-9+/=_-]{20,}|[A-Za-z0-9+/=]{45,})")


_LIKE_CODE = re.compile(r"=|\w\(|\"|\w\.\w+\.\w|^\s*(?:dim|set|if|end|next|for|sub|function|call|else|with|loop|do|exit|on error|option)\b", re.I)


def prose(comment: str) -> str:
    """A comment as the finder reads it. Code that somebody switched off is no sentence, and words of a program are no names."""
    text = re.sub(r"^\s*(?:'+|rem\b)", "", comment.replace(" _\n", " "), flags=re.I).strip()
    if _LIKE_CODE.search(text):
        return ""
    return re.sub(r"[^\W\d]\w*", lambda m: m[0].lower() if is_program_word(m[0]) else m[0], text)


def is_address(text: str, around: Around) -> bool:
    """A1, $B$2:$D$9 or 5:9. "$5,000" and "US$500" are none, unless they stand in Range()."""
    text = text.strip()
    if not ADDRESS.fullmatch(text) or not all(any(c.isalpha() or c == ":" for c in part) for part in text.split(",")):
        return False
    in_range = {around.call, around.named} & RANGES
    return bool(in_range or ":" in text or ("$" in text and not _MONEY_LIKE.fullmatch(text)) or re.fullmatch(r"[A-Za-z]{1,2}\d{0,3}", text))


def is_formula(text: str, around: Around) -> bool:
    """=B2*1.15, Total in Range("Total"), or Sheet1!B2."""
    return bool({around.call, around.named} & (RANGES | FORMULAS) or (text.startswith("=") and len(text) > 1) or re.match(r"'?[^'!]{1,60}'?!\$?[A-Z]{1,3}\$?\d", text, re.I))


def in_format(around: Around) -> bool:
    return bool({around.call, around.named} & FORMATS)


def is_sql(text: str) -> bool:
    """A question to a database. Its own words are no names, and what it looks for stands in single quotes."""
    return SQL.match(text) is not None


def is_format(text: str, around: Around) -> bool:
    """"#,##0.00" and "yyyy-mm-dd" say how a number looks."""
    return bool(FORMAT.fullmatch(text)) and bool(in_format(around) or not any(c.isalpha() for c in text) or re.fullmatch(r"[ymdhsYMDHS :/.,-]+", text))


def is_path(text: str) -> bool:
    if "://" in text or "\n" in text or "\r" in text:
        return False
    if "\\" in text and (not _PATTERN_SIGNS.fullmatch(text) or re.match(r"[A-Za-z]:\\|\\\\", text)):
        return True
    return bool(FILE.fullmatch(text) or _UNIX_PATH.fullmatch(text))


def is_secret(text: str, around: Around, statement: Statement, asked: set[str]) -> bool:
    """A password. asked says what the Select Case around a statement compares."""
    if around.call in _PROTECTS or (around.call in _OPENS and around.place >= 1 and not around.named) or (around.named and SECRET.search(around.named)):
        return True
    if statement.first == "case":
        return "secret" in asked
    if around.before not in {"=", "<>"}:
        return False
    spoken = any(map(SECRET.search, statement.words)) or any(t.kind == "string" and SECRET.search(t.text) and value_of(t.text) != text for t in statement.tokens)
    return spoken and not SECRET.search(text)


def is_user(around: Around, statement: Statement, asked: set[str]) -> bool:
    """The name of whoever may start a macro."""
    if statement.first == "case":
        return "user" in asked
    if around.before not in {"=", "<>"} and around.after not in {"=", "<>"}:
        return False
    if statement.first not in _QUESTIONS:  # gUser = "x", and not Label = "Hello " & gUser
        return USER.search(around.named) is not None or around.named == "environ"
    return any(map(USER.search, statement.words)) or any(t.kind == "string" and USER.search(t.text) for t in statement.tokens)


def is_of_a_program(text: str, around: Around, statement: Statement) -> bool:
    """Words of a program, which it has to get as they are."""
    small = text.casefold()
    if "declare" in statement.words:
        library = next((value_of(statement.tokens[i].text) for i, a in statement.around.items() if a.before == "lib"), "")
        return LIBRARIES.fullmatch(library) is not None
    if PROGRAMS.fullmatch(text) and ("." in text or around.call in {"createobject", "getobject"}):
        return True
    if around.call == "environ" and small.rstrip("$") in ENVIRONMENT:
        return True
    if around.call in _KEYS and around.place == 0 and not re.search(r"[A-Za-z]{4}", re.sub(r"\{[^}]*\}", "", text)):
        return True
    if text in FORMAT_ADDRESSES or _SCHEMA.fullmatch(text) or small.startswith("winmgmts:") and len(text) < 80:
        return True
    found = _LIBRARY_ID.fullmatch(text)
    if found and (found[1].upper() == _DATA_OBJECT or found[1].upper() in vba.LIBRARIES):
        return True
    return TECHNICAL.fullmatch(text) is not None


def spelling(statement: Statement) -> list[str]:
    return [token.text.replace("_", " ") for token in statement.tokens if token.kind == "word"]


def is_birth(statement: Statement) -> bool:
    return any(words.says(words.BIRTH, (in_words(word) or word).casefold()) for word in spelling(statement))


# --- numbers ---------------------------------------------------------------------------------------------------------

# What these take is a row, a place, a colour or a size.
_ROWS = set("cells offset resize rows columns areas splitrow splitcolumn scrollrow scrollcolumn rowheight columnwidth sleep wait startrow firstrow".split())
_COUNTS = set(
    """item sheets worksheets workbooks chr chrw chrb rgb left right mid space string instr instrrev ubound lbound dateserial timeserial weekday fields controls hex oct listcolumns listrows chartobjects shapes seriescollection points axes
    tab spc qbcolor loadpicture getsystemmetrics colorindex column row width height top bottom size color backcolor forecolor bordercolor patterncolor themecolor tintandshade zoom weight interval commandtimeout connectiontimeout calculation
    cursortype locktype cursorlocation windowstate leftmargin rightmargin topmargin bottommargin headermargin footermargin indentlevel orientation horizontalalignment verticalalignment schemacolor transparency rowcount columncount listindex
    sheetsinnewworkbook maxiterations firstpagenumber fittopageswide fittopagestall increment smallchange largechange charset fieldinfo origin fileformat pagesize cachesize datatype linestyle style type placement papersize status readystate addpicture addshape addtextbox addchart addchart2 addline addlabel addformcontrol""".casefold().split()
)
_SIZES = set("columnwidth rowheight width height left top size zoom leftmargin rightmargin topmargin bottommargin headermargin footermargin transparency tintandshade weight indentlevel".split())
_COUNTS_AT = {"round": {1}, "roundup": {1}, "rounddown": {1}, "msgbox": {1, 3, 4}, "inputbox": {3, 4, 5, 6, 7}, "choose": {0}, "autofilter": {0}, "dateadd": {1}, "strconv": {1, 2}, "split": {2, 3}, "seek": {0, 1}, "shellexecute": {5}}
# A name made of these words alone counts something in the macro: MAX_ROWS, FontSize. EmployeeCount and TOTAL do not.
_MEASURES = set(
    """rows row cols col columns column ligne lignes colonne colonnes idx index width height largeur hauteur size timeout delay wait pause zoom font margin retries retry loop loops page pages step steps port version color colour couleur
    offset buffer chunk ms seconds minutes millis""".split()
)
_BESIDE = set("max min nb num no last first start end cur current header title count counter compteur pos position mode len length derniere premiere lng int long of the".split())
_DAYS = re.compile(r"year|annee|année|date|month|mois|exercice|fiscal|(?<![a-z])fy(?![a-z])|period|day|jour|quarter|trimestre", re.I)
_ERRORS = {"err", "vbobjecterror", "erl"}
_JUMPS = {"goto", "gosub", "resume"}
_UNITS = {100, 12, 24, 60, 360, 365, 366, 1000, 1024, 1440, 3600, 86_400, 1_000_000, 604_800}  # behind * or / they turn one unit into another
_LIMITS = {255, 1023, 16_383, 16_384, 32_767, 32_768, 65_535, 65_536, 1_048_575, 1_048_576, 16_777_215, 2_147_483_647, *(1 << n for n in range(7, 17))}
_FACTORS = {Decimal(n) for n in ("3.14", "3.1416", "3.14159", "3.14159265", "3.14159265358979", "2.54", "25.4", "2.718", "2.71828", "365.25", "2.2046", "28.35", "30.48", "30.4375")}
_LONGEST_ROW = 1_048_576
_TYPES = (32_767, 2_147_483_647)  # Integer and Long: a number that grows past these stops the macro


def line_up(numbers: Iterable[Decimal], fixed: dict[Decimal, Decimal], chance: random.Random) -> dict[Decimal, Decimal]:
    """Other numbers in the same order, so that Case Is < 50000 still comes before Case Is < 90000.

    fixed holds the numbers that also stand in a cell, and what that cell says now. The others find their place between them.
    """
    old = sorted(set(numbers) - set(fixed))
    held: list[tuple[Decimal, Decimal]] = []
    for number in sorted(fixed):
        if not held or fixed[number] > held[-1][1]:
            held.append((number, fixed[number]))
    grow = chance.uniform(1.15, 1.6) if chance.random() < 0.5 else chance.uniform(0.6, 0.87)
    for scale in (grow, chance.uniform(0.6, 0.87)):
        out = _between(old, held, scale, chance)
        if all(b > 0 and all(a > limit or b <= limit for limit in _TYPES) for a, b in out.items()):
            break
    return out


def _between(old: list[Decimal], held: list[tuple[Decimal, Decimal]], scale: float, chance: random.Random) -> dict[Decimal, Decimal]:
    out: dict[Decimal, Decimal] = {}
    ends = [(0.0, 0.0), *((float(a), float(b)) for a, b in held)]
    at = 0
    for number in old:
        while at + 1 < len(ends) and ends[at + 1][0] < number:
            at += 1
        low, new_low = ends[at]
        if at + 1 < len(ends):
            high, new_high = ends[at + 1]
            share = (float(number) - low) / (high - low)
            share = share ** chance.uniform(0.8, 1.2) if low else min(share * chance.choice((chance.uniform(0.75, 0.92), chance.uniform(1.08, 1.3))), (1 + share) / 2)
            new = new_low + (new_high - new_low) * share
        else:
            new = new_low + (float(number) - low) * scale
        ends.insert(at + 1, (float(number), new))
        whole = number.normalize()
        grain = Decimal(1).scaleb(max(min(whole.as_tuple().exponent, whole.adjusted() - 1), -4))
        rounded = (Decimal(repr(new)) / grain).to_integral_value() * grain
        if rounded == number or rounded <= 0:
            rounded = number + grain if new > number else max(number - grain, grain)
        out[number] = rounded
        scale *= chance.uniform(0.97, 1.03)
    return out


def plain(value: Decimal) -> str:
    text = format(value, "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def is_count(value: Decimal, around: Around, statement: Statement, name: str) -> bool:
    """Rows, columns, colours, sizes, steps of a loop: how the macro works, and not what it works with. name is the variable that gets the number."""
    if value != int(value) or value > 0xFFFFFF:
        return around.named in _SIZES and value < 2_000
    if around.named.endswith("color"):
        return True
    if value > _LONGEST_ROW:
        return False
    first = statement.first
    if around.before in _JUMPS or first in {"for", "option", "declare", "on", "attribute"} or statement.words & _ERRORS or around.call == "raise" or (not around.before and statement.tokens and first == plain(value)):
        return True
    if around.before == "*" and {"string", "as"} <= statement.words:
        return True  # Dim x As String * 200
    if "const" in statement.words and re.match(r"(?:xl|vb|mso|ol|wd|pp|cdo)[A-Z]", name):
        return True
    if around.before == "#" or {around.call, around.named} & _ROWS or around.place in _COUNTS_AT.get(around.call, ()):
        return True
    if value < 2_000 and {around.call, around.named} & _COUNTS:
        return True
    pieces = {piece.casefold() for piece in (in_words(name) or name).replace("_", " ").split()}
    return bool(pieces & _MEASURES) and pieces <= _MEASURES | _BESIDE


def is_money(name: str) -> bool:
    """HOURLY_RATE = 85 is an amount, however small."""
    return words.says(words.MONEY, " ".join((in_words(name) or name).replace("_", " ").casefold().split()))


def says_little(value: Decimal, around: Around, statement: Statement, name: str) -> bool:
    """A number that stays, although it is no plain count: a rate, a limit of Excel, a year."""
    if value != int(value):
        return value < 2 or value in _FACTORS  # a rate, like the rates in the cells
    if value in _LIMITS or (int(value) in _UNITS and {around.before, around.after} & {"*", "/", "\\", "mod"}):
        return True
    if around.before == "-" and 4100 <= value <= 4200:
        return True  # xlCenter and its like, written as numbers
    if 1900 <= value <= 2100:
        text = " ".join(spelling(statement))
        return bool(_DAYS.search(text)) or not words.says(words.MONEY, (in_words(text) or text).casefold())
    return False
