"""Which details somebody chose to keep.

What a pattern calls an amount or a number can also be somebody's account or badge. That does not matter while everything goes.
Here it does: a detail only stays when it is plainly of a kind that was chosen. When in doubt it goes.
"""

from __future__ import annotations

import re
from dataclasses import replace

from ..settings import KEEP
from . import patterns
from .base import Span, merge
from .patterns import _CUR, _ISO, MONTHS, SP

# Not in KEEP, so these only stay when all details do.
PERSONAL, UNCLEAR = "personal", "unclear"
_DATE_WITH_A_DAY = re.compile(rf"(?<!\d)\d{{1,2}}(?:st|nd|rd|th|er)?(?:{SP}(?:day{SP})?(?:of{SP})?|[-./])(?:{MONTHS})|\b(?:{MONTHS}){SP}\d{{1,2}}(?!\d)", re.I)
# "4, mars 2024" and two spaces: the day stands a little apart.
_A_DAY_BEFORE = re.compile(r"(?<!\d)\d{1,2}(?:st|nd|rd|th|er)?[\s.,/-]{0,4}(?:of\s+|de\s+)?$")
_IN_ONE_WORD = re.compile(r"[QTHS][1-4]\d\d")  # Q324, but also room S214
_PERIOD = re.compile(r"(?:1[6-9]|20)\d\d(?:\s?[-–/]\s?(?:(?:1[6-9]|20)?\d\d))?|[QTHS][1-4][-\s](?:19|20)\d\d|(?:mid|early|late|mi|fin|début)-(?:19|20)\d\d", re.I)
_NUMBER_SIGN = r"(?:\W*\b(?:numbers?|num[ée]ros?|nos?|n|id|code)\b)*"
_LIST = r"(?:[\W_]*[\w/-]*\d[\w/-]*[\s,;&]+(?:(?:and|et|or|ou)\s+)?)*"  # "invoices 88412, 88413 and 88414"
# What stands right before a code and says that it belongs to a deal and not to a person.
_DEAL = (
    r"\b(?:contracts?|agreements?|invoices?|orders?|p\.?o|cases?|files?|claims?|projects?|quotes?|tickets?|ref(?:erence)?s?|transactions?|matters?"
    r"|contrats?|ententes?|factures?|commandes?|dossiers?|projets?|soumissions?|r[ée]f(?:[ée]rence)?s?)\b"
)
_CALLED_A_DEAL = re.compile(_DEAL + r"\W*$", re.I)  # "Invoice", before "ID 88412"
_BUSINESS = re.compile(_DEAL + _NUMBER_SIGN + r"[\s.:#°º-]*" + _LIST + "$", re.I)
_OVER_DEALS = re.compile(_DEAL, re.I)
_HEAD_OF_DEALS = re.compile(r"\s*(?:(?:purchase|work|sales|service|change|original|master|main|our|your|bons? de|notre|votre)\s+)?" + _DEAL + r"[^\w#]*(?P<sign>(?:numbers?|num[ée]ros?|nos?|n|id|code|#)\W*)?|(?P<first>numbers?|num[ée]ros?|nos?|n|id|code|#)\W*(?:(?:de|du|d|of|the|la|l)\b\W*)*" + _DEAL + r"\W*", re.I)
# "Employee file 48213" is about somebody, and "the client's invoice 88412" about a deal.
_FILE_OF_SOMEBODY = re.compile(
    r"\b(?:dossiers?\s+(?:m[ée]dica(?:l|ux)|rh|personnels?)|(?:patient|employee|student|member|staff|personnel|personal|hr|immigration|permit|medical|health|insurance|tax|inmate|resident|user|customer|client)(?:s|['’]s?|s['’])?[\s|]+(?:files?|records?|cases?|claims?|ref(?:erence)?s?))\b[^.!?]*$", re.I
)
_OVER_FILES = re.compile(r"\b(?:cases?|files?|claims?|ref(?:erence)?s?|tickets?|matters?|dossiers?|r[ée]f(?:[ée]rence)?s?)\b", re.I)
# Beside "File no." in a row of headings, these say that every file is about one person.
_ABOUT_SOMEBODY = re.compile(
    r"\b(?:patients?|employees?|employ[ée]e?s?|students?|[ée]tudiante?s?|[ée]l[èe]ves?|members?|membres?|staff|personnel|people|persons?|personnes?|residents?|r[ée]sidente?s?|inmates?|d[ée]tenue?s?|users?|usagers?|customers?|clients?|clientes?"
    r"|applicants?|candidates?|candidate?s?|tenants?|locataires?|insured|assur[ée]e?s?|claimants?|beneficiar(?:y|ies)|b[ée]n[ée]ficiaires?|subscribers?|abonn[ée]e?s?|participante?s?)\b"
    r"|^\W*(?:(?:full|first|last|middle|family|given)\s+)?names?\W*$|\bsurnames?\b|^\W*noms?(?:\s+(?:complet|de famille))?\W*$|\bpr[ée]noms?\b", re.I
)
_STARTS_LIKE_ONE = re.compile(r"(?:INV|FACT?|P\.?O\.?|CTR|CONTRAT|CONTRACT|PROJ?|PRJ|RFP|RFQ|RFI|SOW|QUOTE|DEVIS)[-/ ]?\d", re.I)
_LETTERS_THAT_SAY_LITTLE = {"proj", "fact", "contrat", "contract", "quote", "devis"}
# Words that say whose number it is, before it or above its column.
_PERSONAL = (
    r"\b(?:sin|nas|ssn|personnel|workers?|empl|medical record|dossiers? m[ée]dica(?:l|ux)|nip|pin|tax|fiscal|sociale?|insurance|assurances?|insured|assur[ée]e?s?|health|sant[ée]|maladie|ramq|mrn|passe?ports?|passwords?|passcodes?|mots? de passe|mdp|pwd|cvv|cvc|visa|mastercard|amex|accounts?|acct|a/c|cpte|comptes?|bank(?:ing)?|banque|bancaire|routing|transit|sort code|iban|swift|employees?(?:['’]s)?|employ[ée]e?s?|emp|staff|payroll|paie|crew"
    r"|badges?|folios?|certificat(?:e|s|es)?|registration|cardholders?|memberships?|vendors?|clients?|customers?|members?|membres?|patients?|students?|[ée]tudiante?s?|users?|usernames?|usagers?|utilisat(?:eur|rice)s?|login|drivers?|residents?|r[ée]sidente?s?|participante?s?|subscribers?|abonn[ée]e?s?|beneficiar(?:y|ies)|b[ée]n[ée]ficiaires?|applicants?|tenants?|locataires?|loans?|pr[êe]ts?|matricules?|permits?|permis|licen[cs]es?|plates?|plaques?|vin|serial|s[ée]rie|police|policy|cards?|cartes?"
    r"|poste|ext(?:ension)?|phones?|tel|t[ée]l[ée]phones?|fax|mobile|cell|room|salle|suite|local|apt|unit|code|id|identifiant)\b"
)
_ABOVE = re.compile(_PERSONAL, re.I)
# Headings and names in macros that can only stand for the number of somebody. "Payroll" and "Clients" can also head amounts and counts.
_IDENTIFIES = re.compile(
    r"\b(?:sin|nas|ssn|nip|pin|ramq|mrn|iban|acct|badge|matricule|passe?port|password|social insurance|assurance sociale|assurance maladie|health card|driver'?s? licen[cs]e)\b"
    r"|" + _PERSONAL + r"\W*(?:numbers?|num[ée]ros?|nos?|id|code|#)(?!\w)|\b(?:numbers?|num[ée]ros?|nos?|id|code)\b\W*(?:(?:de|du|d|of|the|la|l)\b\W*)*" + _PERSONAL, re.I
)
# A day of birth points to one person, whatever stays.
_BIRTH = r"\b(?:born|birth|birthday|birthdate|d\.?o\.?b|ddn|née?s?|naissance)\b"
_BORN = re.compile(_BIRTH + r"[^.!?\d]{0,60}$", re.I)
_UNDER_BIRTH = re.compile(_BIRTH, re.I)
_SHORT_TITLE = re.compile(r"\b(Mrs?|Ms|Dre?|Mmes?|Mlles?|Me|[A-Z])\.(?!\w)")
_RIGHT_BEFORE = re.compile(_PERSONAL + _NUMBER_SIGN + r"(?:\W*\b(?:is|was|est|of|de)\b)*[\W_]*" + _LIST + "$", re.I)
# "Badge of Paul is", "Card ending in"
_NEAR_BEFORE = re.compile(_PERSONAL + r"(?:[^\w.!?]+[^\W\d_][\w'’]*){0,4}[^\w.!?]*" + _LIST + "$", re.I)
_COUNTS = (patterns.TELLING, patterns.TELLING_WORDS)
_COUNTED_BEFORE = re.compile(r"\b(?:(?:headcount|effectifs?)(?: of| de)?|(?:employees|staff|employés) ?:|number of (?:employees|staff|people)|nombre d['’e] ?(?:employés|personnes))\W*$", re.I)
_COUNTED_AFTER = re.compile(r"\s(?:active |new )?(?:users|patients|FTEs?|utilisateurs|ETP)\b", re.I)


def _possible_day(value: str) -> bool:
    """20-45-67 has the shape of a day, and is a sort code."""
    numbers = [int(n) for n in re.findall(r"\d+", value)]
    small = sorted(n for n in numbers if n <= 31)
    return len(numbers) == 3 and len(small) >= 2 and 0 < small[0] <= 12


def _setting(span: Span, text: str, context: str) -> str:
    """The names in KEEP that all have to be chosen before this detail stays."""
    value, digits = span.value, sum(c.isdigit() for c in span.value)
    # A form has "Employee no.:", a tab and the number. Anything else before a tab or a line break is another thing.
    before = re.sub(r"\s*[\n\r\t]\s*$", " ", text[max(0, span.start - 80) : span.start])
    before = _SHORT_TITLE.sub(r"\1", _spelled(re.split(r"[\n\r\t\ufffc]", before)[-1]))
    # A short number can be anything: "the client bought 12 chairs". A longer one behind such a word is somebody's.
    # In "the client's invoice 88412" the nearest word counts.
    business = bool(_BUSINESS.search(before)) and not _FILE_OF_SOMEBODY.search(before)
    personal = is_personal(context) or (not business and bool(_RIGHT_BEFORE.search(before) or (digits >= 4 and _NEAR_BEFORE.search(before))))
    business = business or (not personal and bool(_OVER_DEALS.search(context)))
    if span.kind == "PERCENT":
        return "percentages"
    if span.kind == "AMOUNT":
        if span.priority < 50:  # only a guess, from a word like "payment" in the same line
            return PERSONAL if personal else "amounts+numbers"
        plain_number = re.search(r"(?<![\d.,])\d{4,}(?![\d]|[.,]\d)", value)  # 1234567 CAD, and not 5,000 CAD
        if personal and plain_number and _RIGHT_BEFORE.search(before):
            return PERSONAL
        second = re.search(r"\d\D*(?:\s(?:to|and|à|et)\s|\s?[-–]\s?)\D*(\d+)(?![\d]|[.,\s]\d)", value)  # "$500 and 88412 is the file"
        currencies = len(re.findall(rf"{_CUR}|\b{_ISO}\b|\b(?:dollars?|euros?|pounds?)\b", value))
        unclear = re.search(rf"\s(?:{_CUR}|{_ISO})$", value) and re.match(r"\s?\d", text[span.end :])  # "88412 $ 5,000"
        return UNCLEAR if unclear or (second and currencies < 2 and len(second[1]) > 3) else "amounts"
    if span.kind == "DATE":
        # "Client: March 4, 2024" is a day, and "Badge 1955" is a badge.
        personal = (personal and not re.search(rf"\b(?:{MONTHS})", value, re.I)) or bool(_BORN.search(before) or _UNDER_BIRTH.search(_spelled(context)))
        if personal or _IN_ONE_WORD.fullmatch(value):
            return PERSONAL if personal else UNCLEAR
        if re.fullmatch(r"\d{1,4}([-./])\d{1,2}\1\d{1,4}", value):
            return "dates" if _possible_day(value) else UNCLEAR
        return "dates" if _DATE_WITH_A_DAY.search(value) or _A_DAY_BEFORE.search(before) else "periods"
    if not personal and (not business or re.fullmatch(r"(?:19|20)\d\d", value)) and (_PERIOD.fullmatch(value) or (span.kind == "REFERENCE" and patterns.DATE.fullmatch(value))):
        return "periods"  # since 2019, 2023-2024, FY2025-26
    if span.kind == "REFERENCE":
        if personal or (is_personal(value) and not _CALLED_A_DEAL.search(before)):  # EMP-48213
            return PERSONAL
        if re.fullmatch(r"\d{3}-\d{4}", value):  # as likely a phone number
            return UNCLEAR
        letters = [word for word in re.findall(r"[^\W\d_]{4,}", value) if word.casefold() not in _LETTERS_THAT_SAY_LITTLE]
        # "Tremblay-2024", "jsmith42" and "AB123456" can be anybody's.
        return "references" if not letters and (business or _STARTS_LIKE_ONE.match(value)) else UNCLEAR
    if personal and _RIGHT_BEFORE.search(before) and not (digits <= 3 and _COUNTED_BEFORE.search(before)):
        return PERSONAL
    if any(pattern.fullmatch(value) for pattern in _COUNTS) or _COUNTED_BEFORE.search(before) or _COUNTED_AFTER.match(text, span.end) or any(m.start("v") == span.start for m in patterns.TEAM_OF.finditer(text, max(0, span.start - 40), span.end + 1)):
        return "counts"
    if personal:
        return PERSONAL
    if business and digits >= 3:
        return "references"
    # "1234 5678 9012" is found in three pieces.
    around = re.search(r"[\d \u00a0-]*$", text[max(0, span.start - 20) : span.start])[0] + value + re.match(r"[\d \u00a0-]*", text[span.end : span.end + 20])[0]
    return "numbers" if sum(c.isdigit() for c in around) < 7 else UNCLEAR


def _apart(span: Span, text: str) -> Span:
    """In "Invoice 88412 $5,000" and "Badge 48213 CAD $5,000" the currency belongs to the second number, and the first one is no amount."""
    if span.kind == "AMOUNT" and span.value[:1].isdigit():
        sign = re.search(rf"\s(?P<sign>{_CUR}|{_ISO}(?:{SP}?{_CUR})?)$", span.value)
        if sign and re.match(rf"\d|{SP}?{_CUR}{SP}?\d", text[span.end :]):
            again = patterns.AMOUNT.match(text, span.start + sign.start("sign"))
            if again:
                return replace(span, start=again.start(), end=again.end(), value=again.group())
    return span


def _spelled(text: str) -> str:
    """Employee_ID and EmployeeID are read as Employee ID."""
    return re.sub(r"_|(?<=[a-zà-ÿ])(?=[A-Z])", " ", text)


def is_personal(head: str) -> bool:
    """Whether numbers under this heading belong to somebody: "SIN", "Bank account"."""
    return bool(_ABOVE.search(_spelled(head)))


def is_over_deals(line: str, text: str, numbered: bool) -> bool:
    """Whether a text is nothing but a heading over contracts, invoices or the like.

    line: with the heading beside it. numbered: "Contract no.", and not "Contract" alone.
    """
    if _FILE_OF_SOMEBODY.search(_spelled(line).replace(".", " ")):
        return False
    found = _HEAD_OF_DEALS.fullmatch(_spelled(text))
    return bool(found and (found["sign"] or found["first"] or not numbered))


def is_over_files_of_people(text: str, row: list[str]) -> bool:
    """Whether "File no." stands in a row of headings with "Patient name" or the like, on any side of it."""
    head = _HEAD_OF_DEALS.fullmatch(_spelled(text))
    return bool(head and _OVER_FILES.search(_spelled(text)) and any(len(other) <= 40 and _ABOUT_SOMEBODY.search(_spelled(other)) for other in row))


def without_deals(head: str) -> str:
    """For a text that stands further down than the heading counts."""
    return _OVER_DEALS.sub("", _spelled(head))


def identifies(head: str) -> bool:
    """The same for a heading over real numbers, where "Payroll" or "Clients" says nothing."""
    return bool(_IDENTIFIES.search(_spelled(head)))


def is_birth(head: str) -> bool:
    """Whether dates under this heading are days of birth."""
    return bool(_UNDER_BIRTH.search(_spelled(head)))


def under_labels(lines: list[str]) -> set[str]:
    """Numbers in lines of their own under a label like "Employee number:", or in a table of plain text under a heading."""
    found: set[str] = set()
    label = ""
    heads: dict[str, list[str]] = {}
    for line in lines:
        line = line.strip("\r\n")
        if not line.strip():
            continue
        if not re.search(r"\d", line):
            label = line if len(line.strip()) <= 60 and not re.search(r"[.!?]\s*$", line) else ""
        elif is_birth(label) and (day := patterns.DATE.search(line)) and not line[: day.start()].strip():
            found.add(day.group())
        elif is_personal(label) and not re.search(r"[^\W\d_]{2,}\W+[^\W\d_]{2,}", line):
            found.update(re.findall(r"\w*\d{4,}\w*", line))
        for sign in "|\t;,":
            cells = line.split(sign)
            if len(cells) > 1 and not re.search(r"\d", line) and re.search(r"\w", line):
                heads[sign] = cells
            elif len(cells) == len(heads.get(sign, [])):
                found.update(cell.strip() for head, cell in zip(heads[sign], cells) if is_birth(head) and patterns.DATE.fullmatch(cell.strip()))
                found.update(cell.strip() for head, cell in zip(heads[sign], cells) if is_personal(head) and re.fullmatch(r"\s*[A-Za-z]{0,5}[-/ ]?\d[\d /-]*\d\s*", cell))
    return found


def _with_the_first(spans: list[Span], text: str) -> list[Span]:
    """In "Employees: Paul (48213), Marie (48214)" the first number says what the others in the sentence are."""
    out, last, read = [], None, 0
    for span in spans:
        if last is not None and re.search(r"[.!?]\s|[\n\r\t]", text[max(last, read) : span.start]):
            last = None
        read = max(read, span.start - 1)
        if sum(c.isdigit() for c in span.value) >= 4:
            if span.detail == PERSONAL and span.kind in {"NUMBER", "REFERENCE"}:
                last = span.end
            elif last is not None and span.detail == "numbers":
                span = replace(span, detail=PERSONAL)
        out.append(span)
    return out


def divide(text: str, context: str, spans: list[Span], keep: set[str]) -> tuple[list[Span], list[Span]]:
    """The details that go, and those that stay.

    The same place is often found twice: "$5,000" is an amount and 5,000 a number. The best answer decides for what lies
    inside it. What reaches out of it and has to go takes everything it touches along.
    """
    if not keep:
        return spans, []
    every = keep >= KEEP.keys()
    spans = sorted((replace(s, detail=_setting(s, text, context)) for s in (_apart(s, text) for s in spans)), key=lambda s: s.start)
    spans = _with_the_first(spans, text)
    gone, stay = [], []
    at = 0
    for whole in merge(spans):
        first = at
        while at < len(spans) and spans[at].start < whole.end:
            at += 1
        group = spans[first:at]
        best = max(group, key=lambda s: (s.priority, s.end - s.start))
        fine = [every or keep.issuperset(s.detail.split("+")) for s in group]
        if every or (fine[group.index(best)] and all(ok or (best.start <= s.start and s.end <= best.end) for s, ok in zip(group, fine))):
            stay.append(replace(best, detail=best.detail.split("+")[0]))
        else:
            gone += group
    return gone, stay
