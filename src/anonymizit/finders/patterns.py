"""Findings that follow a fixed shape, in English and French."""

from __future__ import annotations

import re

from ..labels import COMPANY_SUFFIXES
from .base import Span

SP = r"[ \u00a0\u202f]"
UP = r"A-ZÀ-ÖØ-Ý"
LOW = r"a-zà-öø-ÿ"

# --- contact details and personal numbers -------------------------------------------------

EMAIL = re.compile(r"[\w.+'-]+@[\w-]+(?:\.[\w-]+)+")
URL = re.compile(
    r"(?:https?://|www\.)[^\s<>\"')\]]+[^\s<>\"')\].,;:!?]"
    r"|(?<![\w@.])[\w-]+(?:\.[\w-]+)*\.(?:com|ca|org|net|io|ai|co|fr|eu|info|biz|quebec|gov|edu)(?:/[^\s<>\"')\]]*)?(?![\w@])",
    re.I,
)
PHONE = re.compile(
    r"(?<![\w-])(?:\+?1[ .\-\u00a0]?)?(?:\(\d{3}\)|\d{3})[ .\-\u00a0]?\d{3}[ .\-\u00a0]\d{4}(?:\s?(?:x|ext\.?|poste)\s?\d{1,6})?(?![\w-])"
    r"|(?<!\w)\+\d{1,3}(?:[ .\-\u00a0]?\(?\d{1,4}\)?){2,5}(?![\w-])",
    re.I,
)
CARD = re.compile(r"(?<![\w-])(?:\d[ -]?){13,19}(?![\w-])")
NINE = re.compile(r"(?<![\w-])\d{3}[ -]?\d{3}[ -]?\d{3}(?![\w-])")
SSN = re.compile(r"(?<![\w-])\d{3}-\d{2}-\d{4}(?![\w-])")
BUSINESS_NUMBER = re.compile(r"(?<!\w)\d{9}\s?(?:RT|RC|RP|RR|TQ)\s?\d{4}(?!\w)")
IBAN = re.compile(r"(?<!\w)[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){3,7}(?: ?[A-Z0-9]{1,3})?(?!\w)")
IP = re.compile(r"(?<![\w.])(?:\d{1,3}\.){3}\d{1,3}(?![\w.])")
HANDLE = re.compile(r"(?<![\w@./])@[A-Za-z_][\w.]{2,}")
SIN_WORDS = re.compile(r"\b(?:sin|nas|social insurance|assurance sociale|ssn|social security)\b", re.I)

# --- addresses ------------------------------------------------------------------------------

POSTAL = r"[ABCEGHJ-NPRSTVXY]\d[ABCEGHJ-NPRSTV-Z][ -]?\d[ABCEGHJ-NPRSTV-Z]\d"
POSTAL_CODE = re.compile(rf"(?<!\w){POSTAL}(?!\w)")
_EN_ROAD = (
    r"Street|St|Avenue|Ave|Road|Rd|Boulevard|Blvd|Drive|Dr|Lane|Ln|Court|Ct|Crescent|Cres|Way|Parkway|Pkwy"
    r"|Highway|Hwy|Place|Pl|Square|Sq|Terrace|Trail|Circle"
)
_FR_ROAD = r"rue|avenue|av\.|boulevard|boul\.|bd|chemin|ch\.|route|rte|place|côte|montée|rang|allée|impasse|quai|cours|promenade|ruelle|carré|croissant|square|sentier|passage|villa|esplanade|traverse|terrasse|cour|domaine"
_NAME = rf"[{UP}0-9][\w'’.\-]*"
_UNIT = r"(?:,?\s*(?i:suite|unit|apt\.?|apartment|floor|bureau|local|app\.?|étage|porte|#)\s*[\w-]+)?"
_TAIL = (
    rf"(?:,\s*{_NAME}(?:[ -]{_NAME}){{0,3}}(?=\s*[,(]))?"
    rf"(?:,?\s*\(?(?:Qu[ée]bec|Ontario|Alberta|Manitoba|Saskatchewan|British Columbia|Nova Scotia|New Brunswick|QC|ON|AB|MB|SK|BC|NS|NB|NL|PE)\)?)?"
    rf"(?:,?\s*{POSTAL})?"
)
STREET_EN = re.compile(rf"(?<![\w$])\d{{1,6}}[A-Za-z]?(?:-[A-Z0-9]{{1,5}})?,?\s+(?:{_NAME}\s+){{1,4}}(?:{_EN_ROAD})\b\.?(?:\s+(?:North|South|East|West|N|S|E|W)\b\.?)?{_UNIT}{_TAIL}")
STREET_FR = re.compile(
    rf"(?<![\w$])\d{{1,6}}[A-Za-z]?(?:-[A-Z0-9]{{1,5}})?,?\s+(?i:{_FR_ROAD})\s+(?:(?i:de la|de l['’]|du|des|de|d['’]|la|le|les|l['’])\s*)*"
    rf"{_NAME}(?:[ -](?:(?:de|du|des|la|le)[ -])?{_NAME}){{0,4}}(?:\s+(?:Nord|Sud|Est|Ouest|N\.|S\.|E\.|O\.))?{_UNIT}{_TAIL}"
)
PO_BOX = re.compile(r"\bR\.?\s?R\.?\s?#?\s?\d+(?:,?\s*(?:Site|Box|Stn|Comp)\.?\s*\d+)*|\b(?:P\.?\s?O\.?\s?Box|C\.\s?P\.|Case postale)\s*\d+", re.I)

# --- companies written with their legal form --------------------------------------------------

_CWORD = rf"(?:[{UP}0-9][\w'’&.\-]*|&|and|et|of|de|du|des|la|le|les|d['’]\w+|l['’]\w+)"
COMPANY = re.compile(rf"(?<![\w])[{UP}][\w'’&.\-]*(?:{SP}{_CWORD}){{0,6}}?(?:,?{SP}(?i:{COMPANY_SUFFIXES})\b\.?)+")
COMPANY_FRENCH = re.compile(rf"(?<!\w)(?:Les{SP})?Entreprises{SP}[{UP}][\w'’&.-]*(?:{SP}[{UP}][\w'’&.-]*){{0,3}}")
_NOT_COMPANY_START = re.compile(
    r"^(?:(?:The|This|Between|And|With|By|For|From|To|In|On|At|Of|Dear|Client|Supplier|Vendor|Customer|Company|Le|La|Les|L['’]|Entre|Et|Avec|Par|Pour|De|Du|À|Chez|Fournisseur|Société)\s+)+"
)

# --- traceable details (hide_details) ---------------------------------------------------------

_NUM = rf"\d{{1,3}}(?:(?:,|{SP}|['’.])\d{{3}})+(?:[.,]\d{{1,2}})?|\d+(?:[.,]\d+)?"
_SCALE = rf"(?:{SP}?(?:k|K|M|MM|B|G|bn|Bn|thousand|million|billion|millions|milliards?|mille|M\$|k\$)(?![\w]))?"
_CUR = r"(?:CA\$|C\$|US\$|\$CA|\$US|[$€£¥])"
_ISO = r"(?:CAD|USD|EUR|GBP|CHF|AUD)"
AMOUNT = re.compile(
    rf"(?:{_ISO}{SP}?)?{_CUR}{SP}?(?:{_NUM}){_SCALE}(?:{SP}?{_ISO})?(?:{SP}?(?:-|–|to|and|à|et){SP}?{_CUR}?{SP}?(?:{_NUM}){_SCALE})?"
    rf"|(?<![\w.,-])(?:{_NUM}){_SCALE}(?:{SP}(?:de|d['’]))?{SP}?(?:{_CUR}(?:{SP}?{_ISO})?|{_ISO}\b|(?:dollars?|euros?|pounds?)\b)"
    rf"|\b{_ISO}{SP}?(?:{_NUM}){_SCALE}",
)
_WORDS_NUM = (
    r"one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|fourteen|fifteen|sixteen|seventeen|eighteen|nineteen"
    r"|twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety|hundred|thousand|million|billion|and"
    r"|un|deux|trois|quatre|cinq|sept|huit|neuf|dix|onze|douze|treize|quatorze|quinze|seize|vingt|trente|quarante|cinquante|soixante|cents?|mille|millions?|et"
)
AMOUNT_WORDS = re.compile(rf"\b(?:(?:{_WORDS_NUM})[\s-]+){{1,12}}(?:de\s+)?(?:dollars?|euros?|pounds?)\b", re.I)
PERCENT = re.compile(rf"(?<![\w.,])\d+(?:[.,]\d+|{SP}?[½¼¾⅓⅔]|{SP}\d/\d)?{SP}?(?:%|points?{SP}de{SP}base\b|percentage{SP}points?\b|points?{SP}de{SP}pourcentage\b|per{SP}?cent\b|percent\b|pour{SP}cent\b|p\.{SP}?100|basis points\b|bps\b)", re.I)

_MONTHS = (
    r"January|February|March|April|May|June|July|August|September|October|November|December"
    r"|Jan\.?|Feb\.?|Mar\.?|Apr\.?|Jun\.?|Jul\.?|Aug\.?|Sept?\.?|Oct\.?|Nov\.?|Dec\.?"
    r"|janvier|février|fevrier|mars|avril|mai|juin|juillet|août|aout|septembre|octobre|novembre|décembre|decembre"
    r"|janv\.?|févr\.?|fév\.?|avr\.?|juill\.?|juil\.?|déc\.?"
)
_DAYS = r"(?:(?:Mon|Tues|Wednes|Thurs|Fri|Satur|Sun)day|lundi|mardi|mercredi|jeudi|vendredi|samedi|dimanche)"
DATE = re.compile(
    rf"\b(?:{_DAYS},?{SP})?(?:{_MONTHS}){SP}\d{{1,2}}(?:st|nd|rd|th)?(?:,?{SP}\d{{4}})?\b"
    rf"|(?<![\w.,])(?:{_DAYS},?{SP}(?:the{SP}|le{SP})?)?(?:\d{{1,2}}(?:st|nd|rd|th|er)?{SP})(?:(?:day{SP})?of{SP})?(?:{_MONTHS})(?:,?{SP}\d{{4}})?\b"
    rf"|\b(?:{_MONTHS}),?{SP}\d{{4}}\b"
    # Quarters, halves, seasons and fiscal years.
    rf"|\b(?:[QTHS][1-4]|(?:first|second|third|fourth){SP}(?:quarter|half)|(?:premier|première|deuxième|second|seconde|troisième|quatrième){SP}(?:trimestre|semestre)|spring|summer|fall|autumn|winter|printemps|été|automne|hiver|FY|EF|fiscal(?:{SP}year)?|exercice)(?:{SP}(?:of|de))?{SP}?(?:19|20)\d{{2}}(?:[-/–]\d{{2,4}})?\b"
    rf"|\b(?:[QTHS][1-4]{SP}?['’]?|FY['’]?{SP}?|EF{SP}?)\d{{2}}(?![\w.,-]*\d)\b"
    rf"|\b(?:19|20)\d{{2}}[{SP[1:-1]}-]?[QTHS][1-4]\b"
    r"|(?<![\w/.-])\d{1,2}[-./ ](?:Jan|Feb|Fév|Mar|Apr|Avr|May|Mai|Jun|Jul|Aug|Aoû|Sep|Oct|Nov|Dec|Déc)[a-zéû]{0,2}\.?[-./ ](?:\d{4}|\d{2})(?!\w)"
    r"|(?<![\w/.-])\d{1,2}(?:/\d{1,2}/|-\d{1,2}-|\.\d{1,2}\.)\d{2}(?![\w/-])"
    r"|(?<![\w/.-])(?:\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4})(?![\w/-])",
    re.I,
)
_REF_WORD = (
    r"contract|agreement|invoice|purchase order|order|p\.?o\.?|account|case|file|claim|policy|project|quote|ticket|permit|licen[cs]e|reference|ref|transaction|employee|client|customer|member|matter"
    r"|contrat|entente|facture|bon de commande|commande|compte|dossier|police|projet|soumission|permis|référence|réf|employé|matricule"
)
REFERENCE_NAMED = re.compile(
    rf"\b(?:{_REF_WORD})\b\.?{SP}*(?:number|num[ée]ro|no\.?|nº|n°|id|#)?{SP}*[:#]?{SP}*(?P<v>(?!\d{{1,2}}(?![\w/-]))(?=[\w/.-]*\d)[A-Z0-9][\w/-]*(?:\.\d+)?[\w/-]*)",
    re.I,
)
_NOT_REF = r"(?!(?:ISO|IEC|CSA|ANSI|ASTM|IFRS|IAS|COVID|UTF|SHA|AES|MP|USB|PDF|CO|H)[-/ ]?\d)"
REFERENCE_CODE = re.compile(_NOT_REF + r"(?<![\w-])(?=[A-Z0-9-/]*\d)[A-Z]{2,8}[-/][A-Z0-9]+(?:[-/][A-Z0-9]+)*(?![\w-])|(?<![\w-])[A-Z]{1,5}\d{5,}(?![\w-])")
# "RFP 2025-17", "C.A. 2024-311", "Lot 7-A": capitals, then a number that has a second part or many digits.
REFERENCE_SPACED = re.compile(
    rf"(?<![\w.-])(?!(?:{_ISO}|FY|EF|ISO|IEC|CSA|IFRS|IAS|GAAP|COVID|PDF|USB|HTTP)\b)(?:[A-Z]{{2,8}}|(?:[A-Z]\.){{2,5}}){SP}?(?:\d{{2,}}[-/]\d[\w/-]*|\d{{5,}}|\d+-[A-Z0-9]+)(?![\w-])"
)
REFERENCE_HASH = re.compile(r"(?:#|\bn°|\bnº|\bNo\.)\s?(?P<v>\d[\w-]{2,})")

_COUNTED = (
    r"employees|staff|people|workers|sites|locations|offices|branches|plants|warehouses|stores|customers|clients|trucks|vehicles|beds|students|shares|units|members|countries|subsidiaries"
    r"|employés|employées|personnes|travailleurs|établissements|bureaux|succursales|usines|entrepôts|magasins|camions|véhicules|lits|étudiants|actions|parts|membres|pays|filiales"
)
TELLING = re.compile(rf"(?<![\w.,$-])(?:{_NUM}){SP}(?:[{LOW}-]+{SP}){{0,2}}(?:{_COUNTED})\b", re.I)
TELLING_WORDS = re.compile(
    rf"\b(?:two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|(?:a|two|several) dozen|hundreds of|thousands of|deux|trois|quatre|cinq|sept|huit|neuf|dix|onze|douze|une (?:douzaine|vingtaine|trentaine|quarantaine|cinquantaine|centaine) d[e'’]|des (?:centaines|milliers) d[e'’]){SP}?(?:[{LOW}-]+{SP}){{0,2}}(?:{_COUNTED}|factories|facilities|clinics|schools|tenants|nurses|drivers|mines|ships|planes|locataires|infirmi(?:ers|ères)|chauffeurs|écoles|cliniques|navires)\b", re.I
)
# Whatever number is still there. It goes, unless it plainly says nothing about anybody.
TEAM_OF = re.compile(rf"\b(?:team|crew|staff|group|workforce|fleet|équipe|effectif|groupe|flotte){SP}(?:of|de){SP}(?P<v>\d+)\b", re.I)
ANY_NUMBER = re.compile(rf"(?<![\w.,/-])(?:[A-Za-z]{{1,8}}[-_/.]){{0,3}}(?:\d{{1,3}}(?:{SP}\d{{3}})+(?!\w)|\w*\d\w*)(?:[-_/.,:](?:[A-Za-z]{{1,4}}-)?\w*\d\w*)*")
_PLAIN_CODES = re.compile(r"(?:[A-Z]\d|\d[A-Z]|B2[BCG]|24/7|MP[34]|CO2|H2O|H1N1|COVID-?19|[45]G|v\d+(?:\.\d+)*|\d{1,2}(?:st|nd|rd|th|er|re|e|ère|ème)|1/2|1/4|3/4|\d{1,2}[hx]\d{0,2}|40[13])", re.I)
_BEFORE_PLAIN = re.compile(r"\b(?:ISO|IEC|CSA|ANSI|ASTM|IFRS|IAS|RFC|SOC|PCI|Windows|Office|Python|Java|HTML|Level|Niveau|Phase|Option|Part|Partie|Type|Class|Classe|Item|Point|Note|Question|Rule|Règle|Volume|Tier|Stage)[ \u00a0-]*$", re.I)
_AFTER_PLAIN = re.compile(
    rf"{SP}?(?:%|°|(?:(?:business|calendar|working|consecutive|full|more|other|separate){SP}|-)?(?:days?|hours?|minutes?|seconds?|weeks?|months?|years?|copies|copy|pages?|steps?|parts?|times?|points?|items?|lines?|options?|sections?|paragraphs?|phases?|parties|sentences?|slides?|columns?|rows?|words?"
    r"|jours?|heures?|secondes?|semaines?|mois|années?|ans?|exemplaires?|copies|étapes?|fois|lignes?|paragraphes?|annexes?|choses|colonnes?|mots?|diapositives?|kg|km|cm|mm|m|g|lbs?|h|px|pt|MB|GB|TB|Mo|Go|To|dpi|am|pm|a\.m\.|p\.m\.)(?!\w))", re.I
)
FOUNDED = re.compile(r"\b(?:founded|established|incorporated|since|fondée?|établie?|constituée?|depuis)\s+(?:in\s+|en\s+)?(?P<v>(?:1[6-9]|20)\d\d)\b", re.I)

MONEY_CONTEXT = re.compile(
    r"\b(?:salary|salaries|wage|pay|bonus|compensation|amount|price|cost|fee|fees|total|subtotal|budget|revenue|sales|profit|margin|value|rate|balance|tax|payment|spend"
    r"|salaires?|rémunération|prime|montants?|prix|coûts?|frais|honoraires|revenus?|ventes|bénéfices?|marge|valeur|taux|solde|taxes?|paiement|dépenses)\b",
    re.I,
)
BARE_NUMBER = re.compile(rf"(?<![\w.,-])(?:{_NUM})(?![\w%])")

# In a sentence about money, a number this large is an amount. A year is not.
BIG_NUMBER = re.compile(rf"(?<![\w.,-])(?:\d{{1,3}}(?:(?:,|{SP}|['’])\d{{3}})+(?:[.,]\d{{1,2}})?|(?!(?:19|20)\d\d(?!\d|[.,]\d))\d{{4,}}(?:[.,]\d{{1,2}})?|\d+[.,]\d{{2}})(?![\w%])")


def luhn(digits: str) -> bool:
    total = 0
    for i, c in enumerate(reversed(digits)):
        n = int(c)
        if i % 2:
            n = n * 2 - 9 if n > 4 else n * 2
        total += n
    return total % 10 == 0


def _each(pattern: re.Pattern, text: str, kind: str, priority: int):
    for m in pattern.finditer(text):
        group = "v" if "v" in pattern.groupindex else 0
        if m.start(group) >= 0:
            yield Span(m.start(group), m.end(group), kind, priority, m.group(group))


def always(text: str) -> list[Span]:
    """What goes whatever the settings are."""
    out: list[Span] = []
    out += _each(EMAIL, text, "EMAIL", 92)
    out += _each(URL, text, "WEB_ADDRESS", 90)
    out += _each(HANDLE, text, "ACCOUNT_NAME", 88)
    out += _each(IP, text, "IP_ADDRESS", 84)
    out += _each(SSN, text, "ID_NUMBER", 86)
    out += _each(BUSINESS_NUMBER, text, "ID_NUMBER", 87)
    for m in IBAN.finditer(text):
        if sum(c.isdigit() for c in m.group()) >= 10:
            out.append(Span(m.start(), m.end(), "ID_NUMBER", 86, m.group()))
    for m in CARD.finditer(text):
        value = m.group().rstrip(" -")
        if luhn(re.sub(r"\D", "", value)):
            out.append(Span(m.start(), m.start() + len(value), "CARD", 87, value))
    for m in NINE.finditer(text):
        near = text[max(0, m.start() - 60) : m.start()]
        if SIN_WORDS.search(near) or (re.search(r"[ -]", m.group()) and luhn(re.sub(r"\D", "", m.group()))):
            out.append(Span(m.start(), m.end(), "ID_NUMBER", 86, m.group()))
    out += _each(PHONE, text, "PHONE", 85)
    for pattern in (STREET_EN, STREET_FR, PO_BOX, POSTAL_CODE):
        out += _each(pattern, text, "ADDRESS", 76)
    for m in COMPANY.finditer(text):
        cut = _NOT_COMPANY_START.match(m.group())
        start = m.start() + (cut.end() if cut else 0)
        if m.end() - start > 4 and text[start].isupper():
            out.append(Span(start, m.end(), "COMPANY", 78, text[start : m.end()]))
    out += _each(COMPANY_FRENCH, text, "COMPANY", 77)
    return out


def details(text: str, context: str = "") -> list[Span]:
    """What hide_details covers, apart from job titles."""
    out: list[Span] = []
    out += _each(AMOUNT, text, "AMOUNT", 75)
    out += _each(AMOUNT_WORDS, text, "AMOUNT", 75)
    out += _each(PERCENT, text, "PERCENT", 74)
    out += _each(DATE, text, "DATE", 70)
    out += _each(REFERENCE_NAMED, text, "REFERENCE", 71)
    out += _each(REFERENCE_CODE, text, "REFERENCE", 72)
    out += _each(REFERENCE_SPACED, text, "REFERENCE", 72)
    out += _each(REFERENCE_HASH, text, "REFERENCE", 71)
    out += _each(TELLING, text, "NUMBER", 60)
    out += _each(FOUNDED, text, "NUMBER", 60)
    if context and MONEY_CONTEXT.search(context):
        out += _each(BARE_NUMBER, text, "AMOUNT", 40)
    elif MONEY_CONTEXT.search(text):
        out += _each(BIG_NUMBER, text, "AMOUNT", 40)
    out += _each(TELLING_WORDS, text, "NUMBER", 60)
    out += _each(TEAM_OF, text, "NUMBER", 60)
    out += any_number(text)
    return [s for s in out if s.value.strip()]


def any_number(text: str) -> list[Span]:
    plain_places = [m.span() for m in _STRUCTURE.finditer(text)]
    out = []
    for m in ANY_NUMBER.finditer(text):
        value = m.group().rstrip("_")
        if any(a <= m.start() < b for a, b in plain_places) or _PLAIN_CODES.fullmatch(value) or _BEFORE_PLAIN.search(text[: m.start()]):
            continue
        if re.match(r"(?:ISO|IEC|COVID)\b", value) or (re.fullmatch(r"\d{1,3}(?:[.,]\d+)?", value) and _AFTER_PLAIN.match(text, m.end())):
            continue
        if re.fullmatch(r"\d{1,2}(?::\d{2}){1,2}", value):
            continue  # a time of day
        small = re.fullmatch(r"\d{1,2}(?:[.,]\d)?", value)
        if small and not re.match(rf"{SP}(?:[{LOW}-]+{SP})?[{LOW}-]{{3,}}s\b", text[m.end() :]):
            continue
        if small:
            kind = "NUMBER"
        elif re.fullmatch(r"(?:19|20)\d\d", value):
            kind = "DATE"
        else:
            kind = "REFERENCE" if re.search(r"[A-Za-z_/-]", value) or re.fullmatch(r"\d{3,}[.]\d{3,}", value) else "NUMBER"
        out.append(Span(m.start(), m.start() + len(value), kind, 30, value))
    return out


_STRUCTURE = re.compile(
    rf"^\s*(?:\(?\d+(?:\.\d+)*[.)]?|\(?[a-z]\))(?=\s|$)"
    rf"|\b(?:section|clause|article|page|chapter|figure|table|step|appendix|annex|schedule|slide|version|chapitre|tableau|étape|annexe|articles|sections|clauses|pages|loi|paragraphe|alinéa){SP}*\d+(?:\.\d+)*"
    rf"|\b\d+{SP}?(?:/|of|de|sur){SP}?\d+\b",
    re.I,
)


def numbers_left(text: str, spans: list[Span]) -> int:
    """How many numbers stay in the text, page and clause numbers aside."""
    taken = [(s.start, s.end) for s in spans] + [m.span() for m in _STRUCTURE.finditer(text)]
    return sum(1 for m in re.finditer(r"\d[\d.,\u00a0\u202f]*", text) if not any(a <= m.start() < b for a, b in taken))
