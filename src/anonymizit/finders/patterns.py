"""Findings that follow a fixed shape, in English and French."""

from __future__ import annotations

import ipaddress
import re
from bisect import bisect_right
from collections.abc import Iterable

from ..labels import COMPANY_SUFFIXES
from . import names
from .base import Span

SP = r"[ \u00a0\u202f]"
UP = r"A-ZÀ-ÖØ-Ý"
LOW = r"a-zà-öø-ÿ"

# --- contact details and personal numbers -------------------------------------------------

# The limits are those of real addresses. Without them a long row of letters takes minutes.
EMAIL = re.compile(
    r"[\w.+'-]{1,64}@[\w-]{1,63}(?:\.[\w-]{1,63})+"
    r"|[\w.+'-]{1,64}@[^\W\d][\w-]+"  # jean@intranet
    r"|[\w.+-]{1,64}\s?[\[(]\s?(?:at|arobase|à)\s?[\])]\s?[\w-]+(?:\s?(?:[\[(]\s?(?:dot|point)\s?[\])]|\.)\s?[\w-]+)+",
    re.I,
)
_ENDINGS = (
    "com|ca|org|net|io|ai|co|fr|eu|info|biz|quebec|gov|edu|mil|int|tech|app|dev|online|site|store|shop|cloud|digital|agency|consulting|solutions|group|global|health|care|clinic|law|legal"
    "|finance|financial|capital|bank|insurance|energy|media|studio|design|world|today|news|live|life|work|works|jobs|careers|company|business|services|systems|software|network|team|zone"
    "|space|website|web|xyz|tv|cc|us|uk|de|ch|es|nl|se|no|dk|fi|pt|ie|au|nz|br|mx|jp|cn|kr|hk|sg|za|cz|ae|lu|montreal|paris|london|construction|engineering|industries|holdings|partners|ventures"
    "|support|education|academy|school|university|travel|pro|email|blog|page|link|one|inc|ltd|llc|gmbh|sarl"
)
# These are words too. "Signed.In" is a missing space, "acme.in" is an address.
_ENDINGS_LIKE_WORDS = "in|it|me|be|at|la|pl|ru"
URL = re.compile(
    r"(?:\b[a-z][a-z0-9+.-]{1,15}://|www\.)[^\s<>\"')\]]+[^\s<>\"')\].,;:!?]"
    rf"|(?<![\w@.])[\w-]{{1,63}}(?:\.[\w-]{{1,63}}){{0,8}}\.(?:{_ENDINGS}|(?-i:{_ENDINGS_LIKE_WORDS}))(?:/[^\s<>\"')\]]*)?(?![\w@])",
    re.I,
)
# The name of the person in C:\Users\jdupuis\Desktop and /home/jdupuis.
HOME_FOLDER = re.compile(r"(?:\b[a-z]:\\(?:users|documents and settings)\\|(?<![\w.])/(?:users|home)/|(?<![\w\\])\\\\)(?P<v>[^\s\\/:*?\"<>|]+)", re.I)
_SPACE = r"[ \u00a0\u2007\u2009\u202f]"
_GAP = rf"(?:[.\-\u2010-\u2015]|{_SPACE})"
# Three, three and four digits belong together in North America. So more signs can stand between them.
_NA_GAP = rf"(?:{_SPACE}?[.\-\u2010-\u2015\u00b7\u2022]{_SPACE}?|[/|]|{_SPACE})"
_CALL = r"(?:t[ée]l(?:[ée]phoner?|[ée]copieur)?|t(?=[:.])|(?:tele)?phones?|cell(?:ulaire)?|mobile|fax|call(?: me)?(?: at)?|appele[zr](?:-moi)?(?: au)?|whatsapp|sms)"
_LAST_FOUR = rf"(?:\d{{4}}|\d{{2}}{_GAP}\d{{2}})"
PHONE = re.compile(
    rf"(?<![\w-])(?:\+?1{_GAP}?)?(?:\(\d{{3}}\){_SPACE}?[.\-\u2010-\u2015]?{_SPACE}?|\d{{3}}{_NA_GAP}?)\d{{3}}{_NA_GAP}?{_LAST_FOUR}(?P<x>,?\s?(?:x|ext\.?|poste)\s?\d{{1,6}}|/\d{{4}})?(?![\w-])"
    rf"|(?:(?<!\w)\+|(?<![\w.,-])00{_GAP}?(?=[1-9]))\d{{1,3}}(?:(?:{_GAP}|/)?\(?\d{{1,4}}\)?){{2,7}}(?![\w-])"
    rf"|(?<![\w.,-])0[1-9](?:(?:{_GAP}|/)?\d{{2}}){{4}}(?![\w-])"  # 01 42 68 53 00
    rf"|(?<![\w.,-])\(?0\d{{2,4}}\)?{_GAP}\d{{3,4}}{_GAP}?\d{{3,4}}(?![\w-])",  # 020 7946 0958
    re.I,
)
# Any long enough number behind a word like "Tel.".
PHONE_NAMED = re.compile(rf"(?<!\w){_CALL}\.?\s?(?:no\.?|n[°º]|#)?\s?[:.]?\s{{0,2}}(?P<v>(?:\+|\()?\d(?:[ \u00a0\u2007\u2009\u202f().\-\u2010-\u2015\u00b7/]{{0,3}}\d){{6,14}})(?![\w-])", re.I)
# Dates, years and amounts behind such a word.
_DAY = r"(?:\d{4}-\d\d-\d\d|\d\d?[./-]\d\d?[./-]\d{4})(?!\d)"
_NO_PHONE = re.compile(_DAY + r"|(?:(?:19|20)\d\d\D{1,3})+(?:19|20)\d\d$|(?:\d{1,3}(?:[ .\u00a0\u202f]\d{3})+(?:\s|$))+$")
# Digits with few gaps near one of these are something else.
_NO_CALL = re.compile(
    r"\b(?:parts?|pièces?|items?|articles?|ref(?:erence)?|réf(?:érence)?|sku|upc|ean|barcode|orders?|commandes?|invoices?|factures?|accounts?|comptes?|lots?|batch|serial|série|codes?|ids?|isbn|tickets?|dossiers?"
    r"|files?|case|tracking|transactions?|policy)\b[^\d\n]{0,12}$",
    re.I,
)
_MONTH = re.compile(r"(?:19|20)\d\d(?:0[1-9]|1[0-2])\b")  # 202412-0015
_TWO_DAYS = re.compile(r"\d\d([/.-])\d\d\1\d\d\s?[-\u2010-\u2015\s]\s?\d\d\1\d\d\1\d\d(?!\d)")
_NO_CALL_BEHIND = re.compile(r"\s?(?:bytes|octets|units|unités|[kmg]b\b|[€$%])", re.I)


def _is_phone(m: re.Match, text: str) -> bool:
    number = m.group()[: -len(m["x"])] if m["x"] else m.group()
    groups = re.findall(r"\d+", number)
    digits = "".join(groups)
    if number[0] == "+" and (digits[0] != "1" or len(digits) == 11):
        return len(digits) >= (9 if "/" in number else 8)
    if "/" in number and len(groups) > 3 and len({int(b) - int(a) for a, b in zip(groups, groups[1:])}) == 1:
        return False  # 05/10/15/20/25
    if digits[0] == "0":
        return not (re.match(_DAY, number) or _TWO_DAYS.match(text, m.start()))
    called = len(digits) == 11 and digits[0] == "1"  # nobody writes that 1 in front of an order number
    if called:
        groups = groups[1:] if groups[0] == "1" else [groups[0][1:], *groups[1:]]
        digits = digits[1:]
    sizes = [len(group) for group in groups]
    possible = digits[0] > "1" and digits[3] > "1"
    if sizes == [3, 7]:
        return possible
    if sizes in ([10], [6, 4]):
        other = _NO_CALL.search(text, max(0, m.start() - 30), m.start()) or _NO_CALL_BEHIND.match(text, m.end()) or _MONTH.match(number)
        return possible and (called or not other)
    gaps = set(re.findall(r"\D", number))
    if sizes == [3, 3, 2, 2]:
        return digits[0] > "1" and (possible or not gaps <= set(" \u00a0\u202f")) and not (gaps == {"."} and all(int(group) < 256 for group in groups))
    return sizes == [3, 3, 4] and (possible or not gaps & set("/|"))


def _phones(text: str) -> list[Span]:
    out = [Span(m.start(), m.end(), "PHONE", 85, m.group()) for m in PHONE.finditer(text) if _is_phone(m, text)]
    return out + [span for span in _each(PHONE_NAMED, text, "PHONE", 85) if not _NO_PHONE.match(span.value)]


CARD = re.compile(r"(?<![\w-])(?:\d[ \u00a0\u202f\-\u2012-\u2015]?){13,19}(?![\w-])")
NINE = re.compile(r"(?<![\w-])\d{3}[ \u00a0\u202f\-\u2012-\u2015]?\d{3}[ \u00a0\u202f\-\u2012-\u2015]?\d{3}(?![\w-])")
SSN = re.compile(r"(?<![\w-])\d{3}[\-\u2012-\u2015]\d{2}[\-\u2012-\u2015]\d{4}(?![\w-])")
BUSINESS_NUMBER = re.compile(r"(?<!\w)\d{9}\s?(?:RT|RC|RP|RR|TQ)\s?\d{4}(?!\w)")
IBAN = re.compile(r"(?<!\w)[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){3,7}(?: ?[A-Z0-9]{1,3})?(?!\w)")
IP = re.compile(r"(?<![\w.])(?:\d{1,3}\.){3}\d{1,3}(?![\w.])|(?<![\w:-])[0-9a-f]{2}(?:[:-][0-9a-f]{2}){5}(?![\w:-])", re.I)
IP_LONG = re.compile(r"(?<![\w:])(?=[0-9a-f]{0,4}:[0-9a-f]{0,4}:)[0-9a-f:]{3,45}(?![\w:])", re.I)
HANDLE = re.compile(r"(?<![\w@./])@[A-Za-z_][\w.]{2,}")
# Numbers of a person or a company that a shape alone gives away.
ID_SHAPES = re.compile(
    r"(?<![\w-])(?:"
    r"[A-Z]{4}[ -]?\d{4}[ -]?\d{4}"  # Quebec health card
    r"|\d{4}[ -]\d{3}[ -]\d{3}(?:[ -]?[A-Z]{2})?"  # Ontario health card
    r"|\d{2}-\d{7}"  # US employer number
    r"|[A-Z]\d{4}[ -]\d{5}[ -]\d{5}|[A-Z]\d{4}[ -]\d{6}[ -]\d{2}"  # driver's licences of Ontario and Quebec
    r"|[12][ ]?\d{2}[ ]?(?:0[1-9]|1[0-2]|[2-9]\d)[ ]?\d[\dAB][ ]?\d{3}[ ]?\d{3}(?:[ ]?\d{2})?"  # French social security
    r"|(?!BG|GB|NK|KN|TN|NT|ZZ)[A-CEGHJ-PR-TW-Z]{2}[ ]?\d{2}[ ]?\d{2}[ ]?\d{2}[ ]?[A-D]"  # UK national insurance
    r")(?![\w-])"
)
# Others only say what they are in the words before them.
ID_NAMED = re.compile(
    r"\b(?:passports?|passeports?|driver'?s?[ -]licen[cs]e|driving licen[cs]e|permis de conduire|health (?:card|insurance)|carte (?:santé|soleil|vitale|d['’]identité)|assurance[ -]maladie|national id|identity card"
    r"|NAM|RAMQ|OHIP|NIR|EIN|TIN|ITIN|NINO|SIREN|SIRET|NEQ|tax id|tax number|numéro fiscal|medicare|carte de résident|permanent resident card|student id|matricule)\b"
    r"[^\S\n]*(?:\(?(?:card|numbers?|num[ée]ros?|no\.?|nº|n°|id|is|est|#)\)?[^\S\n]*){0,3}[:#]?[^\S\n]*(?P<v>(?=(?:[A-Z0-9]*[ -]?){0,6}\d)(?:[A-Z]{1,4}[ -]?)?\d[A-Z0-9]*(?:[ -]?[A-Z]?\d[A-Z0-9]*){0,6})(?![\w-])",
    re.I,
)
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
STREET_EN = re.compile(rf"(?<![\w$])\d{{1,6}}[A-Za-z]?(?:-[A-Z0-9]{{1,5}}|\s?\d/\d|\s?[¼-¾])?,?\s+(?:{_NAME}\s+){{1,4}}(?:{_EN_ROAD})\b\.?(?:\s+(?:North|South|East|West|N|S|E|W)\b\.?)?{_UNIT}{_TAIL}")
STREET_FR = re.compile(
    rf"(?<![\w$])\d{{1,6}}[A-Za-z]?(?:-[A-Z0-9]{{1,5}})?,?\s+(?i:{_FR_ROAD})\s+(?:(?i:de la|de l['’]|du|des|de|d['’]|la|le|les|l['’])\s*)*"
    rf"{_NAME}(?:[ -](?:(?:de|du|des|la|le)[ -])?{_NAME}){{0,4}}(?:\s+(?:Nord|Sud|Est|Ouest|N\.|S\.|E\.|O\.))?{_UNIT}{_TAIL}"
)
PO_BOX = re.compile(r"\bR\.?\s?R\.?\s?#?\s?\d+(?:,?\s*(?:Site|Box|Stn|Comp)\.?\s*\d+)*|\b(?:P\.?\s?O\.?\s?Box|C\.\s?P\.|Case postale)\s*\d+", re.I)

# --- companies written with their legal form --------------------------------------------------

_CWORD = rf"(?:[{UP}0-9][\w'’&.\-]*|&|and|et|of|de|du|des|la|le|les|d['’]\w+|l['’]\w+)"
COMPANY = re.compile(rf"(?<![\w])[{UP}][\w'’&.\-]{{0,60}}(?:{SP}{_CWORD}){{0,6}}?(?:,?{SP}(?i:{COMPANY_SUFFIXES})\b\.?)+")
COMPANY_FRENCH = re.compile(rf"(?<!\w)(?:Les{SP})?Entreprises{SP}[{UP}][\w'’&.-]*(?:{SP}[{UP}][\w'’&.-]*){{0,3}}")
_NOT_COMPANY_START = re.compile(
    r"^(?:(?:The|This|Between|And|With|By|For|From|To|In|On|At|Of|Dear|Client|Supplier|Vendor|Customer|Company|Le|La|Les|L['’]|Entre|Et|Avec|Par|Pour|De|Du|À|Chez|Fournisseur|Société)\s+)+"
)

# "sa" is also French for his and her, and "co-" starts words like "co-signs" and "co-requis". Written small, "sa" only counts
# as a legal form at the end of a phrase or before a word that cannot belong to it: "Zentrix sa a signé". The name in front goes
# in any case, unless it is one everyday word like "Bailleur".
_SMALL_FORM = re.compile(rf",?{SP}(?P<form>sa|co)$")
_NOT_A_FORM = {
    "sa": re.compile(
        rf"{SP}(?!(?:a|est|et|ou|sont|était|avait|ont|qui|que|dont|du|de|des|à|au|aux|pour|par|en|dans|sur|avec|sans|ne|se|y|doit|peut|sera|le|la|les|un|une"
        rf"|the|and|or|of|is|has|was|will|in|for|to|with)\b)[{LOW}]"
    ),
    "co": re.compile(rf"-(?!op\b)[{LOW}]"),
}

# --- traceable details (hide_details) ---------------------------------------------------------

_NUM = rf"\d{{1,3}}(?:(?:,|{SP}|['’.])\d{{3}}){{1,6}}(?:[.,]\d{{1,2}})?|\d+(?:[.,]\d+)?"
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
    r"|une?|deux|trois|quatre|cinq|sept|huit|neuf|dix|onze|douze|treize|quatorze|quinze|seize|vingts?|trente|quarante|cinquante|soixante|septante|huitante|nonante|cents?|mille|millions?|milliards?|billions|et|point|virgule|half|demi"
)
_NUMBER_WORDS = rf"\b(?!(?:and|et|point|virgule|half|demi)\b)(?:(?:{_WORDS_NUM})[\s-]+)"
AMOUNT_WORDS = re.compile(rf"{_NUMBER_WORDS}{{1,16}}(?:de\s+|d['’]\s*)?(?:dollars?|euros?|pounds?)\b", re.I)
PERCENT_WORDS = re.compile(rf"{_NUMBER_WORDS}{{1,8}}(?:per\s?cent|percent|pour\s+cent|percentage\s+points?|points?\s+de\s+pourcentage|basis\s+points?)\b", re.I)
# "one hundred eighty-seven thousand", with nothing after it that says what is counted.
BIG_IN_WORDS = re.compile(rf"\b(?!(?:and|et|point|virgule|half|demi)\b)(?=(?:(?:{_WORDS_NUM})[\s-]+){{0,8}}(?:hundred|thousand|million|billion|cents?|mille|millions?|milliards?)\b)(?:(?:{_WORDS_NUM})[\s-]+){{1,15}}(?:{_WORDS_NUM})\b", re.I)
PERCENT = re.compile(rf"(?<![\w.,])\d+(?:[.,]\d+|{SP}?[½¼¾⅓⅔]|{SP}\d/\d)?{SP}?(?:%|points?{SP}de{SP}base\b|percentage{SP}points?\b|points?{SP}de{SP}pourcentage\b|per{SP}?cent\b|percent\b|pour{SP}cent\b|p\.{SP}?100|basis points\b|bps\b)", re.I)

MONTHS = (
    r"January|February|March|April|May|June|July|August|September|October|November|December"
    r"|Jan\.?|Feb\.?|Mar\.?|Apr\.?|Jun\.?|Jul\.?|Aug\.?|Sept?\.?|Oct\.?|Nov\.?|Dec\.?"
    r"|janvier|février|fevrier|mars|avril|mai|juin|juillet|août|aout|septembre|octobre|novembre|décembre|decembre"
    r"|janv\.?|févr\.?|fév\.?|avr\.?|juill\.?|juil\.?|déc\.?"
)
_DAYS = r"(?:(?:Mon|Tues|Wednes|Thurs|Fri|Satur|Sun)day|lundi|mardi|mercredi|jeudi|vendredi|samedi|dimanche)"
DATE = re.compile(
    rf"\b(?:{_DAYS},?{SP})?(?:{MONTHS}){SP}\d{{1,2}}(?:st|nd|rd|th)?(?:,?{SP}\d{{4}})?\b"
    rf"|(?<![\w.,])(?:{_DAYS},?{SP}(?:the{SP}|le{SP})?)?(?:\d{{1,2}}(?:st|nd|rd|th|er)?{SP})(?:(?:day{SP})?of{SP})?(?:{MONTHS})(?:,?{SP}\d{{4}})?\b"
    rf"|\b(?:{MONTHS}),?{SP}\d{{4}}\b"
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
REFERENCE_CODE = re.compile(_NOT_REF + r"(?<![\w-])(?=[A-Z0-9-/]{0,80}\d)[A-Z]{2,8}(?:[-/][A-Z0-9]{1,40}){1,12}(?![\w-])|(?<![\w-])[A-Z]{1,5}\d{5,}(?![\w-])")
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
ANY_NUMBER = re.compile(rf"(?<![\w.,/-])(?:[A-Za-z]{{1,8}}[-_/.]){{0,3}}(?:\d{{1,3}}(?:{SP}\d{{3}}){{1,6}}(?!\w)|\w*\d\w*)(?:[-_/.,:](?:[A-Za-z]{{1,4}}-)?\w*\d\w*)*")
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
BIG_NUMBER = re.compile(rf"(?<![\w.,-])(?:\d{{1,3}}(?:(?:,|{SP}|['’])\d{{3}}){{1,6}}(?:[.,]\d{{1,2}})?|(?!(?:19|20)\d\d(?!\d|[.,]\d))\d{{4,}}(?:[.,]\d{{1,2}})?|\d+[.,]\d{{2}})(?![\w%])")


def luhn(digits: str) -> bool:
    total = 0
    for i, c in enumerate(reversed(digits)):
        n = int(c)
        if i % 2:
            n = n * 2 - 9 if n > 4 else n * 2
        total += n
    return total % 10 == 0


def _is_address(value: str) -> bool:
    try:
        return len(value) > 3 and bool(ipaddress.ip_address(value))
    except ValueError:
        return False


def _each(pattern: re.Pattern, text: str, kind: str, priority: int):
    for m in pattern.finditer(text):
        group = "v" if "v" in pattern.groupindex else 0
        if m.start(group) >= 0:
            yield Span(m.start(group), m.end(group), kind, priority, m.group(group))


# Not "Ma", "Son", "An" or "My": those are names too.
_BEFORE_A_NAME = set(
    """the this that a our your their his her its any every each another some no all both when if since until after before under over during without against near
    le la les l un une des du de d au aux à ce cet cette ces mon notre votre leur nos vos leurs chaque tout toute aucun aucune
    dans selon après dès pendant avant sous vers sauf durant malgré jamais hors chez sur avec sans contre entre comme lorsque quand si puis ensuite hier demain""".split()
)
# Everyday words that are surnames too.
_SURNAMES = set("price page law day april may march june august friday sunday base rent rain head long flow stage level sales cash hall major balance bonus figure figures lieu loyer cher low more old work word marchand marchande".split())
_ROLES = names._NOT_NAMES - _SURNAMES | set(
    """preneur subcontractor corporation manager agency authority applicant claimant defendant plaintiff trustee shareholder insurer insured compagnie entreprise gestionnaire directeur directrice propriétaire demandeur
    demanderesse défendeur défenderesse notaire assureur assuré assurée actionnaire actionnaires étudiant étudiante candidat candidate enseignant enseignante professeur professeure faculté université école purchaser council""".split()
)
_FIRST_NAMES = {name.casefold() for name in names.FIRST_NAMES}


def _without_form(value: str) -> tuple[str, int, int, int] | None:
    """The kind, place and priority of the name in "Marie sa" when "sa" is no legal form. None when no name is left, as in "Le Bailleur sa".

    One word too many is better than a name that stays, so only words on two short lists count as everyday words.
    """
    words = [m for m in re.finditer(r"[^\s,]+", _SMALL_FORM.sub("", value))]
    while words and words[0].group().casefold() in _BEFORE_A_NAME:
        words.pop(0)
    if not words or (len(words) == 1 and (len(words[0].group()) == 1 or words[0].group().casefold() in _ROLES)):
        return None
    start, end = words[0].start(), words[-1].end()
    # Only a first name by itself. Of more words, the last would become a surname, as in "Anne Roy and Landlord co-own".
    if len(words) == 1 and words[0].group().casefold() in _FIRST_NAMES:
        return "PERSON", start, end, 78
    # One word with a digit can be a course number. Whether it is one shows when the whole document is read, as for the models.
    return "COMPANY", start, end, 56 if len(words) == 1 and any(c.isdigit() for c in value) else 78


def always(text: str) -> list[Span]:
    """What goes whatever the settings are."""
    out: list[Span] = []
    out += _each(EMAIL, text, "EMAIL", 92)
    out += _each(URL, text, "WEB_ADDRESS", 90)
    out += _each(HANDLE, text, "ACCOUNT_NAME", 88)
    out += _each(HOME_FOLDER, text, "ACCOUNT_NAME", 91)
    out += _each(IP, text, "IP_ADDRESS", 84)
    out += [span for span in _each(IP_LONG, text, "IP_ADDRESS", 84) if _is_address(span.value)]
    out += _each(ID_SHAPES, text, "ID_NUMBER", 86)
    out += [span for span in _each(ID_NAMED, text, "ID_NUMBER", 86) if sum(c.isdigit() for c in span.value) >= 4]
    out += _each(SSN, text, "ID_NUMBER", 86)
    out += _each(BUSINESS_NUMBER, text, "ID_NUMBER", 87)
    for m in IBAN.finditer(text):
        if sum(c.isdigit() for c in m.group()) >= 10:
            out.append(Span(m.start(), m.end(), "ID_NUMBER", 86, m.group()))
    for m in CARD.finditer(text):
        value = m.group().rstrip(" -\u00a0\u202f\u2012\u2013\u2014\u2015")
        if luhn(re.sub(r"\D", "", value)):
            out.append(Span(m.start(), m.start() + len(value), "CARD", 87, value))
    for m in NINE.finditer(text):
        near = text[max(0, m.start() - 60) : m.start()]
        if SIN_WORDS.search(near) or (re.search(r"\D", m.group()) and luhn(re.sub(r"\D", "", m.group()))):
            out.append(Span(m.start(), m.end(), "ID_NUMBER", 86, m.group()))
    out += _phones(text)
    for pattern in (STREET_EN, STREET_FR, PO_BOX, POSTAL_CODE):
        out += _each(pattern, text, "ADDRESS", 76)
    for m in COMPANY.finditer(text):
        cut = _NOT_COMPANY_START.match(m.group())
        start = m.start() + (cut.end() if cut else 0)
        value = text[start : m.end()]
        small = _SMALL_FORM.search(value)
        if small and _NOT_A_FORM[small["form"]].match(text, m.end()):
            left = _without_form(value)
            if left:
                kind, first, last, priority = left
                out.append(Span(start + first, start + last, kind, priority, value[first:last]))
        elif len(value) > 4 and value[0].isupper():
            out.append(Span(start, m.end(), "COMPANY", 78, value))
    out += _each(COMPANY_FRENCH, text, "COMPANY", 77)
    return out


def details(text: str, context: str = "") -> list[Span]:
    """What hide_details covers, apart from job titles."""
    out: list[Span] = []
    out += _each(AMOUNT, text, "AMOUNT", 75)
    out += _each(AMOUNT_WORDS, text, "AMOUNT", 75)
    out += _each(PERCENT, text, "PERCENT", 74)
    out += _each(PERCENT_WORDS, text, "PERCENT", 76)
    out += _each(BIG_IN_WORDS, text, "NUMBER", 60)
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


class _Places:
    """Stretches of a text, for quick questions about one position."""

    def __init__(self, spans: Iterable[tuple[int, int]]) -> None:
        self._starts: list[int] = []
        self._ends: list[int] = []
        for start, end in sorted(spans):
            if self._ends and start <= self._ends[-1]:
                self._ends[-1] = max(end, self._ends[-1])
            else:
                self._starts.append(start)
                self._ends.append(end)

    def __contains__(self, at: int) -> bool:
        found = bisect_right(self._starts, at) - 1
        return found >= 0 and at < self._ends[found]


def any_number(text: str) -> list[Span]:
    plain = _Places(m.span() for m in _STRUCTURE.finditer(text))
    out = []
    for m in ANY_NUMBER.finditer(text):
        value = m.group().rstrip("_")
        if m.start() in plain or _PLAIN_CODES.fullmatch(value) or _BEFORE_PLAIN.search(text[max(0, m.start() - 30) : m.start()]):
            continue
        if re.match(r"(?:ISO|IEC|COVID)\b", value) or (re.fullmatch(r"\d{1,3}(?:[.,]\d+)?", value) and _AFTER_PLAIN.match(text, m.end())):
            continue
        if re.fullmatch(r"\d{1,2}(?::\d{2}){1,2}", value):
            continue  # a time of day
        small = re.fullmatch(r"\d{1,2}(?:[.,]\d)?", value)
        if small and not re.match(rf"{SP}(?:[{LOW}-]+{SP})?[{LOW}-]{{3,}}s\b", text[m.end() : m.end() + 60]):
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
    # A clause number at the start of a line is short. "187 500" and "187" are values.
    rf"^\s*(?:\(?\d{{1,2}}(?:\.\d{{1,2}})*[.)]?|\(?\d{{1,3}}(?:\.\d+)*[.)]|\(?[a-z]\))(?=\s|$)(?!{SP}\d{{3}}(?!\d))"
    rf"|\b(?:section|clause|article|page|chapter|figure|table|step|appendix|annex|schedule|slide|version|chapitre|tableau|étape|annexe|articles|sections|clauses|pages|loi|paragraphe|alinéa){SP}*\d{{1,4}}(?!\d)(?:\.\d+)*(?!{SP}\d{{3}}(?!\d))"
    rf"|\b\d{{1,3}}{SP}?(?:/|of|de|sur){SP}?\d{{1,3}}\b",
    re.I,
)


def numbers_left(text: str, spans: list[Span]) -> int:
    """How many numbers stay in the text, page and clause numbers aside."""
    taken = _Places([*((s.start, s.end) for s in spans), *(m.span() for m in _STRUCTURE.finditer(text))])
    return sum(1 for m in re.finditer(r"\d[\d.,\u00a0\u202f]*", text) if m.start() not in taken)


# Written apart from the patterns above, so that a mistake in those does not hide itself.
_LOOKS_LIKE = {
    "an e-mail address": re.compile(r"[^\s@<>\"']@[^\W\d_][^\s@<>\"']*\.[^\W\d_]{2,}"),
    # Three numbers with only spaces between them can be a row of a table.
    "a phone number": re.compile(
        r"(?<![\d.,/|-])(?:\([2-9]\d{2}\) ?[.\-\u2010-\u2015]? ?|[2-9]\d{2} ?[.\-\u2010-\u2015\u00b7\u2022] ?|[2-9]\d{2}/(?=[2-9]))\d{3} ?[ .\-\u00a0\u2010-\u2015\u00b7\u2022] ?\d{4}(?![\d.,-]*\d)"
        r"|(?<![\w.,/|-])(?:\([2-9]\d{2}\) ?|[2-9]\d{2}[.\-\u2010-\u2015])\d{3}[ .\-\u2010-\u2015]\d{2}[ \-\u2010-\u2015]\d{2}(?![\w.,-]*\d)(?!\w)"
    ),
}


def contact_left(text: str) -> list[str]:
    """What still plainly looks like a way to reach somebody."""
    return [what for what, shape in _LOOKS_LIKE.items() if shape.search(text)]
