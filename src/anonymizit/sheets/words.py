"""What the words beside and above a number say about it, in English and French."""

from __future__ import annotations

import re
from bisect import bisect_left

from ..finders.patterns import MONTHS, SIN_WORDS
from ..labels import plain
from .book import Book, Cell


def _words(*lines: str) -> re.Pattern:
    return re.compile(r"\b(?:" + "|".join(lines) + r")\b")


# All of these are compared without accents and in small letters.
GAP = _words(
    r"varianc\w*|variation\w*|var|differences?|diff|gaps?|delta|change|vs|versus|against|over under|shortfall|increase|decrease|growth|deviation|savings?|δ|above|below|minus|less than|compared?|headroom|remaining|left|available|unspent|to go",
    r"ecarts?|differentiel|hausse|baisse|augmentation|diminution|croissance|evolution|contre|manque a gagner|economies?|par rapport|depassement|moins|marge de manoeuvre|reste|restante?s?|disponibles?",
)
RESULT = _words(
    r"profits?|margins?|net|incomes?|earnings|ebitd?a?|surplus|deficit|loss|cash|closing|ending|book value|equity|contribution|gross|subtotal|total",
    r"benefices?|marges?|resultats?|encaisse|tresorerie|cloture|excedent|pertes?|baiia|baii|valeur comptable|brute?|liquidites?|sous total",
)
QUANTITY = _words(
    r"qty|quantit\w+|units?|hours?|hrs?|days|weeks|months|years|headcount|employees?|staff|fte|people|count|volume|weight|kg|km|miles|pieces|items|sq ft|sqft|sf|square feet|area|seats|beds|nights|tonnes?|tons|litres?|gallons|lbs|life|term|nb|number of \w+|nbr",
    r"qte|unites?|heures?|jours|semaines|nombre de mois|annees|ans|effectifs?|employes?|etp|personnes|nombre|poids|articles|pi2|superficie|places|lits|nuits|duree|vie utile",
)
MONEY = _words(
    r"price|cost|costs|rate|amounts?|fees?|salar\w+|wages?|pay|revenues?|sales|budget|actual|forecast|spend|spent|expenses?|cad|usd|eur|dollars?|invoiced|paid|total|values?|balance|rent|due|costs?|budgeted|owing|bonus|commissions?",
    r"prix|couts?|tarifs?|montants?|frais|honoraires|salaires?|revenus?|ventes|reel|previsions?|depenses?|paye|valeurs?|soldes?|loyers?|du|primes?",
)
# Columns whose numbers name something instead of counting it: "Invoice no", "Compte", "ID". Not "Contract value".
_NUMBERED = (
    r"account|acct|invoice|bill|po|purchase order|order|contract|gl|g l|gl account|g l account|g l s4|g l ecc|company|co|sku|item|product|part|serial|phone|telephone|tel|mobile|cell|fax|sin|ssn|employee|emp|user|client|customer|vendor|supplier|member|patient|student|card|claim|policy|file|case|ticket|project|job|cost cent(?:er|re)|unit|social insurance|social security|passport|health card|driver s? ?licen[cs]e"
    r"|compte|facture|commande|bon de commande|contrat|client|fournisseur|employe|membre|patient|etudiant|carte|reclamation|police|dossier|projet|piece|produit|article|cellulaire|telecopieur|nas|centre de couts|assurance sociale|assurance maladie|passeport|permis de conduire"
)
CODE = re.compile(
    rf"(?:id|ids|code|codes|no|nos|num|number|numero|nbr|matricule|persno|pin|co code|company code|g l acct|g l s4 acct|g l ecc acct|g l account|gl acct|gl account|s4 acct|ecc acct|reference|ref|postal code|zip|zip code|account|acct|invoice|po|gl|g l|sku|phone|telephone|tel|mobile|cell|fax|sin|ssn|serial|compte|facture|commande|cellulaire|telecopieur|nas|code postal|tracking)"
    rf"|(?:{_NUMBERED}) (?:id|ids|code|codes|no|nos|num|number|numbers|nbr|n|acct|account|ref|reference)|(?:id|no|n|num|numero|code|ref|reference|number) (?:(?:de|du|d|of|the|la|l) )*(?:{_NUMBERED})s?"
)
# "Employee ID", "Staff no", "Matricule": the number of one person, in whatever format it is written.
_PERSON_CODE = re.compile(
    r"matricule|persno|(?:employee|emp|staff|worker|personnel|payroll|employe) (?:id|code|no|num|number|numero|nbr|ref|reference)|(?:id|numero|code|matricule) (?:(?:de|du|d|of|the|la|l) )*(?:employee?|staff|worker|personnel)s?|no (?:(?:de|du|d|la|l) )+employes?"
)
# "Number of employees", "No. of staff": how many there are.
_HEADCOUNT = re.compile(r"(?:no|nos|num|number|nbr|n) of (?:the )?(?:employee|emp|staff|worker|personnel)s?")
_PHONE = re.compile(r"(?:(?:home|work|office|cell|mobile) )?(?:phone|telephone|tel|mobile|cell|fax|cellulaire|telecopieur)(?: (?:no|number|numero))?")
_CONTRIBUTION = _words(r"contributions?|premiums?|benefits?|deductions?|withh\w+|cotisations?|prestations?|retenues?")
# Explicit ERP/accounting ID headings where 4-digit codes (like Company Code 2355) are also sensitive IDs.
SHORT_CODE = _words(r"co code|company code|persno|pin|g l acct|g l s4 acct|g l ecc acct|g l account|gl acct|gl account|s4 acct|ecc acct")
_NUMBER_SIGN = re.compile(r"(?<=\w)\s*#\s*:?\s*$")  # "Employee #". Not "# of employees", which counts them
# "3/15/2024", "15 mars 2024" and "12%" inside a formula. The dates and rates in the cells stay, so these have to stay too.
DAY = re.compile(rf"\d{{1,4}}[-/.]\d{{1,2}}[-/.]\d{{1,4}}(?:[ T]\d\d?:\d\d(?::\d\d)?)?|\d{{1,2}}[ -](?:{MONTHS})\.?[ -,]*(?:\d{{2,4}})?|(?:{MONTHS})\.? \d{{1,2}}(?:,? \d{{4}})?|(?:{MONTHS})\.?[ -]\d{{2,4}}|\d+(?:[.,]\d+)? ?%", re.I)
BIRTH = _words(r"birth(?!s\b)\w*|dob|d o b|born", r"naissance|naiss|nee? (?:e )?le|ddn|anniversaire")
BIRTH_YEAR = _words(r"birth (?:years?|date)|birthdate|(?:years?|date) of birth|born|yob|dob|d o b", r"(?:annees?|date) (?:de )?naissance|nee? (?:e )?(?:en|le)|ddn")
RATE = _words(r"rate|share|percent|percentage|pct|factor|ratio|probability|discount|tax|margin|growth|taux|part|pourcentage|facteur|probabilite|rabais|taxe|marge|croissance")
YEAR = _words(r"years?|fy|fiscal|annees?|ans?|exercices?|period|periode")
INDEX = _words(r"line|row|item|rank|no|n|num|number|week|month|day|quarter|period|step|version|ligne|rang|semaine|mois|jour|trimestre|periode|etape")

# A column with one of these heads lists names, also when nobody would take the word below for one.
NAME_HEADS = (
    ("PERSON", r"(?:full |first |last |family |sur)?name|(?:employee|staff|contact|(?:project |account |sales |site |office |general |product )?manager|owner|approver|preparer|consultant|associate|supervisor|rep|sales rep|driver|patient|tenant|resource|assignee|requester|buyer)(?: names?)?"
               r"|(?:approved|prepared|reviewed|requested|submitted|assigned|created|updated|entered) (?:by|to)|nom|prenom|nom complet|nom de famille|(?:employe|responsable|representant|(?:charge|chef|responsable|gestionnaire) de (?:projet|compte|produit)|gestionnaire|directeur|consultant|contact|titulaire|chauffeur|acheteur|demandeur)(?:e)?s?"
               r"|(?:approuve|prepare|revise|demande|soumis|assigne|cree) (?:par|a)|nom de l employee?"),
    ("COMPANY", r"(?:client|customer|vendor|supplier|company|company code|payee|payer|partner|subcontractor|contractor|manufacturer|carrier|counterparty|lender|borrower|funder|grantor|grantee|recipient|sponsor|donor|landlord|insurer|competitor|bank|organi[sz]ation|firm|merchant|distributor)s?(?: names?)?"
                r"|organi[sz]ation unit|org unit|department|dept"
                r"|(?:client|fournisseur|entreprise|compagnie|societe|beneficiaire|bailleur de fonds|subventionnaire|commanditaire|donateur|emprunteur|partenaire|sous traitant|fabricant|transporteur|preteur|locateur|assureur|concurrent|banque|organisation|distributeur|marchand)s?|nom du (?:client|fournisseur)|legal entity|entity|entite|subsidiary|filiale"),
    ("PRODUCT", r"(?:product|brand|product line|trade ?name)s?(?: names?)?|(?:produit|marque|gamme)s?|nom du produit"),
    ("PLACE", r"(?:site|territory|region|location|city|town|plant|branch|store|office|warehouse|facility|building|property|destination|origin)s?(?: names?)?|(?:ville|territoire|region|usine|succursale|magasin|bureau|entrepot|immeuble|emplacement|etablissement)s?"),
    ("NAME", r"(?:project|program|initiative|campaign|deal|engagement|mandate|matter|job|contract|portfolio)s?(?: names?)?|(?:g l|gl) (?:account|acct) (?:long )?name|(?:projet|programme|campagne|mandat|initiative)s?|nom du projet"),
    ("ADDRESS", r"(?:street |mailing |billing |shipping )?address(?:es)?|adresses?"),
    ("JOB_TITLE", r"job titles?|titles?|positions?(?: text)?|roles?|job|occupation|poste (?:occupe|actuel)|titre(?: du poste| d emploi)?|fonctions?"),
)
_NAME_HEADS = [(kind, re.compile(shape)) for kind, shape in NAME_HEADS]
# In such a column, these are no names.
NO_NAME = re.compile(
    r"(?:allowance|provision|reserve|balance|discount|adjustment|rate|taux|percent|gap|variance|ecart|difference|credit|avoir|solde|rabais|check|controle|calculated|calcule|overall|autre)(?: .*)?|.* (?:rate|total)|(?:sub ?|grand )?totals?|sous total|total general|n a|na|none|other|others|various|misc(?:ellaneous)?|unknown|tbd|tbc|pending|vacant|all|average|new|yes|no|open|closed|aucune?|autres?|divers|inconnue?|vide|tous|toutes|moyenne|oui|non|a determiner|a combler|nouveau"
)


def name_head(text: str) -> str | None:
    words = plain(text)
    return next((kind for kind, shape in _NAME_HEADS if shape.fullmatch(words)), None)


class Labels:
    """The nearest text above a cell and to the left of it."""

    def __init__(self, book: Book) -> None:
        self._book = book
        self._above: list[dict[int, list[tuple[int, str]]]] = []
        self._left: list[dict[int, list[tuple[int, str]]]] = []
        for sheet in book.sheets:
            above: dict[int, list[tuple[int, str]]] = {}
            left: dict[int, list[tuple[int, str]]] = {}
            for (row, column), value in sheet.values.items():
                if isinstance(value, str) and value.strip():
                    above.setdefault(column, []).append((row, value))
                    left.setdefault(row, []).append((column, value))
            for lists in (above, left):
                for items in lists.values():
                    items.sort()
            self._above.append(above)
            self._left.append(left)

    @staticmethod
    def _before(items: list[tuple[int, str]], at: int) -> str:
        found = bisect_left(items, (at,))
        return items[found - 1][1] if found else ""

    def above(self, cell: Cell) -> str:
        return self._before(self._above[cell[0]].get(cell[2], []), cell[1])

    def left(self, cell: Cell) -> str:
        return self._before(self._left[cell[0]].get(cell[1], []), cell[2])

    def beside(self, cell: Cell) -> str:
        """The text in the very next cell to the left."""
        value = self._book.sheets[cell[0]].values.get((cell[1], cell[2] - 1))
        return value if isinstance(value, str) else ""

    def heading(self, cell: Cell) -> str:
        """The nearest text above that stands in a row of heads. A title or the name of a section stands alone in its row."""
        items, left = self._above[cell[0]].get(cell[2], []), self._left[cell[0]]
        for at in range(bisect_left(items, (cell[1],)) - 1, -1, -1):
            if len(left[items[at][0]]) > 1:
                return items[at][1]
        return ""


def is_code(text: str) -> bool:
    head = plain(_NUMBER_SIGN.sub(" no", text))
    return bool(CODE.fullmatch(head)) and not _HEADCOUNT.fullmatch(head)


def names_a_person(text: str, value: float, shape: str) -> bool:
    """Whether a whole number under or behind this text is the insurance, employee or phone number of somebody. "SIN premiums" are an amount,
    and so is "Social security" beside 1,250,000: written like an amount, only nine digits make an insurance number."""
    head = plain(_NUMBER_SIGN.sub(" no", text))
    if SIN_WORDS.search(head):
        return (10**8 if shape == "number" else 10**6) <= value < 10**9 and not (MONEY.search(head) or _CONTRIBUTION.search(head))
    return bool(_PERSON_CODE.fullmatch(head) or (10**9 <= value < 10**11 and _PHONE.fullmatch(head)))


def says(shape: re.Pattern, text: str) -> bool:
    return bool(shape.search(plain(text)))
