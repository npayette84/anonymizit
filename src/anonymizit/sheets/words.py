"""What the words beside and above a number say about it, in English and French."""

from __future__ import annotations

import re
from bisect import bisect_left

from ..labels import plain
from .book import Book, Cell


def _words(*lines: str) -> re.Pattern:
    return re.compile(r"\b(?:" + "|".join(lines) + r")\b")


# All of these are compared without accents and in small letters.
GAP = _words(
    r"varianc\w*|variation\w*|var|differences?|diff|gaps?|delta|change|vs|versus|against|over under|shortfall|increase|decrease|growth|deviation|savings?|δ|above|below|minus|less than|compared?",
    r"ecarts?|differentiel|hausse|baisse|augmentation|diminution|croissance|evolution|contre|manque a gagner|economies?|par rapport|depassement|moins",
)
RESULT = _words(
    r"profits?|margins?|net|incomes?|earnings|ebitd?a?|surplus|deficit|loss|cash|closing|ending|book value|equity|contribution|gross|subtotal|total",
    r"benefices?|marges?|resultats?|encaisse|tresorerie|cloture|excedent|pertes?|baiia|baii|valeur comptable|brute?|liquidites?|sous total",
)
QUANTITY = _words(
    r"qty|quantit\w+|units?|hours?|hrs?|days|weeks|months|years|headcount|employees?|staff|fte|people|count|volume|weight|kg|km|miles|pieces|items|nb|number of \w+|nbr",
    r"qte|unites?|heures?|jours|semaines|nombre de mois|annees|ans|effectifs?|employes?|etp|personnes|nombre|poids|articles",
)
MONEY = _words(
    r"price|cost|costs|rate|amounts?|fees?|salar\w+|wages?|pay|revenues?|sales|budget|actual|forecast|spend|spent|expenses?|cad|usd|eur|dollars?|invoiced|paid|total",
    r"prix|couts?|tarifs?|montants?|frais|honoraires|salaires?|revenus?|ventes|reel|previsions?|depenses?|paye",
)
# Columns whose numbers name something instead of counting it.
CODE = _words(
    r"id|ids|code|number|no|num|ref|reference|account|acct|invoice|po|order|contract|gl|sku|phone|tel|mobile|fax|sin|ssn|employee id|client id|customer id|postal|zip|serial|card|claim|policy|file|ticket|project",
    r"numero|n|compte|facture|commande|contrat|matricule|telephone|cellulaire|nas|dossier|carte|projet|police|serie",
)
RATE = _words(r"rate|share|percent|percentage|pct|factor|ratio|probability|discount|tax|margin|growth|taux|part|pourcentage|facteur|probabilite|rabais|taxe|marge|croissance")
YEAR = _words(r"years?|fy|fiscal|annees?|ans?|exercices?|period|periode")
INDEX = _words(r"line|row|item|rank|no|n|num|number|week|month|day|quarter|period|step|version|ligne|rang|semaine|mois|jour|trimestre|periode|etape")

# A column with one of these heads lists names, also when nobody would take the word below for one.
NAME_HEADS = (
    ("PERSON", r"(?:full |first |last |family |sur)?name|(?:employee|staff|contact|(?:project |account |sales |site |office |general |product )?manager|owner|approver|preparer|consultant|associate|supervisor|rep|sales rep|driver|patient|tenant|resource|assignee|requester|buyer)(?: names?)?"
               r"|(?:approved|prepared|reviewed|requested|submitted|assigned|created|updated|entered) (?:by|to)|nom|prenom|nom complet|nom de famille|(?:employe|responsable|representant|(?:charge|chef|responsable|gestionnaire) de (?:projet|compte|produit)|gestionnaire|directeur|consultant|contact|titulaire|chauffeur|acheteur|demandeur)(?:e)?s?"
               r"|(?:approuve|prepare|revise|demande|soumis|assigne|cree) (?:par|a)|nom de l employee?"),
    ("COMPANY", r"(?:client|customer|vendor|supplier|company|payee|payer|partner|subcontractor|contractor|manufacturer|carrier|counterparty|lender|landlord|insurer|competitor|bank|organi[sz]ation|firm|merchant|distributor)s?(?: names?)?"
                r"|(?:client|fournisseur|entreprise|compagnie|societe|beneficiaire|partenaire|sous traitant|fabricant|transporteur|preteur|locateur|assureur|concurrent|banque|organisation|distributeur|marchand)s?|nom du (?:client|fournisseur)|legal entity|entity|entite|subsidiary|filiale"),
    ("PRODUCT", r"(?:product|brand|product line|trade ?name)s?(?: names?)?|(?:produit|marque|gamme)s?|nom du produit"),
    ("PLACE", r"(?:site|location|city|town|plant|branch|store|office|warehouse|facility|building|property|destination|origin)s?(?: names?)?|(?:ville|usine|succursale|magasin|bureau|entrepot|immeuble|emplacement|etablissement)s?"),
    ("NAME", r"(?:project|program|initiative|campaign|deal|engagement|portfolio)s?(?: names?)?|(?:projet|programme|campagne|mandat|initiative)s?|nom du projet"),
    ("ADDRESS", r"(?:street |mailing |billing |shipping )?address(?:es)?|adresses?"),
    ("JOB_TITLE", r"job titles?|titles?|positions?|roles?|job|occupation|poste (?:occupe|actuel)|titre(?: du poste| d emploi)?|fonctions?"),
)
_NAME_HEADS = [(kind, re.compile(shape)) for kind, shape in NAME_HEADS]
# In such a column, these are no names.
NO_NAME = re.compile(
    r"(?:sub ?|grand )?totals?|sous total|total general|n a|na|none|other|others|various|misc(?:ellaneous)?|unknown|tbd|tbc|pending|vacant|all|average|new|yes|no|open|closed|aucune?|autres?|divers|inconnue?|vide|tous|toutes|moyenne|oui|non|a determiner|a combler|nouveau"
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

    def heading(self, cell: Cell) -> str:
        """The nearest text above that stands in a row of heads. A title or the name of a section stands alone in its row."""
        items, left = self._above[cell[0]].get(cell[2], []), self._left[cell[0]]
        for at in range(bisect_left(items, (cell[1],)) - 1, -1, -1):
            if len(left[items[at][0]]) > 1:
                return items[at][1]
        return ""


def says(shape: re.Pattern, text: str) -> bool:
    return bool(shape.search(plain(text)))
