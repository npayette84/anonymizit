"""Names in the cells of a workbook, where no sentence around them helps."""

from __future__ import annotations

import re

from .base import Span
from .names import _NOT_NAMES, ordinary

# Words of workbooks that no dictionary has, or that a model takes for a company.
ORDINARY = set(
    """jan feb mar apr jun jul aug sep sept oct nov dec janv févr fév avr juil août déc lun mar mer jeu ven sam dim mon tue wed thu fri sat sun wk wks sem trim
    ytd mtd qtd ltm fy fte pto ot sku upc uom qty qté nb po cc gl ap ar cogs opex capex sga ebit ebitda baiia baii roi irr npv wacc wip pnl tva tps tvq gst hst qst pst rrq rqap ae cpp ei fica
    cad usd eur gbp chf jpy aud mxn cny inr cnc rebar backfill hvac led pvc gps dept emp ref misc approx avg min max est req amt acct desc pct cumul cumulative variance variances subtotal subtotals
    allowance allowances provision provisions accrual accruals accrued prepaid prepaids receivables payables creditors debtors writeoff writeoffs drawdown amortization amortissement depreciation dépréciation
    contrôle contrôles douteuses créances principal intérêts reconciled unreconciled uncleared outstanding headcount backlog onboarding offboarding timesheet timesheets mileage kilométrage parking stationnement
    subcontract subcontractors overhead overheads markup lookup dropdown baseline rework uptime downtime underinsured overinsured insured uninsured calculated calculé calculée collected remitted perçue perçues remise
    versé versée facturé facturée encaissé encaissée comptable nette brut brute forfait forfaitaire cumulatif cumulative pi2 pi3 m2 m3 sqft""".split()
)

_CAPITAL = r"[A-ZÀ-ÖØ-Þ][\w'’]*(?:-[\w'’]+)*"
_REST = rf"(?:(?:du|de|des|de la|de l['’]|d['’]|et|&|La|Le|Les|L['’])[ \u00a0]?)*{_CAPITAL}(?:[ \u00a0](?:(?:du|de|des|de la|et|&)[ \u00a0])?{_CAPITAL})*(?:[ \u00a0](?:inc|ltée|ltd|enr|senc)\b\.?)?"
# "Imprimerie Solstice": in French, the trade stands in front.
_TRADE = re.compile(
    r"(?<!\w)(?:Académie|Aciers?|Ateliers?|Auberge|Boucherie|Boulangerie|Brasserie|Cabinet|Clinique|Constructions?|Distributions?|Ébénisterie|Électricité|Emballages|Énergie|Entreprises|Épicerie|Excavations?|Ferme|Fermes|Fonderie"
    r"|Fondation|Fromagerie|Garage|Groupe|Hôtel|Immeubles|Imprimerie|Librairie|Logiciels|Menuiserie|Meubles|Pâtisserie|Papeterie|Pharmacie|Placements|Plomberie|Quincaillerie|Restaurant|Scierie|Télécom|Toitures?|Traiteur|Transports?|Vignoble)"
    rf"[ \u00a0]{_REST}"
)
# "Juniper Hollow Farms": in English it stands behind. Two ordinary words in front are no name to a model, so these trades say it.
# Not "Freight" or "Roofing": those are lines of a budget too.
_TRADE_EN = re.compile(rf"(?<!\w){_CAPITAL}(?:[ \u00a0]{_CAPITAL}){{1,3}}[ \u00a0](?:Farms|Orchards|Vineyards?|Winery|Marine|Seafoods|Bakery|Brewery|Brewing|Roasters|Couriers|Outfitters)(?!\w)")
# "Résidences du Vallon", "Viaduc des Érables". Not "Résidence principale" or "Pont roulant".
_PROJECT = re.compile(
    rf"(?<!\w)(?:Résidences?|Viaduc|Pont|Tours?|Domaine|Manoir|Complexe|Quartier|Jardins|Îlot|Condos|Villas?|Carrefour|Aréna|Barrage)[ \u00a0](?:du |de la |des |de l['’]|de |d['’])(?:(?:La|Le|Les)[ \u00a0]|L['’])?"
    rf"{_CAPITAL}(?:[ \u00a0]{_CAPITAL})*"
)
# "Duluth plant", "Oakville office"
_SITE = re.compile(rf"(?<!\w)(?P<v>{_CAPITAL}(?:[ \u00a0]{_CAPITAL})?)[ \u00a0](?:office|plant|branch|warehouse|store|site|location|campus|facility|clinic|shop|yard|depot|terminal)\b")
_SITE_FR = re.compile(rf"(?<!\w)(?:[Uu]sine|[Bb]ureau|[Ss]uccursale|[Ee]ntrepôt|[Mm]agasin|[Cc]hantier|[Ss]ite|[Cc]linique) (?:de |d['’]|du )(?P<v>{_CAPITAL}(?:[ \u00a0]{_CAPITAL})?)")
_ADDRESS_CITY = re.compile(rf"(?P<street>\d+[A-Za-z]? [^,\n]{{3,40}}), (?P<v>{_CAPITAL}(?:[ \u00a0]{_CAPITAL})*)")
_NO_SITE = set("the our main head new old home first second third north south east west central regional job per each every total web app work big small on off in at main principal premier deuxième".split())


def named(text: str) -> list[Span]:
    spans = [Span(m.start(), m.end(), "COMPANY", 58, m.group()) for m in _TRADE.finditer(text)]
    for m in _PROJECT.finditer(text):
        # "Tour de Contrôle" is a thing, and "Domaine de Beauport" a name. Without a dictionary, what is not known here is a name.
        *_, link, last = re.split(r"[ \u00a0]", m.group())
        if link != "de" or not (last.casefold() in ORDINARY or ordinary(last, unsure=False)):
            spans.append(Span(m.start(), m.end(), "NAME", 56, m.group()))
    for m in _TRADE_EN.finditer(text):
        # "Total Dairy" and "Net Sales Dairy" are lines of a budget.
        first = re.split(r"[ \u00a0]", m.group())[:-1]
        if not any(word.casefold() in ORDINARY or word.casefold() in _NO_SITE or word.casefold() in _NOT_NAMES for word in first):
            spans.append(Span(m.start(), m.end(), "COMPANY", 58, m.group()))
    for shape in (_SITE, _SITE_FR, _ADDRESS_CITY):
        for m in shape.finditer(text):
            if not any(word.casefold() in _NO_SITE or word.casefold() in ORDINARY for word in m["v"].split()):
                spans.append(Span(m.start("v"), m.end("v"), "PLACE", 52, m["v"]))
    return spans
