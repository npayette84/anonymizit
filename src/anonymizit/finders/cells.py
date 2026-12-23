"""Names in the cells of a workbook, where no sentence around them helps."""

from __future__ import annotations

import re

from .base import Span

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

_CAPITAL = r"[A-ZÀ-ÖØ-Þ][\w'’]*(?:-[A-ZÀ-ÖØ-Þ]?[\w'’]+)*"
_REST = rf"(?:(?:du|de|des|de la|de l['’]|d['’]|et|&|La|Le|Les|L['’])[ \u00a0]?)*{_CAPITAL}(?:[ \u00a0](?:(?:du|de|des|de la|et|&)[ \u00a0])?{_CAPITAL})*(?:[ \u00a0](?:inc|ltée|ltd|enr|senc)\b\.?)?"
# "Imprimerie Solstice": in French, the trade stands in front.
_TRADE = re.compile(
    r"(?<!\w)(?:Académie|Aciers?|Ateliers?|Auberge|Boucherie|Boulangerie|Brasserie|Cabinet|Clinique|Constructions?|Distributions?|Ébénisterie|Électricité|Emballages|Énergie|Entreprises|Épicerie|Excavations?|Ferme|Fermes|Fonderie"
    r"|Fondation|Fromagerie|Garage|Groupe|Hôtel|Immeubles|Imprimerie|Librairie|Logiciels|Menuiserie|Meubles|Pâtisserie|Papeterie|Pharmacie|Placements|Plomberie|Quincaillerie|Restaurant|Scierie|Télécom|Toitures?|Traiteur|Transports?|Vignoble)"
    rf"[ \u00a0]{_REST}"
)
# "Duluth plant", "Oakville office"
_SITE = re.compile(rf"(?<!\w)(?P<v>{_CAPITAL}(?:[ \u00a0]{_CAPITAL})?)[ \u00a0](?:office|plant|branch|warehouse|store|site|location|campus|facility|clinic|shop|yard|depot|terminal)\b")
_SITE_FR = re.compile(rf"(?<!\w)(?:[Uu]sine|[Bb]ureau|[Ss]uccursale|[Ee]ntrepôt|[Mm]agasin|[Cc]hantier|[Ss]ite|[Cc]linique) (?:de |d['’]|du )(?P<v>{_CAPITAL}(?:[ \u00a0]{_CAPITAL})?)")
_ADDRESS_CITY = re.compile(rf"(?P<street>\d+[A-Za-z]? [^,\n]{{3,40}}), (?P<v>{_CAPITAL}(?:[ \u00a0]{_CAPITAL})*)")
_NO_SITE = set("the our main head new old home first second third north south east west central regional job per each every total web app work big small on off in at main principal premier deuxième".split())


def named(text: str) -> list[Span]:
    spans = [Span(m.start(), m.end(), "COMPANY", 58, m.group()) for m in _TRADE.finditer(text)]
    for shape in (_SITE, _SITE_FR, _ADDRESS_CITY):
        for m in shape.finditer(text):
            if not any(word.casefold() in _NO_SITE or word.casefold() in ORDINARY for word in m["v"].split()):
                spans.append(Span(m.start("v"), m.end("v"), "PLACE", 52, m["v"]))
    return spans
