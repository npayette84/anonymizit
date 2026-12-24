"""Invented workbooks, each with a list of what has to go, which gaps have to stay and which results have to move.

    python tests/workbooks.py FOLDER 20      write 20 of each kind

The numbers are drawn, the names are made up. No workbook here comes from a real company.
"""

from __future__ import annotations

import datetime
import random
import sys
import warnings
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

PEOPLE = ["Maude Vaillancourt", "Tomasz Wierzbicki", "Adaeze Nwankwo", "Philippe Ouellet", "Greta Holmqvist", "Arjun Deshpande", "Noémie Charbonneau", "Desmond Acheampong", "Ingrid Solberg", "Farid Benkirane", "Colette Hamelin", "Soraya Moussaoui"]
COMPANIES = ["Larkhaven Foods Inc.", "Groupe Tessellia", "Ostrava Metals Ltd.", "Pépinière Sylvabel", "Dunmoor Haulage", "Clarivoix Télécom inc.", "Wrenfield Optics", "Nordelle Cosmétiques", "Harrowgate Plumbing LLC", "Boulangerie Pontorson"]
SITES = ["Rimouski", "Drummondville", "Kelowna", "Moncton", "Saguenay", "Lethbridge"]
TITLES = {"en": ["Payroll Analyst", "Plant Manager", "Senior Buyer", "Controller", "Dispatcher"], "fr": ["Analyste de la paie", "Directrice d'usine", "Acheteur principal", "Contrôleuse", "Répartiteur"]}
LINES = {
    "en": (["Product sales", "Service revenue", "Rentals"], ["Salaries", "Rent", "Travel", "Software", "Insurance", "Marketing", "Legal fees"]),
    "fr": (["Ventes de produits", "Revenus de services", "Locations"], ["Salaires", "Loyer", "Déplacements", "Logiciels", "Assurances", "Publicité", "Honoraires juridiques"]),
}
WORDS = {
    "en": dict(item="Item", budget="Budget", actual="Actual", variance="Variance", pct="% variance", flag="Flag", sales="Total sales", costs="Total costs", profit="Net profit", target="Profit target", gap="Gap to target", total="Total", over="Over", ok="OK",
               customer="Customer", date="Date", invoice="Invoice no", amount="Amount", rep="Sales rep", site="Site", qty="Quantity", price="Unit price", employee="Employee", title="Job title", salary="Salary", last="Last year", raise_="Increase",
               vendor="Vendor", balance="Balance", out="Money out", in_="Money in", text="Description", opening="Opening balance", project="Project", spent="Spent", left="Remaining", manager="Project manager", hours="Hours", rate="Rate", paid="Paid"),
    "fr": dict(item="Poste", budget="Budget", actual="Réel", variance="Écart", pct="% écart", flag="Alerte", sales="Total des ventes", costs="Total des coûts", profit="Bénéfice net", target="Objectif de bénéfice", gap="Écart avec l'objectif", total="Total", over="Dépassé", ok="Correct",
               customer="Client", date="Date", invoice="No de facture", amount="Montant", rep="Représentant", site="Ville", qty="Quantité", price="Prix unitaire", employee="Employé", title="Titre du poste", salary="Salaire", last="An dernier", raise_="Augmentation",
               vendor="Fournisseur", balance="Solde", out="Sorties", in_="Entrées", text="Libellé", opening="Solde d'ouverture", project="Projet", spent="Dépensé", left="Reste", manager="Chargé de projet", hours="Heures", rate="Taux", paid="Payé"),
}


@dataclass
class Made:
    path: Path
    company: str
    hidden: list[str] = field(default_factory=list)  # texts that have to go
    gaps: list[tuple[str, str]] = field(default_factory=list)  # sheet as a number in a text, and cell: the value has to stay
    results: list[tuple[str, str]] = field(default_factory=list)  # the value has to move
    stays: list[str] = field(default_factory=list)  # ordinary words that have to stay
    quantities: str = ""  # columns with numbers that stay, because amounts are multiplied by them


class Maker:
    def __init__(self, seed: int, lang: str) -> None:
        self.random = random.Random(seed)
        self.lang = lang
        self.w = WORDS[lang]
        self.book = openpyxl.Workbook()
        self.book.remove(self.book.active)
        self.people = self.random.sample(PEOPLE, 6)
        self.companies = self.random.sample(COMPANIES, 5)
        self.made = Made(Path(), self.companies[0], [self.companies[0]])

    def sheet(self, name: str):
        return self.book.create_sheet(name)

    def hide(self, *texts: str) -> str:
        self.made.hidden += [t for t in texts if t not in self.made.hidden]
        return texts[0]

    def stay(self, *texts: str) -> None:
        self.made.stays += texts

    def money(self, low: int, high: int, step: float = 100) -> float:
        value = round(self.random.randint(int(low / step), int(high / step)) * step, 2)
        return int(value) if value == int(value) else value

    def gap(self, sheet, cell: str) -> None:
        self.made.gaps.append((str(self.book.index(sheet)), cell))

    def result(self, sheet, cell: str) -> None:
        self.made.results.append((str(self.book.index(sheet)), cell))

    def head(self, sheet, *names: str) -> None:
        sheet.append(names)
        for cell in sheet[sheet.max_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="DDE6F0")


def _format(sheet, cells: str, shape: str) -> None:
    for row in sheet[cells]:
        for cell in row:
            cell.number_format = shape


def budget(m: Maker) -> None:
    """Budget against actual, a target, a chart, colours and a table of colours."""
    w, s = m.w, m.sheet("Budget")
    s["A1"] = {"en": f"{m.companies[0]} budget review", "fr": f"Revue budgétaire de {m.companies[0]}"}[m.lang]
    s["A2"] = {"en": f"Prepared by {m.hide(m.people[0])}", "fr": f"Préparé par {m.hide(m.people[0])}"}[m.lang]
    s.append([])
    m.head(s, w["item"], w["budget"], w["actual"], w["variance"], w["pct"], w["flag"])
    sales, costs = LINES[m.lang]
    costs = costs[: m.random.randint(4, 7)]
    m.stay(*sales, *costs, w["item"], w["budget"], w["actual"])

    def lines(names, low, high):
        first = s.max_row + 1
        for name in names:
            r = s.max_row + 1
            planned = m.money(low, high, 500)
            s.append([name, planned, planned + m.money(-high // 8, high // 8, 50), f"=C{r}-B{r}", f"=IF(B{r}=0,0,D{r}/B{r})", f'=IF(D{r}>5000,"{w["over"]}","{w["ok"]}")'])
            m.gap(s, f"D{r}")
        return first, s.max_row

    def total(name, first, last):
        r = s.max_row + 1
        s.append([name, f"=SUM(B{first}:B{last})", f"=SUM(C{first}:C{last})", f"=C{r}-B{r}", f"=D{r}/B{r}"])
        m.gap(s, f"D{r}")
        return r

    top = total(w["sales"], *lines(sales, 150_000, 900_000))
    bottom = total(w["costs"], *lines(costs, 8_000, 160_000))
    r = s.max_row + 1
    s.append([w["profit"], f"=B{top}-B{bottom}", f"=C{top}-C{bottom}", f"=C{r}-B{r}"])
    m.gap(s, f"D{r}")
    m.result(s, f"B{r}")
    m.result(s, f"C{r}")
    s.append([w["target"], None, m.money(200_000, 400_000, 10_000)])
    s.append([w["gap"], None, f"=C{r}-C{r + 1}"])
    m.gap(s, f"C{r + 2}")
    _format(s, f"B5:D{r + 2}", '#,##0 "$"')
    _format(s, f"E5:E{r}", "0.0%")
    s.conditional_formatting.add(f"D5:D{r}", CellIsRule(operator="greaterThan", formula=["5000"], fill=PatternFill("solid", bgColor="FFC7CE")))
    s.conditional_formatting.add(f"A5:A{r}", FormulaRule(formula=["$D5<0"], font=Font(color="006100")))
    chart = BarChart()
    chart.title = f"{m.companies[0]}: {w['budget']} / {w['actual']}"
    chart.add_data(Reference(s, min_col=2, max_col=3, min_row=4, max_row=bottom), titles_from_data=True)
    chart.set_categories(Reference(s, min_col=1, min_row=5, max_row=bottom))
    s.add_chart(chart, "H4")


def ledger(m: Maker) -> None:
    """Invoices as a table, and a summary by customer on another sheet that carries the name of a customer."""
    w, s = m.w, m.sheet({"en": "Invoices", "fr": "Factures"}[m.lang])
    m.head(s, w["invoice"], w["date"], w["customer"], w["rep"], w["site"], w["amount"], w["paid"], w["balance"])
    start, day = m.random.randint(100_000, 800_000), datetime.date(2024, 1, 8)
    rows = m.random.randint(14, 30)
    for i in range(rows):
        r = s.max_row + 1
        amount = m.money(300, 24_000, 0.05 if i % 3 else 10)
        s.append([start + i * m.random.randint(1, 4), day + datetime.timedelta(i * 3), m.hide(m.random.choice(m.companies)), m.hide(m.random.choice(m.people[:4])), m.hide(m.random.choice(SITES)), amount, amount if i % 4 else 0, f"=F{r}-G{r}"])
        if i % 4 == 0:
            m.hide(str(s.cell(r, 1).value))
    s.add_table(Table(displayName="Sales" if m.lang == "en" else "Ventes", ref=f"A1:H{rows + 1}"))
    _format(s, f"F2:H{rows + 1}", "#,##0.00")
    name = m.companies[1].split()[0]
    t = m.sheet(f"{name} 2024")
    m.head(t, w["customer"], w["total"], w["paid"], w["variance"], "n")
    for company in m.companies:
        r = t.max_row + 1
        t.append([company, f"=SUMIFS({'Sales' if m.lang == 'en' else 'Ventes'}[{w['amount']}],{'Sales' if m.lang == 'en' else 'Ventes'}[{w['customer']}],A{r})",
                  f"=SUMIF('{s.title}'!C:C,A{r},'{s.title}'!G:G)", f"=B{r}-C{r}", f'=COUNTIF(\'{s.title}\'!$C$2:$C${rows + 1},A{r})'])
        m.hide(company)
        m.gap(t, f"D{r}")
    r = t.max_row + 1
    t.append([w["total"], f"=SUM(B2:B{r - 1})", f"=SUM(C2:C{r - 1})", f"=B{r}-C{r}"])
    m.gap(t, f"D{r}")
    t.append([])
    t.append([m.companies[2], f'=SUMIF(\'{s.title}\'!C:C,"{m.companies[2]}",\'{s.title}\'!F:F)', f"=B{r + 2}-B4"])
    m.gap(t, f"C{r + 2}")
    check = DataValidation(type="list", formula1=f"='{t.title}'!$A$2:$A$6")
    check.prompt = f"{m.people[1]}"
    check.promptTitle = w["customer"]
    m.hide(m.people[1])
    s.add_data_validation(check)
    check.add(f"C2:C{rows + 1}")


def staff(m: Maker) -> None:
    """Names, titles and pay."""
    w, s = m.w, m.sheet({"en": "Staff", "fr": "Personnel"}[m.lang])
    s["A1"] = {"en": "Pay review", "fr": "Révision salariale"}[m.lang]
    m.head(s, w["employee"], w["title"], w["last"], w["salary"], w["raise_"], "%")
    for person in m.people:
        r = s.max_row + 1
        last = m.money(48_000, 140_000, 250)
        s.append([m.hide(person), m.hide(m.random.choice(TITLES[m.lang])), last, last + m.money(500, 6_000, 50), f"=D{r}-C{r}", f"=E{r}/C{r}"])
        m.gap(s, f"E{r}")
    r = s.max_row + 1
    s.append([w["total"], None, f"=SUM(C3:C{r - 1})", f"=SUM(D3:D{r - 1})", f"=SUM(E3:E{r - 1})", f"=E{r}/C{r}"])
    m.gap(s, f"E{r}")
    m.result(s, f"D{r}")
    s["A3"].comment = Comment(f"{m.people[5]} leaves in June", m.hide(m.people[4]))
    m.hide(f"{m.people[5]} leaves in June")
    _format(s, f"F3:F{r}", "0.0%")


def quote(m: Maker) -> None:
    """Quantity times price, two offers side by side, tax."""
    w, s = m.w, m.sheet({"en": "Offers", "fr": "Soumissions"}[m.lang])
    s["A1"], s["B1"] = f"{w['vendor']}:", m.hide(m.companies[3])
    s.append([])
    m.head(s, w["item"], w["qty"], f"{w['price']} A", f"{w['amount']} A", f"{w['price']} B", f"{w['amount']} B", w["variance"])
    m.made.quantities = "B"
    items = {"en": ["Steel shelves", "Work lamps", "Folding tables", "Storage boxes"], "fr": ["Étagères en acier", "Lampes de travail", "Tables pliantes", "Boîtes de rangement"]}[m.lang]
    m.stay(*items)
    for item in items:
        r = s.max_row + 1
        price = m.money(8, 480, 0.25)
        s.append([item, m.random.randint(3, 250), price, f"=B{r}*C{r}", round(price * m.random.uniform(0.85, 1.2), 2), f"=B{r}*E{r}", f"=F{r}-D{r}"])
        m.gap(s, f"G{r}")
    r = s.max_row + 1
    s.append([w["total"], None, None, f"=SUM(D4:D{r - 1})", None, f"=SUM(F4:F{r - 1})", f"=F{r}-D{r}"])
    s.append([{"en": "Tax", "fr": "Taxes"}[m.lang], None, 0.14975, f"=D{r}*$C{r + 1}", None, f"=F{r}*$C{r + 1}", f"=F{r + 1}-D{r + 1}"])
    m.gap(s, f"G{r}")
    m.gap(s, f"G{r + 1}")
    m.result(s, f"D{r}")
    _format(s, f"C4:G{r + 1}", "$#,##0.00")
    s.cell(r + 1, 3).number_format = "0.000%"


def cash(m: Maker) -> None:
    """A balance that is carried from line to line, over thousands of possible lines."""
    w, s = m.w, m.sheet({"en": "Bank", "fr": "Banque"}[m.lang])
    m.head(s, w["date"], w["text"], w["out"], w["in_"], w["balance"])
    s.append([datetime.date(2024, 5, 1), w["opening"], None, None, m.money(9_000, 60_000, 0.01)])
    for i in range(m.random.randint(12, 40)):
        r = s.max_row + 1
        out = i % 3 != 0
        text = {"en": f"Payment to {m.companies[i % 5]}", "fr": f"Paiement à {m.companies[i % 5]}"}[m.lang] if out else {"en": "Deposit", "fr": "Dépôt"}[m.lang]
        s.append([datetime.date(2024, 5, 1) + datetime.timedelta(i), text, m.money(40, 3_000, 0.01) if out else None, None if out else m.money(900, 9_000, 0.01), f"=E{r - 1}-C{r}+D{r}"])
    m.hide(*m.companies)
    m.result(s, f"E{s.max_row}")
    chart = LineChart()
    chart.add_data(Reference(s, min_col=5, min_row=1, max_row=s.max_row), titles_from_data=True)
    s.add_chart(chart, "H2")


def projects(m: Maker) -> None:
    """Hours at a rate, what is left of each budget, and named cells."""
    w, s = m.w, m.sheet({"en": "Projects", "fr": "Projets"}[m.lang])
    m.head(s, w["project"], w["manager"], w["hours"], w["rate"], w["spent"], w["budget"], w["left"])
    m.made.quantities = "C"
    for i, name in enumerate(["Falconridge", "Lumenis", "Ravenscar", "Brumeval"]):
        r = s.max_row + 1
        s.append([m.hide(name), m.hide(m.people[i]), m.random.randint(40, 900), m.money(65, 190, 5), f"=C{r}*D{r}", m.money(60_000, 220_000, 1000), f"=F{r}-E{r}"])
        m.gap(s, f"G{r}")
    r = s.max_row + 1
    s.append([w["total"], None, f"=SUM(C2:C{r - 1})", None, f"=SUM(E2:E{r - 1})", f"=SUM(F2:F{r - 1})", f"=F{r}-E{r}"])
    m.gap(s, f"G{r}")
    word = m.hide(m.companies[0].split()[0] if m.companies[0].split()[0] not in {"Groupe"} else m.companies[0].split()[1])
    m.book.defined_names[f"{word}_Total"] = DefinedName(f"{word}_Total", attr_text=f"'{s.title}'!$F${r}")
    t = m.sheet({"en": "Summary", "fr": "Sommaire"}[m.lang])
    t.append([w["budget"], f"={word}_Total"])
    t.append([w["spent"], f"='{s.title}'!E{r}"])
    t.append([w["variance"], "=B1-B2"])
    m.gap(t, "B3")
    t.sheet_state = "hidden" if m.random.random() < 0.5 else "visible"


def months(m: Maker) -> None:
    """Months side by side, growth from one to the next, a sheet for each year and the change between the years."""
    w = m.w
    names = {"en": "January February March April May June", "fr": "janvier février mars avril mai juin"}[m.lang].split()
    sales, costs = LINES[m.lang]
    m.stay(*sales, *costs[:4])
    sheets = []
    for year in ("2023", "2024"):
        s = m.sheet(year)
        sheets.append(s)
        m.head(s, w["item"], *names, w["total"])
        for name in [*sales, *costs[:4]]:
            r = s.max_row + 1
            base = m.money(20_000, 90_000, 100)
            sign = 1 if name in sales else -1  # costs are negative here
            s.append([name, *(sign * (base + m.money(-3_000, 3_000, 10)) for _ in names), f"=SUM(B{r}:G{r})"])
        r = s.max_row + 1
        s.append([w["profit"], *(f"=SUM({c}2:{c}{r - 1})" for c in "BCDEFGH")])
        m.result(s, f"H{r}")
        _format(s, f"B2:H{r}", "#,##0;[Red]-#,##0")
    t = m.sheet({"en": "Change", "fr": "Variation"}[m.lang])
    m.head(t, w["item"], "2023", "2024", w["variance"], "%")
    for r in range(2, 10):
        t.append([f"='2024'!A{r}", f"='2023'!H{r}", f"='2024'!H{r}", f"=C{r}-B{r}", f"=C{r}/B{r}-1"])
        m.gap(t, f"D{r}")


KINDS = {"budget": budget, "ledger": ledger, "staff": staff, "quote": quote, "cash": cash, "projects": projects, "months": months}


def make(kind: str, seed: int, folder: Path) -> Made:
    lang = "en" if seed % 2 == 0 else "fr"
    m = Maker(seed * 31 + sorted(KINDS).index(kind), lang)
    KINDS[kind](m)
    m.book.properties.creator = m.people[0]
    m.book.properties.title = m.companies[0]
    m.made.path = folder / f"{kind}-{seed}.xlsx"
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        m.book.save(m.made.path)
    return m.made


if __name__ == "__main__":
    place = Path(sys.argv[1])
    place.mkdir(parents=True, exist_ok=True)
    for number in range(int(sys.argv[2])):
        for one in KINDS:
            print(make(one, number, place).path)
