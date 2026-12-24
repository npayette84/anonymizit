"""Pivot tables: they still work in the result, over the cleaned cells, and nothing that they remember gets through. All data is invented."""

import datetime
import re
import shutil
import subprocess
import time

import openpyxl
import pytest
from pivot_files import MAIN, Made, Pivot, Shown, Wrong, add_part, make, pack, parts, table_of, wrong_cells

from anonymizit import anonymize
from anonymizit.sheets.book import Area
from anonymizit.sheets.formula import Error
from anonymizit.sheets.order import as_shown, labels_in_order
from anonymizit.sheets.pivot import Budget, Cache, Data, Field, Line, NotKnown, Table

CLIENTS = ["Zentrix Corp", "Quillfeather", "Odonata Ltd", "Marlow Glass"]
TABLE = [["Client", "Region", "Year", "Sales", "Cost"], *([CLIENTS[i % 4], ("East", "West")[i // 3 % 2], 2023 + i % 3, 1000 + 137 * i, 500 + 61 * i] for i in range(16))]
SALES, COST = ("Sales", "sum"), ("Cost", "average")
CACHE, DEFINITION = "xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotTables/pivotTable1.xml"
REPORT = "xl/worksheets/sheet2.xml"


class Out:
    def __init__(self, path, report):
        self.path, self.parts, self.report = path, parts(path), report
        raw = [data.decode("utf-8", "ignore") for name, data in self.parts.items() if "theme" not in name]
        self.text = "\n".join(raw + [re.sub(r"<[^>]+>", "", text) for text in raw])
        self.pivots = [name for name in self.parts if re.fullmatch(r"xl/pivotTables/\w+\.xml", name)]
        self.xml = "\n".join(self.parts[name].decode() for name in self.parts if "ivot" in name)

    def shown(self, place, sheet="Report"):
        return openpyxl.load_workbook(self.path, data_only=True)[sheet][place].value

    def formula(self, place, sheet="Report"):
        return openpyxl.load_workbook(self.path)[sheet][place].value

    def said(self, words):
        return any(words in line for line in self.report.to_review)


@pytest.fixture
def go(tmp_path):
    """Makes the workbook, anonymizes it, and works out anew what each pivot table that stayed has to show."""

    def run(table, *pivots, options=None, right=True, **more):
        source = make(tmp_path / "in.xlsx", table, *pivots, **more)
        result = anonymize(source, tmp_path / "out.xlsx", find_names=False, ocr=False, **(options or {}))
        out = Out(result.output, result.report)
        if right:
            before = [[value[1] if isinstance(value, tuple) else value for value in row] for row in table]
            assert not [line for pivot in pivots for line in wrong_cells(out.path, before, pivot)]
        return out

    return run


def swap(name, old, new):
    def change(held):
        assert old.encode() in held[name], (old, held[name][:3000])
        held[name] = held[name].replace(old.encode(), new.encode(), 1)

    return change


# --- what stays ---------------------------------------------------------------------------------------------------


@pytest.mark.parametrize("layout", ["compact", "outline", "tabular"])
@pytest.mark.parametrize("rows,columns,data", [(["Client"], [], [SALES]), (["Region", "Client"], ["Year"], [SALES, COST]), (["Region", "Client"], [], [("Sales", "max"), ("Cost", "min"), ("Sales", "count")]), (["Client"], ["Region", "Year"], [SALES])])
def test_a_pivot_table_still_works_over_the_cleaned_cells(go, layout, rows, columns, data):
    out = go(TABLE, Pivot(rows, data, columns, layout=layout))
    assert out.pivots == [DEFINITION]
    assert b'refreshOnLoad="1"' in out.parts[CACHE] and b'<worksheetSource ref="A1:E17" sheet="Data"/>' in out.parts[CACHE]
    sales = {row[3] for row in TABLE[1:]}
    assert not sales & {row[3] for row in table_of(out.path)[1:]}


def test_filters_above_and_items_that_somebody_took_out(go):
    out = go(TABLE, Pivot(["Client"], [SALES], ["Year"], pages={"Region": "East"}, hidden={"Client": ["Zentrix Corp"], "Year": [2024]}, at=(6, 1)))
    now = {a[0]: b[0] for a, b in zip(TABLE, table_of(out.path))}
    items = re.search(r'axis="axisRow".*?</items>', out.xml)[0]
    listed = re.findall(r'<s v="([^"]*)"/>', out.parts[CACHE].decode())
    assert out.pivots and listed.index(now["Zentrix Corp"]) == int(re.search(r'<item (?:h="1" x="(\d+)"|x="(\d+)" h="1")', items).group(2))
    assert re.search(r'<pageField fld="1" item="\d" hier="-1"/>', out.xml) and 'h="1"' in re.search(r'axis="axisCol".*?</items>', out.xml)[0]


def test_a_filter_with_several_items(go):
    assert go(TABLE, Pivot(["Client"], [SALES], pages={"Region": None}, hidden={"Region": ["West"]}, at=(6, 0))).pivots


@pytest.mark.parametrize("share", ["percentOfTotal", "percentOfRow", "percentOfCol"])
def test_shares_of_a_total(go, share):
    assert go(TABLE, Pivot(["Client"], [SALES], ["Region"], share=share)).pivots


@pytest.mark.parametrize("function", ["product", "stdDev", "countNums"])
def test_other_functions(go, function):
    assert go([[*row[:3], row[3] if row[3] == "Sales" else row[3] % 97 + 11, row[4]] for row in TABLE], Pivot(["Region"], [("Sales", function)])).pivots


def test_two_pivot_tables_and_only_shown(go):
    assert len(go(TABLE, Pivot(["Client"], [SALES]), Pivot([], [SALES, COST], at=(3, 10))).pivots) == 2


def test_empty_cells_in_the_source(go):
    table = [list(row) for row in TABLE]
    table[3][1] = table[5][3] = table[9][3] = None
    out = go(table, Pivot(["Region"], [SALES, ("Sales", "count")]))
    assert out.pivots and "<m/>" in out.xml


def test_accounts_in_front_of_the_lines_read_like_those_in_the_source(go):
    table = [["Account no", "Sales"], *([440210 + 111 * (i % 4), 1000 + 137 * i] for i in range(12))]
    out = go(table, Pivot(["Account no"], [SALES]), Pivot(["Account no", "Sales"], [("Sales", "count")], layout="tabular", at=(3, 6)))
    assert len(out.pivots) == 2 and not re.search("440210|440321|440432|440543", out.text)


def test_the_source_is_a_table_with_formulas_and_another_name(go):
    def more(book, data, front):
        data.add_table(0, 0, 16, 5, {"name": "QuillSales", "columns": [{"header": h} for h in [*TABLE[0], "Margin"]]})

    table = [[*TABLE[0], "Margin"], *([*row, (f"=D{i}-E{i}", row[3] - row[4])] for i, row in enumerate(TABLE[1:], 2))]
    pivot = Pivot(["Client"], [("Margin", "sum")], source='name="QuillSales"')
    out = go(table, pivot, more=more, options={"known_names": ["Quill"]})
    assert out.pivots and 'worksheetSource name="Name_1"' in out.xml and "Quill" not in out.text


def test_the_source_is_a_name_for_some_cells(go):
    out = go(TABLE, Pivot(["Client"], [SALES], source='name="AllSales"'), more=lambda book, data, front: book.define_name("AllSales", "=OFFSET(Data!$A$1,0,0,17,5)"))
    assert out.pivots and 'worksheetSource name="AllSales"' in out.xml


def test_whole_columns_as_the_source(go):
    table = [list(row) for row in TABLE] + [[None] * 5]
    out = go(table, Pivot(["Client"], [SALES], source='ref="A1:E1048576" sheet="Data"'), right=False)
    assert out.pivots and out.shown("A9") == "(blank)" and out.shown("B10") == _all(table_of(out.path))


def test_the_names_of_the_numbers_in_front_of_the_lines(go):
    """Two data fields below each other: a line with the client alone, then one for each of them."""
    one = Shown(Pivot(["Client"], [SALES, COST]), TABLE, "Data")
    cells, items = {"A4": "Row Labels"}, ""
    for i, name in enumerate(one.items["Client"]):
        cells |= {f"A{5 + 3 * i}": name, f"A{6 + 3 * i}": "Sum of Sales", f"B{6 + 3 * i}": one.value((name,), (), 0), f"A{7 + 3 * i}": "Average of Cost", f"B{7 + 3 * i}": one.value((name,), (), 1)}
        items += f'<i><x v="{i}"/></i><i r="1"><x/></i><i r="1" i="1"><x v="1"/></i>'.replace(' v="0"', "")
    cells |= {"A17": "Total Sum of Sales", "B17": one.value((), (), 0), "A18": "Total Average of Cost", "B18": one.value((), (), 1)}
    items = f'<rowFields count="2"><field x="0"/><field x="-2"/></rowFields><rowItems count="14">{items}<i t="grand"><x/></i><i t="grand" i="1"><x/></i></rowItems><colItems count="1"><i/></colItems>'

    def change(held):
        definition = re.sub(r"<rowFields.*</colItems>", items, one.definition(1)).replace(one.area, "A4:B18")
        kind = "application/vnd.openxmlformats-officedocument.spreadsheetml"
        add_part(held, CACHE, one.cache(), f"{kind}.pivotCacheDefinition+xml", "xl/workbook.xml", "pivotCacheDefinition")
        add_part(held, DEFINITION, definition, f"{kind}.pivotTable+xml", "xl/worksheets/sheet2.xml", "pivotTable")
        add_part(held, CACHE, one.cache(), f"{kind}.pivotCacheDefinition+xml", DEFINITION, "pivotCacheDefinition")

    out = go(TABLE, beside=cells, change=change)
    now = table_of(out.path)
    assert out.pivots and items in out.xml and out.shown("B17") == _all(now) and out.shown("B18") == sum(row[4] for row in now[1:]) / 16
    assert out.shown("B15") == _by_client(now, now[1][0]) and out.shown("B14") is None and out.shown("A14") == now[1][0]


def test_one_source_for_two_pivot_tables_and_one_of_them_cannot_stay(go):
    def change(held):
        held["xl/pivotTables/_rels/pivotTable2.xml.rels"] = held["xl/pivotTables/_rels/pivotTable2.xml.rels"].replace(b"Definition2", b"Definition1")
        held[CACHE] = held[CACHE].replace(b'<cacheField name="Year" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="2023" maxValue="2025"/>', b'<cacheField name="Year" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="2023" maxValue="2025" count="3"><n v="2023"/><n v="2024"/><n v="2025"/></sharedItems>')

    table = [[{"Zentrix Corp": "Quill Demo", "Quillfeather": "Quill"}.get(row[0], row[0]), *row[1:]] for row in TABLE]
    out = go(table, Pivot(["Client"], [SALES]), Pivot(["Year"], [SALES], at=(3, 8)), change=change, options={"known_names": ["Quill Demo Ltd. | Quill Demo | Quill"]}, right=False)
    assert len(out.pivots) == 1 and 'ref="I4:J8"' in out.xml and out.shown("J8") == out.shown("B9") == _all(table_of(out.path))


def test_rules_for_colours_and_a_selection_that_belonged_to_a_pivot_table(go):
    def more(book, data, front):
        front.conditional_format("B5:B8", {"type": "data_bar"})

    def change(held):
        text = held[REPORT].replace(b"<conditionalFormatting ", b'<conditionalFormatting pivot="1" ')
        held[REPORT] = re.sub(rb"(<sheetView [^>]*)/>", rb'\1><pivotSelection pane="bottomRight" activeRow="3" r:id="rId1"><pivotArea type="all"><references count="1"><reference field="0"><x v="3"/></reference></references></pivotArea></pivotSelection></sheetView>', text)
        assert b"pivotSelection" in held[REPORT]

    out = go(TABLE, Pivot(["Client"], [SALES]), more=more, change=change)
    assert out.pivots and b"conditionalFormatting" in out.parts[REPORT] and b'pivot="1"' not in out.parts[REPORT] and b"pivotSelection" not in out.parts[REPORT]


MONTHS = ["<1/1/2024", *"Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), ">1/1/2025"]


def _dated(first=45300):
    return [["Day", "Client", "Sales"], *([first + 23 * i, CLIENTS[i % 4], 1000 + 137 * i] for i in range(14))]


def _month(number):
    return MONTHS[(datetime.date(1899, 12, 30) + datetime.timedelta(days=number)).month]


def test_dates_by_month(go):
    made = {"Months": Made("Day", MONTHS, _month, '<rangePr groupBy="months" startDate="2019-01-01T00:00:00" endDate="2024-12-31T00:00:00"/>')}
    out = go(_dated(), Pivot(["Months"], [SALES], ["Client"], made=made), looks={0: "yyyy-mm-dd"})
    assert out.pivots and 'groupBy="months"' in out.xml and "2019" not in out.xml and 'startDate="2024-01-09T00:00:00"' in out.xml


def test_days_in_front_of_the_lines_stay_real(go):
    out = go(_dated(), Pivot(["Day"], [SALES], layout="tabular", days=["Day"]), looks={0: "yyyy-mm-dd"}, beside={"D4": ('=GETPIVOTDATA("Sales",A4,"Day",DATE(2024,1,9))', 1000)})
    assert out.pivots and '<d v="2024-01-09T00:00:00"/>' in out.xml and out.shown("A5") == 45300 and out.shown("D4") == out.shown("B5")


def _year(number):
    return str((datetime.date(1899, 12, 30) + datetime.timedelta(days=number)).year)


def test_years_of_lines_that_were_deleted_long_ago(go):
    inside = '<rangePr groupBy="years" startDate="2017-01-01T00:00:00" endDate="2025-12-31T00:00:00"/>'
    made = {"Years": Made("Day", ["<1/1/2017", *map(str, range(2017, 2026)), ">12/31/2025"], _year, inside)}
    out = go(_dated(45200), Pivot(["Years"], [SALES], ["Client"], made=made), looks={0: "yyyy-mm-dd"})
    assert out.pivots and '<s v="&lt;10/1/2023"/><s v="2023"/><s v="2024"/><s v="&gt;7/27/2024"/>' in out.xml and not re.search("2017|2018|2022|2025", out.xml)


def test_a_date_in_months_quarters_and_years(go):
    limits = 'startDate="2024-01-09T00:00:00" endDate="2024-11-04T00:00:00"/>'
    quarters = ["<1/9/2024", "Qtr1", "Qtr2", "Qtr3", "Qtr4", ">11/4/2024"]
    made = {
        "Quarters": Made("Day", quarters, lambda day: quarters[(MONTHS.index(_month(day)) + 2) // 3], f'<rangePr groupBy="quarters" {limits}'),
        "Years": Made("Day", ["<1/9/2024", "2024", ">11/4/2024"], _year, f'<rangePr groupBy="years" {limits}'), "Day": Made("Day", ["<1/9/2024", *MONTHS[1:-1], ">11/4/2024"], _month, f'<rangePr groupBy="months" {limits}'),
    }
    out = go(_dated(), Pivot(["Years", "Quarters", "Day"], [SALES], made=made), looks={0: "yyyy-mm-dd"}, change=swap(CACHE, '<fieldGroup base="0"><rangePr groupBy="months"', '<fieldGroup par="4" base="0"><rangePr groupBy="months"'), right=False)
    assert out.pivots and re.findall(r"<fieldGroup [^>]*>", out.xml) == ['<fieldGroup par="4" base="0">', '<fieldGroup base="0">', '<fieldGroup base="0">']


def _by_hours(captions, start):
    of = lambda hours: captions[(hours - start) // 10 + 1]  # noqa: E731
    return {"Hours": Made("Hours", captions, of, f'<rangePr startNum="{start}" endNum="{start + 39}" groupInterval="10"/>')}


def test_numbers_in_groups_of_the_same_size(go):
    """Hours stay real, because amounts are multiplied by them."""
    table = [["Hours", "Price", "Amount"], *([21 + 3 * i, 80 + 7 * i, (f"=A{i + 2}*B{i + 2}", (21 + 3 * i) * (80 + 7 * i))] for i in range(14))]
    out = go(table, Pivot(["Hours"], [("Amount", "sum")], made=_by_hours(["<21", "21-30", "31-40", "41-50", "51-60", ">61"], 21)))
    assert out.pivots and '<rangePr startNum="21" endNum="60" groupInterval="10"/>' in out.xml and '<s v="&gt;60"/>' in out.xml


def test_a_reference_that_reads_like_a_group(go):
    """24-33 is a group in the cells of the pivot table. In a list of references it is one of them, and then both of them go."""
    groups = _by_hours(["<24", "24-33", "34-43", "44-53", "54-63", ">63"], 24)
    table = [["Hours", "Price", "Amount"], *([24 + 3 * i, 80 + 7 * i, (f"=A{i + 2}*B{i + 2}", (24 + 3 * i) * (80 + 7 * i))] for i in range(14))]
    out = go(table, Pivot(["Hours"], [("Amount", "sum")], made=groups))
    assert out.pivots and out.shown("A5") == "24-33" and not out.said("Numbers left in texts")
    out = go(table, Pivot(["Hours"], [("Amount", "sum")], made=groups), beside={"H3": "Client", "I3": "Ref", "H4": "Quill", "I4": "24-33", "H5": "Marlow", "I5": "03-11"}, right=False)
    assert not re.search("24-33|03-11", out.text)


def test_references_and_customers_that_read_like_groups_in_a_pivot_table(go):
    refs, clients = ["24-12", "75-13", "12-34"], ["Group 1", "Groupe 4", "Group1001"]
    table = [["Client", "Ref", "Sales"], *([clients[i % 3], refs[i % 3], 1000 + 137 * i] for i in range(9))]
    out = go(table, Pivot(["Ref"], [SALES]), Pivot(["Client"], [SALES], at=(3, 6)))
    assert len(out.pivots) == 2 and not re.search(r"24-12|75-13|12-34|Groupe? ?\d", out.text)


def test_groups_of_amounts_go_because_the_amounts_moved(go):
    captions = ["<4021", "4021-4030", "4031-4040", "4041-4050", "4051-4060", ">4061"]
    table = [["Hours", "Sales"], *([4021 + 3 * i, 1000 + 137 * i] for i in range(14))]
    out = go(table, Pivot(["Hours"], [SALES], made=_by_hours(captions, 4021)), right=False)
    assert not out.pivots and out.said("not the same ones any more") and out.shown("B9") == sum(row[1] for row in table_of(out.path)[1:])


def test_names_of_groups_that_stay_without_their_pivot_table_are_reported(go):
    captions = ["<21", "21-30", "31-40", "41-50", "51-60", ">61"]
    table = [["Sales", "Cost"], *([21 + 3 * i, 1000 + 137 * i] for i in range(14))]
    made = {"Sales": Made("Sales", captions, lambda n: captions[(n - 21) // 10 + 1], '<rangePr startNum="21" endNum="60" groupInterval="10"/>')}
    out = go(table, Pivot(["Sales"], [("Cost", "sum")], made=made), right=False)
    assert not out.pivots and out.shown("A5") == "21-30" and out.said("4 names of groups")


def test_customers_that_somebody_put_together(go):
    groups = dict(zip(CLIENTS, ["Friends of Odile", "Group2", "Group2", "Friends of Odile"]))
    inside = '<discretePr count="4"><x v="0"/><x v="1"/><x v="1"/><x v="0"/></discretePr>'
    out = go(TABLE, Pivot(["Client2", "Client"], [SALES], made={"Client2": Made("Client", ["Friends of Odile", "Group2"], groups.get, inside)}), options={"known_names": ["person: Odile Vasseur | Odile"]}, right=False)
    assert out.pivots and "Odile" not in out.text and re.search(r'<groupItems count="2"><s v="Friends of PERSON_1"/><s v="Group2"/>', out.xml)
    bare = pack(out.path, {name: re.sub(rb"<discretePr.*?</discretePr>", b"", data) for name, data in out.parts.items()})  # openpyxl cannot read this element
    now = table_of(bare)
    group = [row[3] for old, row in zip(TABLE[1:], now[1:]) if groups[old[0]] == "Group2"]
    shown = {row[0].value: row[1].value for row in openpyxl.load_workbook(out.path, data_only=True)["Report"].iter_rows(min_row=5)}
    assert shown["Group2"] == sum(group) and shown["Friends of PERSON_1"] == shown["Grand Total"] - sum(group)


def test_a_calculated_field(go):
    made = {"Sales margin": Made("", of=lambda records: sum(r["Sales"] for r in records) / sum(r["Cost"] for r in records), formula="Sales/Cost")}
    source = Pivot(["Client"], [("Sales margin", "sum")], made=made)
    out = go(TABLE, source)
    assert out.pivots and "formula=\"'Sales'/'Cost'\"" in out.xml


def test_an_amount_in_a_calculated_field_is_reported(go):
    made = {"Above": Made("", of=lambda records: sum(r["Sales"] for r in records) - 648, formula="Sales-648")}
    assert go(TABLE, Pivot(["Client"], [("Above", "sum")], made=made)).said("have a typed number in their formula")


@pytest.mark.parametrize("formula,of,told", [
    ("Sales-99*48", lambda sales: sales - 99 * 48, True), ("Sales*0.0725", lambda sales: sales * 0.0725, True), ("Sales-.0648E4", lambda sales: sales - 648, True), ("Sales*100+0*Sales", lambda sales: sales * 100, False),
])
def test_every_typed_number_in_a_calculated_field_is_reported(go, formula, of, told):
    made = {"Above": Made("", of=lambda records: of(sum(r["Sales"] for r in records)), formula=formula)}
    out = go(TABLE, Pivot(["Client"], [("Above", "sum")], made=made))
    assert out.pivots and out.said("have a typed number in their formula") == told


def test_a_calculated_field_over_a_column_with_a_name(go):
    table = [[*TABLE[0][:3], "Quill sales", "Cost"], *TABLE[1:]]
    made = {"Rest": Made("", of=lambda records: sum(r.get("Quill sales", r.get("COMPANY_1 sales")) - r["Cost"] for r in records), formula="'Quill sales' -Cost")}
    out = go(table, Pivot(["Client"], [("Rest", "sum"), ("Quill sales", "sum")], made=made), options={"known_names": ["Quill"]}, right=False)
    assert out.pivots and "formula=\"'COMPANY_1 sales'-'Cost'\"" in out.xml and "Quill" not in out.text
    assert 'name="Sum of COMPANY_1 sales"' in out.xml and out.shown("C4") == "Sum of COMPANY_1 sales"


# --- items of every kind ---------------------------------------------------------------------------------------------------


def test_items_that_differ_only_by_capitals(go):
    """Excel makes one line of them."""
    table = [[(row[0].upper() if i % 5 == 3 else row[0]) if i else row[0], *row[1:]] for i, row in enumerate(TABLE)]
    out = go(table, Pivot(["Client"], [SALES], ["Region"]))
    assert out.pivots and out.xml.count("<s v=") == 6 and not re.search("Zentrix|Quillfeather|Marlow|Odonata", out.text, re.I)


def test_items_with_a_line_break(go):
    table = [[f"{row[0]}\nAttn: Odile Vasseur" if i and row[0] == "Marlow Glass" else f"Note {i % 2}\nblue" if i % 4 == 1 else row[0] if i else "Remark", *row[1:]] for i, row in enumerate(TABLE)]
    out = go(table, Pivot(["Remark"], [SALES]), options={"known_names": ["person: Odile Vasseur", "company: Marlow Glass"]})
    assert out.pivots and "_x000a_" in out.xml and not re.search("Marlow|Odile", out.text)


def test_items_that_are_errors_empty_or_true(go):
    kinds = [Wrong("#N/A"), None, True, False, "Zentrix Corp", Wrong("#DIV/0!"), 2024]
    table = [["State", "Region", "Sales"], *([kinds[i % 7], ("East", "West")[i % 2], 1000 + 137 * i] for i in range(16))]
    out = go(table, Pivot(["State"], [SALES], ["Region"]), Pivot(["Region", "State"], [SALES], at=(3, 8), layout="tabular"))
    assert len(out.pivots) == 2 and all(item in out.parts[CACHE].decode() for item in ('<e v="#N/A"/>', "<m/>", '<b v="1"/>', '<b v="0"/>', '<e v="#DIV/0!"/>', '<n v="2024"/>'))


def test_a_pivot_table_over_another_pivot_table(go):
    first = Pivot(["Client"], [SALES], ["Region"], layout="tabular")
    simple = Pivot(["Client"], [SALES], layout="tabular", at=(3, 8))
    second = Pivot(["Client"], [("Sum of Sales", "max")], over=simple, source='ref="I4:J9" sheet="Report"', at=(3, 12))
    out = go(TABLE, first, simple, second, right=False)
    now = [[out.shown(f"{c}{row}") for c in "IJ"] for row in range(5, 10)]
    assert len(out.pivots) == 3 and out.xml.count("<worksheetSource") == 3 and 'ref="I4:J9" sheet="Report"' in out.xml
    assert {out.shown(f"M{row}"): out.shown(f"N{row}") for row in range(5, 10)} == {name: value for name, value in now} and out.shown("N10") == out.shown("J9") == _all(table_of(out.path))


def test_a_pivot_table_over_one_that_is_taken_out(go):
    """The cells of the first one stay, so the second one can stay too."""
    simple = Pivot(["Client"], [SALES], layout="tabular", at=(3, 8))
    second = Pivot(["Client"], [("Sum of Sales", "max")], over=simple, source='ref="I4:J9" sheet="Report"', at=(3, 12))
    out = go(TABLE, simple, second, change=swap(DEFINITION, 'fld="3"', 'fld="3" showDataAs="runTotal"'), right=False)
    assert len(out.pivots) == 1 and out.said("Report!I4:J9") and out.shown("N10") == max(out.shown(f"J{row}") for row in range(5, 10)) and out.shown("N10") != _all(TABLE)


@pytest.mark.parametrize("broken", [False, True])
def test_two_pivot_tables_with_one_cache(go, broken):
    def change(held):
        rels = "xl/pivotTables/_rels/pivotTable2.xml.rels"
        held[rels] = held[rels].replace(b"Definition2", b"Definition1")
        if broken:
            held["xl/pivotTables/pivotTable2.xml"] = held["xl/pivotTables/pivotTable2.xml"].replace(b'fld="3"', b'fld="3" showDataAs="runTotal"')

    first, second = Pivot(["Client"], [SALES], ["Region"], listed=["Year"]), Pivot(["Year"], [SALES, COST], at=(3, 8), listed=["Client", "Region"])
    out = go(TABLE, first, second, change=change, right=not broken)
    assert len(out.pivots) == 2 - broken and out.xml.count("<worksheetSource") == 1 and out.said("Report!I4:K8") == broken
    assert out.shown("D10") == _all(table_of(out.path)) and (out.shown("J8") == out.shown("D10")) != broken


# --- the order of the lines --------------------------------------------------------------------------------------------------


def _sorting(how, by=None, name=DEFINITION, axis="axisRow"):
    """The table sorts its items by their names, or by a data field."""
    scope = f'<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="{by}"/></reference></references></pivotArea></autoSortScope>'

    def change(held):
        text = held[name].decode()
        start = text.index(f'axis="{axis}"')
        end = text.index("</items>", start) + 8
        inside = text[start:end].replace(f'axis="{axis}"', f'axis="{axis}" sortType="{how}"')
        held[name] = (text[:start] + inside + ("" if by is None else scope) + text[end:]).encode()

    return change


def _items(xml):
    return re.findall(r'<item (?:h="1" )?x="(\d+)"', re.search(r'axis="axisRow".*?</items>', xml)[0])


def test_a_sorted_pivot_table_keeps_every_line_where_it_is(go):
    """The new names have another order than the old ones, and the cell beside it reads the first line."""
    out = go(TABLE, Pivot(["Client"], [SALES]), change=_sorting("ascending"))
    assert out.pivots and "sortType" not in out.xml and out.said("do not sort by themselves")
    out = go(TABLE, Pivot(["Client"], [SALES]), change=_sorting("descending", 0), right=False)
    assert ("sortType" in out.xml) == (sorted(numbers := [out.shown(f"B{row}") for row in range(5, 9)], reverse=True) == numbers)


def test_a_pivot_table_goes_on_sorting_when_the_order_is_the_same(go):
    for table, how in ((TABLE, "ascending"), ([TABLE[0], *([["Ash", "Birch", "Cedar", "Oak"][i % 4], *row[1:]] for i, row in enumerate(TABLE[1:]))], "ascending")):
        out = go(table, Pivot(["Year"], [SALES]), change=_sorting(how))
        assert out.pivots and 'sortType="ascending"' in out.xml and not out.said("do not sort by themselves")


@pytest.mark.parametrize("of_one_column", [False, True])
def test_a_table_that_is_sorted_by_its_amounts(go, of_one_column):
    """The largest customer comes first, and the format lists the items in the order of their names all the same."""
    largest = sorted(CLIENTS, key=lambda name: -_by_client(TABLE, name))

    def change(held):
        text = held[DEFINITION].decode()
        items = re.search(r"<items.*?</items>", text)[0]
        listed = re.findall(r'<item x="\d+"/>', items)
        by_name = [listed[largest.index(name)] for name in sorted(CLIENTS)]
        text = text.replace("".join(listed), "".join(by_name))
        rows = "".join(f'<i><x v="{sorted(CLIENTS).index(name)}"/></i>' for name in largest).replace(' v="0"', "")
        held[DEFINITION] = re.sub(r'(<rowItems count="5">).*?(<i t="grand">)', lambda m: m[1] + rows + m[2], text).encode()
        _sorting("descending", 0)(held)
        if of_one_column:  # which nobody here works out, so the items are listed as they stand
            held[DEFINITION] = held[DEFINITION].replace(b'<references count="1">', b'<references count="2"><reference field="1" count="1"><x v="0"/></reference>')

    out = go(TABLE, Pivot(["Client"], [SALES], order={"Client": largest}), change=change)
    numbers = [out.shown(f"B{row}") for row in range(5, 9)]
    lines = re.search(r"<rowItems.*?</rowItems>", out.xml)[0]
    keeps = numbers == sorted(numbers, reverse=True) and not of_one_column
    assert out.pivots and ('sortType="descending"' in out.xml) == keeps != out.said("do not sort by themselves")
    assert keeps or lines.startswith('<rowItems count="5"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i><x v="3"/></i>')


def test_lines_in_an_order_that_only_sorting_can_make(go):
    """Each region has its customers in an order of its own. When the new amounts do not give that order, no list of items can."""
    def change(held):
        text = held[DEFINITION].decode()
        assert '<i r="1"><x v="3"/></i>' in text
        lines = re.search(r"<rowItems.*?</rowItems>", text)[0]
        first, second = lines.split('<i><x v="1"/></i>')
        turned = second.replace('<i r="1"><x/></i><i r="1"><x v="1"/></i>', '<i r="1"><x v="1"/></i><i r="1"><x/></i>')
        assert turned != second
        held[DEFINITION] = text.replace(lines, first + '<i><x v="1"/></i>' + turned).encode()
        rows = [re.search(rf'<c r="A{row}"[^>]*>.*?</c><c r="B{row}"[^>]*>.*?</c>', held[REPORT].decode())[0] for row in (11, 12)]
        a, b = (cells.replace(f'"A{old}"', f'"A{new}"').replace(f'"B{old}"', f'"B{new}"') for cells, old, new in zip(rows, (11, 12), (12, 11)))
        held[REPORT] = held[REPORT].replace(rows[0].encode(), b"first").replace(rows[1].encode(), a.encode()).replace(b"first", b.encode())

    out = go(TABLE, Pivot(["Region", "Client"], [SALES]), change=change, right=False)
    assert not out.pivots and out.said("their lines would stand in another order") and out.shown("B15") == _all(table_of(out.path))


def test_items_are_listed_so_that_the_lines_stay():
    assert as_shown([1, 2, 3, 4], [[1, 3], [2, 4]]) == [1, 2, 3, 4], "nothing to do"
    assert as_shown([1, 2, 3, 4, 5], [[4, 2], [2, 1]]) == [3, 4, 2, 1, 5]
    with pytest.raises(NotKnown, match="another order"):
        as_shown([1, 2], [[1, 2], [2, 1]])


@pytest.mark.parametrize("labels,down,right", [
    (["COMPANY_1", "COMPANY_10", "COMPANY_2"], False, True), (["COMPANY_2", "COMPANY_10", "COMPANY_1"], True, True), (["COMPANY_2", "COMPANY_1"], False, False),
    ([3, 20, "Ash", "écru", "Oak", False, True, Error("#N/A"), None], False, True), (["Oak", "Ash", 20, 3], True, True), (["Oak", None], True, False), (["Ash", None, "Oak"], False, False),
    (["Ash_1", "Ash 2"], False, False), (["Ash-tree", "Ashes"], False, False), (["Ash", "ash"], False, False), ([Error("#N/A"), Error("#REF!")], False, False), ([], False, True),
])
def test_only_an_order_that_every_program_agrees_on_counts(labels, down, right):
    assert labels_in_order(labels, down) == right


def test_a_name_that_somebody_gave_to_an_item_ends_the_sorting(go):
    def change(held):
        _sorting("ascending")(held)
        held[DEFINITION] = held[DEFINITION].replace(b'<item x="0"/>', b'<item n="Ash" x="0"/>')
        held["xl/sharedStrings.xml"] = held["xl/sharedStrings.xml"].replace(b"</sst>", b"<si><t>Ash</t></si></sst>")
        found = re.findall(rb"<si>.*?</si>", held["xl/sharedStrings.xml"])
        held[REPORT] = held[REPORT].replace(b"<v>%d</v>" % found.index(b"<si><t>Oak</t></si>"), b"<v>%d</v>" % (len(found) - 1))

    table = [["Wood", *TABLE[0][1:]], *([["Oak", "Birch"][i % 2], *row[1:]] for i, row in enumerate(TABLE[1:]))]
    out = go(table, Pivot(["Wood"], [SALES]), change=change, right=False)
    assert out.pivots and "sortType" not in out.xml and out.said("do not sort by themselves") and 'n="Ash"' in out.xml


def test_a_filter_that_says_nothing_of_itself(go):
    """A line is missing, and without a total nothing else shows it. A refresh would bring it back."""
    pivot = Pivot(["Client"], [SALES], hidden={"Client": ["Zentrix Corp"]}, grand=False)
    assert not go(TABLE, pivot, change=swap(DEFINITION, ' h="1"', ""), right=False).pivots

    def best(held):
        held[DEFINITION] = held[DEFINITION].replace(b' h="1"', b"").replace(b'axis="axisRow"', b'axis="axisRow" autoShow="1" itemPageCount="3"')

    out = go(TABLE, pivot, change=best, right=False)
    assert out.pivots and out.xml.count('h="1"') == 1 and "autoShow" not in out.xml


# --- formulas around a pivot table --------------------------------------------------------------------------------------


def _by_client(table, name):
    return sum(row[3] for row in table[1:] if row[0] == name)


def test_formulas_that_read_a_pivot_table_follow_it(go):
    pivot = Pivot(["Client"], [SALES], ["Region"])
    east = sum(r[3] for r in TABLE[1:] if r[1] == "East")
    out = go(TABLE, pivot, beside={"H5": "Variance", "H6": ("=B10-C10", 2 * east - _all(TABLE)), "H7": ("=D10/2", _all(TABLE) / 2)})
    assert out.pivots and out.shown("H7") == out.shown("D10") / 2 and out.formula("H6") == "=B10-C10"
    assert out.shown("H6") == 2 * east - _all(TABLE), "the gap between two cells of a pivot table is exact"
    assert out.shown("D10") != _all(TABLE)


def _all(table):
    return sum(row[3] for row in table[1:])


def test_getpivotdata_still_finds_its_cell(go):
    asks = {
        "H1": ('=GETPIVOTDATA("Sales",$A$4,"Client","Zentrix Corp")', _by_client(TABLE, "Zentrix Corp")), "H2": ('=GETPIVOTDATA("Sum of Sales",$A$4)/2', _all(TABLE) / 2), "G3": "Quillfeather",
        "H3": ('=GETPIVOTDATA("Sales",$A$4,"Client",G3)', _by_client(TABLE, "Quillfeather")), "H4": ('=IFERROR(GETPIVOTDATA("Sales",$A$4,"Client","Nobody"),0)', 0), "G6": "Nobody", "H6": ('=IFERROR(GETPIVOTDATA("Sales",$A$4,"Client",G6),0)', 0),
        "H5": ('=GETPIVOTDATA("Sales",$A$4,"Client","Zentrix Corp","Region","East")', sum(r[3] for r in TABLE[1:] if r[:2] == ["Zentrix Corp", "East"])),
    }
    out = go(TABLE, Pivot(["Client"], [SALES], ["Region"]), beside=asks)
    now = table_of(out.path)
    assert out.formula("H1") == f'=GETPIVOTDATA("Sales",$A$4,"Client","{now[1][0]}")'
    assert out.shown("H1") == _by_client(now, now[1][0]) and out.shown("H2") == _all(now) / 2 and out.shown("H3") == _by_client(now, now[2][0]) and out.shown("H4") == 0
    assert out.shown("H5") == sum(r[3] for r in now[1:] if r[:2] == now[1][:2]) and "GETPIVOTDATA" in out.formula("H6") and "Nobody" not in str(out.formula("H4"))


@pytest.mark.parametrize("item", ["48257", '"48257"', "48000+257"])
def test_getpivotdata_with_a_number_that_the_table_does_not_have(go, item):
    table = [["Account no", "Region", "Year", "Sales"], *([440210 + 111 * i, *row[1:4]] for i, row in enumerate(TABLE[1:]))]
    out = go(table, Pivot(["Account no"], [SALES]), beside={"H1": (f'=IFERROR(GETPIVOTDATA("Sales",$A$4,"Account no",{item}),0)', 0), "H2": ('=GETPIVOTDATA("Sales",$A$4)', _all(TABLE))})
    assert out.pivots and "257" not in str(out.formula("H1")) and out.shown("H1") == 0 and out.said("What they showed is now a typed value")
    assert out.formula("H2") == '=GETPIVOTDATA("Sales",$A$4)' and out.shown("H2") == out.shown("B21")


def test_getpivotdata_of_a_stale_pivot_table_becomes_a_number(go):
    out = go(TABLE, Pivot(["Client"], [SALES]), beside={"H1": ('=GETPIVOTDATA("Sales",$A$4)', 61234)}, right=False)
    assert "GETPIVOTDATA" not in out.text and out.shown("H1") != 61234


def test_a_shared_getpivotdata(go):
    def change(held):
        first = f'<c r="H5"><f t="shared" ref="H5:H6" si="0">GETPIVOTDATA("Sales",$A$4,"Client",A5)</f><v>{_by_client(TABLE, "Marlow Glass")}</v></c>'
        second = f'<c r="H6"><f t="shared" si="0"/><v>{_by_client(TABLE, "Odonata Ltd")}</v></c>'
        above, five, six, below = re.split(r'(?=<row r="[567]")', held[REPORT].decode())
        held[REPORT] = "".join([above, five.replace("</row>", first + "</row>"), six.replace("</row>", second + "</row>"), below]).encode()

    out = go(TABLE, Pivot(["Client"], [SALES]), change=change)
    assert "GETPIVOTDATA" in out.text and out.shown("H5") == out.shown("B5") and out.shown("H6") == out.shown("B6")


def test_a_chart_over_a_pivot_table(go):
    def more(book, data, front):
        chart = book.add_chart({"type": "column"})
        chart.add_series({"name": "=Report!$B$4", "values": "=Report!$B$5:$B$8", "categories": "=Report!$A$5:$A$8"})
        front.insert_chart("H8", chart)

    def change(held):
        name = "xl/charts/chart1.xml"
        held[name] = held[name].replace(b"<c:chart>", b"<c:pivotSource><c:name>[Harbo budget.xlsx]Report!PivotTable of Odile 1</c:name><c:fmtId val=\"0\"/></c:pivotSource><c:chart>")

    out = go(TABLE, Pivot(["Client"], [SALES]), more=more, change=change)
    chart = out.parts["xl/charts/chart1.xml"].decode()
    assert out.pivots and "Harbo" not in out.text and "Odile" not in out.text and "$B$5:$B$8" in chart
    assert float(re.findall(r"<c:v>([\d.]+)</c:v>", chart)[-1]) == out.shown("B8")


# --- leaks --------------------------------------------------------------------------------------------------------------------


def test_items_that_the_source_has_no_more(go):
    out = go(TABLE, Pivot(["Client"], [SALES], old={"Client": ["Harbo Demo"]}))
    assert out.pivots and "Harbo" not in out.text


def test_the_smallest_and_the_largest_amount(go):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(CACHE, f'maxValue="{TABLE[-1][3]}"', 'maxValue="648123"'))
    assert out.pivots and "648123" not in out.text and 'Value="1000"' not in out.xml


def test_the_copies_of_the_source(go):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap("xl/pivotCache/pivotCacheRecords1.xml", "</pivotCacheRecords>", '<r><s v="Harbo Demo"/><n v="648123"/></r></pivotCacheRecords>'))
    assert out.pivots and not re.search("Harbo|648123", out.text) and not [name for name in out.parts if "Records" in name]


def test_who_refreshed_it_and_what_somebody_called_it(go):
    out = go(TABLE, Pivot(["Client"], [SALES]))
    assert out.pivots and not re.search("Odile|refreshed(?:By|Date)|45678", out.text)


def test_names_of_groups_that_nobody_sees(go):
    made = {"Months": Made("Day", ["<Harbo", *MONTHS[1:-1], ">Harbo"], _month, '<rangePr groupBy="months" startDate="2019-01-01T00:00:00" endDate="2024-12-31T00:00:00"/>')}
    captions = made["Months"].captions
    out = go([row for i, row in enumerate(_dated()) if i < 9], Pivot(["Months"], [SALES], made=made), looks={0: "yyyy-mm-dd"}, change=swap(CACHE, f'v="{captions[12]}"', 'v="Harbo Demo"'))
    assert out.pivots and "Harbo" not in out.text and re.search(r'<s v="&lt;1/9/2024"/>.*<s v="Dec"/>', out.xml)


@pytest.mark.parametrize("inside", ['<filter fld="0" type="captionEqual" evalOrder="-1" id="1" stringValue1="Harbo Demo"><autoFilter ref="A1"><filterColumn colId="0"><customFilters><customFilter val="Harbo Demo"/></customFilters></filterColumn></autoFilter></filter>', '<filter fld="0" type="valueGreaterThan" evalOrder="-1" id="1" iMeasureFld="0" stringValue1="648123"/>'])
def test_a_filter_with_a_typed_value(go, inside):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(DEFINITION, "</pivotTableDefinition>", f'<filters count="1">{inside}</filters></pivotTableDefinition>'))
    assert out.pivots and not re.search("Harbo|648123|<filter", out.xml) and out.said("plain choice of the same items")


def test_a_filter_that_leaves_some_items_out(go):
    """The best three: the others are now taken out by name, because other amounts would choose others."""
    rest = [row for row in TABLE if row[0] != "Zentrix Corp"]
    pivot = Pivot(["Client"], [SALES], hidden={"Client": ["Zentrix Corp"]})

    def change(held):
        held[DEFINITION] = held[DEFINITION].replace(b' h="1"', b"").replace(b"</pivotTableDefinition>", b'<filters count="1"><filter fld="0" type="count" id="1" iMeasureFld="0"/></filters></pivotTableDefinition>')

    out = go(TABLE, pivot, change=change)
    assert out.pivots and out.xml.count('h="1"') == 1 and len(rest) == 13


def test_slicers_go_and_the_pivot_table_stays(go):
    def change(held):
        slicer = '<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Odile" sourceName="Client"/>'
        add_part(held, "xl/slicerCaches/slicerCache1.xml", slicer, "application/vnd.ms-excel.slicerCache+xml", "xl/workbook.xml", "http://schemas.microsoft.com/office/2007/relationships/slicerCache")

    out = go(TABLE, Pivot(["Client"], [SALES]), change=change)
    assert out.pivots and "slicer" not in " ".join(out.parts).casefold() and "Odile" not in out.text


@pytest.mark.parametrize("name", ["Slicer_Harbo_Demo", "NativeTimeline_Harbo"])
def test_the_names_that_excel_gives_to_slicers(go, name):
    change = swap("xl/workbook.xml", "<calcPr", f'<definedNames><definedName name="{name}">#N/A</definedName><definedName name="Slicer_count">Data!$A$1</definedName></definedNames><calcPr')
    out = go(TABLE, Pivot(["Client"], [SALES]), change=change)
    assert out.pivots and "Harbo" not in out.text and '<definedName name="Slicer_count">Data!$A$1</definedName>' in out.parts["xl/workbook.xml"].decode()


def test_a_slicer_for_a_field_that_nobody_sees(go):
    """Without the slicer, nothing would say that only the East is counted. The numbers stay right, and the pivot table goes."""
    def change(held):
        kept = b'<pivotField showAll="0"><items count="3"><item x="0"/><item h="1" x="1"/><item t="default"/></items></pivotField>'
        held[DEFINITION] = held[DEFINITION].replace(b'<pageFields count="1"><pageField fld="1" item="0" hier="-1"/></pageFields>', b"").replace(b' rowPageCount="1" colPageCount="1"', b"")
        held[DEFINITION] = re.sub(rb'<pivotField axis="axisPage".*?</pivotField>', kept, held[DEFINITION])

    out = go(TABLE, Pivot(["Client"], [SALES], pages={"Region": "East"}, at=(6, 0)), change=change, right=False)
    now = table_of(out.path)
    assert not out.pivots and out.said("a slicer") and out.shown("B12") == sum(row[3] for old, row in zip(TABLE[1:], now[1:]) if old[1] == "East")


@pytest.mark.parametrize("change", [
    swap(DEFINITION, ' dataCaption="Values"', ' dataCaption="Harbo Demo" grandTotalCaption="Harbo Demo" errorCaption="648123" rowHeaderCaption="Harbo Demo" tag="Harbo Demo" vacatedStyle="Harbo Demo"'),
    swap(DEFINITION, "</pivotTableDefinition>", '<formats count="1"><format dxfId="0"><pivotArea type="data" note="Harbo Demo"/></format></formats><extLst><ext uri="{x}"><x:a xmlns:x="urn:harbo" altText="Harbo Demo"/></ext></extLst></pivotTableDefinition>'),
    swap(DEFINITION, 'fld="3"', 'fld="3" harbo="Harbo Demo"'),
    swap(DEFINITION, 'axis="axisRow"', 'axis="axisRow" subtotalCaption="Harbo Demo" uniqueMemberProperty="Harbo Demo"'),
    swap(DEFINITION, 'PivotStyleLight16', 'Harbo Demo style'),
    swap(CACHE, '<cacheField name="Region"', '<cacheField propertyName="Harbo Demo" caption="Harbo Demo" name="Region"'),
    swap(CACHE, "</pivotCacheDefinition>", '<extLst><ext uri="{x}">Harbo Demo</ext></extLst></pivotCacheDefinition>'),
])
def test_every_other_place_for_words_and_amounts(go, change):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=change)
    assert out.pivots and not re.search("harbo|648123", out.text, re.I)


def test_names_that_somebody_gave_to_fields_and_items(go):
    table = [["Customer of Quill", *row[1:]] if i == 0 else row for i, row in enumerate(TABLE)]
    pivot = Pivot(["Customer of Quill"], [("Sales", "sum", "Sold to Quill")], names={"Customer of Quill": "Friend of Quill"}, layout="tabular")

    def change(held):
        held[DEFINITION] = held[DEFINITION].replace(b'<item x="0"/>', b'<item n="Quill the first" x="0"/>')
        held["xl/sharedStrings.xml"] = held["xl/sharedStrings.xml"].replace(b"</sst>", b"<si><t>Quill the first</t></si></sst>")
        strings = held["xl/sharedStrings.xml"].count(b"<si>") - 1
        zentrix = [m.group() for m in re.finditer(rb"<si>.*?</si>", held["xl/sharedStrings.xml"])].index(b"<si><t>Zentrix Corp</t></si>")
        held[REPORT] = held[REPORT].replace(b"<v>%d</v>" % zentrix, b"<v>%d</v>" % strings)

    out = go(table, pivot, change=change, options={"known_names": ["Quill"]}, right=False)
    assert out.pivots and not re.search(r"\bQuill\b", out.text) and 'n="COMPANY_1 the first"' in out.xml and 'name="Friend of COMPANY_1"' in out.xml
    assert out.shown("A4") == "Friend of COMPANY_1" and out.shown("B4") == "Sold to COMPANY_1" and out.shown("A8") == "COMPANY_1 the first"


def test_a_subtotal_carries_the_name_of_its_item(go):
    out = go(TABLE, Pivot(["Region", "Client"], [SALES], ["Year"], layout="tabular"))
    assert out.pivots and not re.search(r"\b(?:East|West)\b", out.text)


def test_a_part_that_no_sheet_points_to(go):
    lost = f'<pivotTableDefinition xmlns="{MAIN}" name="Harbo Demo"/>'
    out = go(TABLE, change=lambda held: add_part(held, "xl/pivotTables/pivotTable9.xml", lost, "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml", "xl/workbook.xml", "pivotTable"))
    assert "Harbo" not in out.text and not out.pivots


# --- pivot tables that cannot stay --------------------------------------------------------------------------------------------------


def test_a_pivot_table_that_was_not_refreshed(go):
    """One amount of the source changed after the last refresh."""
    table = [list(row) for row in TABLE]

    def change(held):
        held["xl/worksheets/sheet1.xml"] = held["xl/worksheets/sheet1.xml"].replace(b"<v>1000</v>", b"<v>1500</v>")

    out = go(table, Pivot(["Client"], [SALES]), change=change, right=False)
    assert not out.pivots and out.said("Refresh them in Excel") and out.said("Report!A4:B9")
    assert not {sum(r[3] for r in TABLE[1:] if r[0] == name) for name in CLIENTS} & {out.shown(f"B{row}") for row in range(5, 9)}


def test_an_item_that_was_renamed_after_the_last_refresh(go):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(CACHE, 'v="Zentrix Corp"', 'v="Zentrix Demo"'), right=False)
    assert not out.pivots and "Zentrix" not in out.text and out.said("Refresh them in Excel")


@pytest.mark.parametrize("old,new", [
    ('<worksheetSource ref="A1:E17" sheet="Data"/>', '<worksheetSource xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId7" ref="A1:E17" sheet="Harbo"/>'),
    ('<cacheSource type="worksheet">', '<cacheSource type="external" connectionId="1">'),
    ('<worksheetSource ref="A1:E17" sheet="Data"/>', '<worksheetSource ref="A1:E17" sheet="Harbo"/>'),
    ('<cacheSource type="worksheet"><worksheetSource ref="A1:E17" sheet="Data"/>', '<cacheSource type="consolidation"><consolidation><rangeSets count="1"><rangeSet ref="A1:B9" sheet="Harbo"/></rangeSets></consolidation>'),
])
def test_a_source_somewhere_else(go, old, new):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(CACHE, old, new), right=False)
    assert not out.pivots and out.said("their data is not in a range or a table") and "Harbo" not in out.text


@pytest.mark.parametrize("name,old,new", [
    (CACHE, "</cacheFields>", '</cacheFields><calculatedItems count="1"><calculatedItem formula="648123"/></calculatedItems>'), (DEFINITION, '<item x="0"/>', '<item f="1" x="0"/>'), (DEFINITION, 'fld="3"', 'fld="3" showDataAs="runTotal"'),
    (DEFINITION, '<x v="1"/>', '<x v="-1"/>'), (DEFINITION, '<field x="0"/>', '<field x="77"/>'), (DEFINITION, 'firstDataRow="1"', 'firstDataRow="x"'), (DEFINITION, '<location ref="A4:B9"', '<location ref="A4:XFD1048576"'),
])
def test_a_pivot_table_that_nobody_here_understands(go, name, old, new):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(name, old, new), right=False)
    assert not out.pivots and out.said("Pivot tables that were taken out") and "648123" not in out.text and out.shown("A5")


def test_two_items_that_read_the_same_now(go):
    """The numbers stay right, line by line. But Excel would make one line of the two, so the pivot table goes."""
    table = [[{"Zentrix Corp": "Quill Demo", "Quillfeather": "Quill"}.get(row[0], row[0]), *row[1:]] for row in TABLE]
    out = go(table, Pivot(["Client"], [SALES]), options={"known_names": ["Quill Demo Ltd. | Quill Demo | Quill"]}, right=False)
    now = table_of(out.path)
    assert not out.pivots and out.said("not the same ones any more") and out.shown("B9") == _all(now)
    assert out.shown("B7") + out.shown("B8") == sum(row[3] for row in now[1:] if row[0] == now[1][0])


# --- giving away ----------------------------------------------------------------------------------------------------------------------


def test_a_real_count_does_not_lead_back_to_an_amount(go):
    pivot = Pivot(["Client"], [("Sales", "count"), ("Sales", "average"), ("Sales", "min"), ("Sales", "max")])
    out = go(TABLE, pivot)
    for row, name in zip(range(5, 9), sorted(CLIENTS)):
        real = [r[3] for r in TABLE[1:] if r[0] == name]
        count, average, least, most = (out.shown(f"{column}{row}") for column in "BCDE")
        assert count == len(real) and average != sum(real) / len(real) and least != min(real) and most != max(real) and abs(count * average - sum(real)) > 100
    assert not out.said("Results that are still the real ones")


def test_words_of_excel_itself_are_not_reported_as_names(go):
    out = go(TABLE, Pivot(["Client"], [SALES, COST], ["Region"], pages={"Year": None}, hidden={"Year": [2024]}, at=(6, 0)))
    assert out.pivots and not out.said("could be names")


def test_a_workbook_that_says_nothing_about_calculation(go):
    def change(held):
        held["xl/workbook.xml"] = re.sub(rb"<calcPr[^>]*/>", b"", held["xl/workbook.xml"])

    out = go(TABLE, Pivot(["Client"], [SALES]), change=change)
    found = re.findall(r"<(\w+)", out.parts["xl/workbook.xml"].decode())
    assert out.pivots and found.index("sheets") < found.index("calcPr") < found.index("pivotCaches")


def test_a_result_can_be_cleaned_again(go, tmp_path):
    out = go(TABLE, Pivot(["Client"], [SALES], ["Region"]))
    again = anonymize(out.path, tmp_path / "again.xlsx", find_names=False, ocr=False)
    assert Out(again.output, again.report).pivots


def test_with_details_kept_the_numbers_are_the_same(go):
    out = go(TABLE, Pivot(["Client"], [SALES]), options={"hide_details": False})
    assert out.pivots and out.shown("B9") == _all(TABLE) and "Zentrix" not in out.text


def test_two_runs_give_the_same_file(tmp_path):
    source = make(tmp_path / "in.xlsx", TABLE, Pivot(["Client"], [SALES, COST], ["Region"]), Pivot(["Region"], [SALES], at=(3, 12)))
    first, second = (anonymize(source, tmp_path / name, find_names=False, ocr=False).output.read_bytes() for name in ("a.xlsx", "b.xlsx"))
    assert first == second


# --- files that mean harm --------------------------------------------------------------------------------------------------------------------


def test_many_fields_over_many_lines_do_not_take_hours(go):
    """Each line of the source counts for every pair of a row and a column that it is in."""
    names = [f"F{i}" for i in range(12)]
    table = [[*names, "Sales"], *([*(f"v{(row * (i + 3)) % 2}" for i in range(12)), row] for row in range(300))]
    start = time.process_time()
    go(table, Pivot(names[:6], [("Sales", "count")], names[6:]), right=False)
    assert time.process_time() - start < 60


def test_many_calculated_fields_over_many_lines(go):
    """A small file. Each cell needs one of its fields, and not a new list of all of them."""
    fields, last = 3_000, 150_000
    made = {f"F{i}": Made("", of=lambda records: 2 * sum(r["Sales"] for r in records), formula="Sales*2") for i in range(fields)}

    def change(held):
        rows = f'<row r="{last}"><c r="B{last}"><v>0</v></c></row></sheetData>'.encode()
        held["xl/worksheets/sheet1.xml"] = held["xl/worksheets/sheet1.xml"].replace(b"</sheetData>", rows)
        held[CACHE] = held[CACHE].replace(b'ref="A1:E17"', f'ref="A1:E{last}"'.encode())

    start = time.process_time()
    go(TABLE, Pivot([], [("F7", "sum"), ("F8", "sum"), SALES], made=made), change=change, right=False)
    assert time.process_time() - start < 60


def test_a_long_formula_in_every_cell_is_counted():
    """The work for each cell goes into the budget, and not only the cells that its formula reads."""
    area = Area(0, 1, 1, 3, 1)
    budget = Budget()
    cache = Cache([Field("Sales", 1), Field("Long", formula="Sales" + "+1" * 90)], area, 3, lambda r, c: 5, False, budget)
    table = Table(cache, 0, 1, 1, 1, 0, [], [], [Line("data", ())] * 700, [Line("data", ())] * 100, [Data("Long", 1, "sum")])
    with pytest.raises(NotKnown, match="too large"):
        table.cells(lambda r, c: None)


@pytest.mark.parametrize("name,old,new", [
    (CACHE, '<sharedItems count="4">', '<sharedItems count="4">' + "<m/>" * 300_000), (DEFINITION, "<rowItems", "<rowItems>" + "<i/>" * 400_001 + "</rowItems><rowItems"),
    (DEFINITION, '<location ref="A4:B9"', '<location ref="A4:B9999999999999999999"'), (CACHE, 'ref="A1:E17"', 'ref="A1:XFD1048576"'),
])
def test_lists_without_an_end(go, name, old, new):
    start = time.process_time()
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(name, old, new), right=False)
    assert not out.pivots and time.process_time() - start < 60


def test_a_formula_that_grows_with_every_field(go):
    fields = "".join(f'<cacheField name="G{i}" formula="{"+".join([f"G{i - 1}"] * 9) if i else "Sales"}" databaseField="0"/>' for i in range(30))

    def change(held):
        held[CACHE] = held[CACHE].replace(b"</cacheFields>", fields.encode() + b"</cacheFields>")
        held[DEFINITION] = held[DEFINITION].replace(b"</pivotFields>", b'<pivotField dataField="1"/>' * 30 + b"</pivotFields>").replace(b'fld="3"', b'fld="34"')

    assert not go(TABLE, Pivot(["Client"], [SALES]), change=change, right=False).pivots


def test_a_pivot_table_over_itself(go):
    out = go(TABLE, Pivot(["Client"], [SALES]), change=swap(CACHE, 'ref="A1:E17" sheet="Data"', 'ref="A4:B9" sheet="Report"'), right=False)
    assert not out.pivots


# --- LibreOffice ----------------------------------------------------------------------------------------------------------------------------------

needs_libreoffice = pytest.mark.skipif(shutil.which("soffice") is None, reason="needs LibreOffice")


def _through_libreoffice(folder, *files):
    """LibreOffice builds each pivot table again from its source when it opens a file."""
    target = folder / "again"
    subprocess.run(["soffice", f"-env:UserInstallation={(folder / 'profile').as_uri()}", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(target), *map(str, files)], check=True, capture_output=True, timeout=600)
    return [target / file.name for file in files]


def _shown(path):
    """Each number with its place, and the labels of its line and of its column. LibreOffice has other words for the rest, and one more line above two kinds of sums."""
    sheet = openpyxl.load_workbook(path, data_only=True)["Report"]
    held = {(cell.row, cell.column): cell.value for row in sheet.iter_rows() for cell in row if cell.value is not None}
    numbers = {place: round(value, 4) for place, value in held.items() if isinstance(value, int | float)}
    top = min(row for row, column in numbers if column > 1) - 2  # what stands higher is a filter
    labels = {place: re.findall(r"[A-Z]+_\d+", value) for place, value in held.items() if isinstance(value, str) and place[0] >= top}
    of_line = lambda row, column: sorted(label for place, found in labels.items() if place[0] == row and 0 < column - place[1] < 7 for label in found)  # noqa: E731
    above = lambda column: sorted(label for place, found in labels.items() if place[1] == column for label in found)  # noqa: E731
    first = {column: min(row for row, other in numbers if other == column) for _, column in numbers}
    return {(row - first[column], column): (value, of_line(row, column), above(column)) for (row, column), value in numbers.items()}


@needs_libreoffice
def test_libreoffice_refreshes_the_result_to_the_same_numbers(tmp_path):
    pivots = {
        "simple": [Pivot(["Client"], [SALES], ["Region"])], "several": [Pivot(["Region", "Client"], [SALES, COST], ["Year"])], "tabular": [Pivot(["Region", "Client"], [SALES], layout="tabular")],
        "filtered": [Pivot(["Client"], [SALES], pages={"Region": None}, hidden={"Region": ["West"], "Client": ["Zentrix Corp"]}, at=(6, 0))], "share": [Pivot(["Client"], [SALES], ["Region"], share="percentOfCol")],
        "two": [Pivot(["Client"], [("Sales", "max"), ("Cost", "min")]), Pivot(["Year"], [("Sales", "count")], at=(3, 9))], "by name": [Pivot(["Client"], [SALES])], "by amount": [Pivot(["Client"], [SALES])], "by year": [Pivot(["Year"], [SALES])],
    }
    sorting = {"by name": _sorting("ascending"), "by amount": _sorting("descending", 0), "by year": _sorting("ascending")}
    first = _by_client(TABLE, "Marlow Glass"), sum(row[3] for row in TABLE[1:] if row[2] == 2023)  # beside a sorted table, a cell reads its first line
    beside = {name: {"H1": ("=B5*2", 2 * first[name == "by year"])} for name in sorting}
    results = []
    for name, some in pivots.items():
        result = anonymize(make(tmp_path / f"{name}.xlsx", TABLE, *some, change=sorting.get(name), beside=beside.get(name)), tmp_path / f"{name}-out.xlsx", find_names=False, ocr=False).output
        held = parts(result)
        assert len([part for part in held if part.startswith("xl/pivotTables/p")]) == len(some)
        results.append(result)
    wanted = [_shown(result) for result in results]
    for result in results:  # the numbers in the cells are taken away, so only a refresh can bring them back
        held = parts(result)
        held[REPORT] = re.sub(rb"<c r=\"\w+\"(?: s=\"\d+\")?><v>[^<]*</v></c>", b"", held[REPORT])
        held[REPORT] = re.sub(rb"</f><v>[^<]*</v>", b"</f>", held[REPORT])
        pack(result, held)
    assert [_shown(path) for path in _through_libreoffice(tmp_path, *results)] == wanted


@needs_libreoffice
def test_pivot_tables_that_libreoffice_wrote(tmp_path):
    """It does not write down what each line of a pivot table is, and it calls things by other names."""
    made = {
        "one": Pivot(["Client"], [SALES], ["Region"]), "two": Pivot(["Region", "Client"], [SALES]), "three": Pivot(["Client"], [SALES, COST]), "four": Pivot(["Region", "Client"], [SALES, COST], ["Year"], layout="tabular"),
        "five": Pivot(["Client"], [SALES], pages={"Region": "East"}, hidden={"Client": ["Zentrix Corp"]}, at=(6, 0)),
    }
    sources = _through_libreoffice(tmp_path, *(make(tmp_path / f"{name}.xlsx", TABLE, pivot) for name, pivot in made.items()))
    results = []
    for source in sources:
        out = anonymize(source, tmp_path / source.name.replace(".", "-out."), find_names=False, ocr=False)
        held = Out(out.output, out.report)
        assert held.pivots, (source.name, out.report.to_review)
        assert not re.search("Zentrix|Marlow|Odonata|Quillfeather", held.text)
        results.append(out.output)
    assert [_shown(path) for path in _through_libreoffice(tmp_path, *results)] == [_shown(path) for path in results]
    assert _shown(results[0]) != _shown(sources[0])


def test_the_same_line_written_for_two_kinds_of_sums(go):
    """LibreOffice 26 does this. The labels above the numbers still say which is which."""
    def change(held):
        name = next(name for name in held if name.startswith("xl/pivotTables/p"))
        held[name], count = re.subn(rb"(<colItems[^>]*>).*?(</colItems>)", rb"\1<i/><i/>\2", held[name])
        assert count == 1

    assert go(TABLE, Pivot(["Client"], [SALES, COST]), change=change).pivots


@pytest.mark.parametrize("layout", ["compact", "tabular"])
@pytest.mark.parametrize("rows,columns", [(["Client"], ["Region"]), (["Region"], ["Client"]), (["Region", "Client"], [])])
def test_a_client_that_only_an_old_pivot_table_still_shows(go, layout, rows, columns):
    """The row is deleted, and nobody refreshed the table. It is taken out, and its cells stay."""
    def change(held):
        held["xl/worksheets/sheet1.xml"] = re.sub(rb'<row r="10".*?</row>', b"", held["xl/worksheets/sheet1.xml"])

    table = [["Client", "Region", "Sales"], *([("Zentrix Corp", "Marlow Glass")[i % 2], ("East", "West")[i // 2 % 2], 1000 + 137 * i] for i in range(8)), ["Zorblat Holdings", "North", 887766]]
    out = go(table, Pivot(rows, [SALES], columns, layout=layout), right=False, change=change)
    assert not out.pivots and "Zorblat" not in out.text
