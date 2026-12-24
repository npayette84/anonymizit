"""Pivot tables: they still work in the result, over the cleaned cells, and nothing that they remember gets through. All data is invented."""

import re
import shutil
import subprocess
import time

import openpyxl
import pytest
from pivot_files import MAIN, Made, Pivot, Shown, add_part, make, pack, parts, table_of, wrong_cells

from anonymizit import anonymize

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


def test_two_pivot_tables_and_only_numbers(go):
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
    import datetime

    return MONTHS[(datetime.date(1899, 12, 30) + datetime.timedelta(days=number)).month]


def test_dates_by_month(go):
    made = {"Months": Made("Day", MONTHS, _month, '<rangePr groupBy="months" startDate="2019-01-01T00:00:00" endDate="2024-12-31T00:00:00"/>')}
    out = go(_dated(), Pivot(["Months"], [SALES], ["Client"], made=made), looks={0: "yyyy-mm-dd"})
    assert out.pivots and 'groupBy="months"' in out.xml and "2019" not in out.xml and 'startDate="2024-01-09T00:00:00"' in out.xml


def test_days_in_front_of_the_lines_stay_real(go):
    out = go(_dated(), Pivot(["Day"], [SALES], layout="tabular", days=["Day"]), looks={0: "yyyy-mm-dd"}, beside={"D4": ('=GETPIVOTDATA("Sales",A4,"Day",DATE(2024,1,9))', 1000)})
    assert out.pivots and '<d v="2024-01-09T00:00:00"/>' in out.xml and out.shown("A5") == 45300 and out.shown("D4") == out.shown("B5")


def _by_hours(captions, start):
    of = lambda hours: captions[(hours - start) // 10 + 1]  # noqa: E731
    return {"Hours": Made("Hours", captions, of, f'<rangePr startNum="{start}" endNum="{start + 39}" groupInterval="10"/>')}


def test_numbers_in_groups_of_the_same_size(go):
    """Hours stay real, because amounts are multiplied by them."""
    table = [["Hours", "Price", "Amount"], *([21 + 3 * i, 80 + 7 * i, (f"=A{i + 2}*B{i + 2}", (21 + 3 * i) * (80 + 7 * i))] for i in range(14))]
    out = go(table, Pivot(["Hours"], [("Amount", "sum")], made=_by_hours(["<21", "21-30", "31-40", "41-50", "51-60", ">61"], 21)))
    assert out.pivots and '<rangePr startNum="21" endNum="60" groupInterval="10"/>' in out.xml and '<s v="&gt;60"/>' in out.xml


def test_groups_of_amounts_go_because_the_amounts_moved(go):
    captions = ["<4021", "4021-4030", "4031-4040", "4041-4050", "4051-4060", ">4061"]
    table = [["Hours", "Sales"], *([4021 + 3 * i, 1000 + 137 * i] for i in range(14))]
    out = go(table, Pivot(["Hours"], [SALES], made=_by_hours(captions, 4021)), right=False)
    assert not out.pivots and out.said("not the same ones any more") and out.shown("B9") == sum(row[1] for row in table_of(out.path)[1:])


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
    assert go(TABLE, Pivot(["Client"], [("Above", "sum")], made=made)).said("have an amount in their formula")


def test_a_calculated_field_over_a_column_with_a_name(go):
    table = [[*TABLE[0][:3], "Quill sales", "Cost"], *TABLE[1:]]
    made = {"Rest": Made("", of=lambda records: sum(r.get("Quill sales", r.get("COMPANY_1 sales")) - r["Cost"] for r in records), formula="'Quill sales' -Cost")}
    out = go(table, Pivot(["Client"], [("Rest", "sum"), ("Quill sales", "sum")], made=made), options={"known_names": ["Quill"]}, right=False)
    assert out.pivots and "formula=\"'COMPANY_1 sales'-'Cost'\"" in out.xml and "Quill" not in out.text
    assert 'name="Sum of COMPANY_1 sales"' in out.xml and out.shown("C4") == "Sum of COMPANY_1 sales"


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
        "H3": ('=GETPIVOTDATA("Sales",$A$4,"Client",G3)', _by_client(TABLE, "Quillfeather")), "H4": ('=IFERROR(GETPIVOTDATA("Sales",$A$4,"Client","Nobody"),0)', 0),
        "H5": ('=GETPIVOTDATA("Sales",$A$4,"Client","Zentrix Corp","Region","East")', sum(r[3] for r in TABLE[1:] if r[:2] == ["Zentrix Corp", "East"])),
    }
    out = go(TABLE, Pivot(["Client"], [SALES], ["Region"]), beside=asks)
    now = table_of(out.path)
    assert out.formula("H1") == f'=GETPIVOTDATA("Sales",$A$4,"Client","{now[1][0]}")'
    assert out.shown("H1") == _by_client(now, now[1][0]) and out.shown("H2") == _all(now) / 2 and out.shown("H3") == _by_client(now, now[2][0]) and out.shown("H4") == 0
    assert out.shown("H5") == sum(r[3] for r in now[1:] if r[:2] == now[1][:2]) and "GETPIVOTDATA" in out.formula("H4")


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


def _numbers(path):
    sheet = openpyxl.load_workbook(path, data_only=True)["Report"]
    return sorted(round(cell.value, 4) for row in sheet.iter_rows() for cell in row if isinstance(cell.value, int | float))


@needs_libreoffice
def test_libreoffice_refreshes_the_result_to_the_same_numbers(tmp_path):
    pivots = {
        "simple": [Pivot(["Client"], [SALES], ["Region"])], "several": [Pivot(["Region", "Client"], [SALES, COST], ["Year"])], "tabular": [Pivot(["Region", "Client"], [SALES], layout="tabular")],
        "filtered": [Pivot(["Client"], [SALES], pages={"Region": None}, hidden={"Region": ["West"], "Client": ["Zentrix Corp"]}, at=(6, 0))], "share": [Pivot(["Client"], [SALES], ["Region"], share="percentOfCol")],
        "two": [Pivot(["Client"], [("Sales", "max"), ("Cost", "min")]), Pivot(["Year"], [("Sales", "count")], at=(3, 9))],
    }
    results = []
    for name, some in pivots.items():
        result = anonymize(make(tmp_path / f"{name}.xlsx", TABLE, *some), tmp_path / f"{name}-out.xlsx", find_names=False, ocr=False).output
        held = parts(result)
        assert len([part for part in held if part.startswith("xl/pivotTables/p")]) == len(some)
        results.append(result)
    wanted = [_numbers(result) for result in results]
    for result in results:  # the numbers in the cells are taken away, so only a refresh can bring them back
        held = parts(result)
        held[REPORT] = re.sub(rb"<c r=\"\w+\"(?: s=\"\d+\")?><v>[^<]*</v></c>", b"", held[REPORT])
        pack(result, held)
    assert [_numbers(path) for path in _through_libreoffice(tmp_path, *results)] == wanted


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
    assert [_numbers(path) for path in _through_libreoffice(tmp_path, *results)] == [_numbers(path) for path in results]
    assert _numbers(results[0]) != _numbers(sources[0])
