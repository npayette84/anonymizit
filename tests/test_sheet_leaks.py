"""Every way that was found once to read a name or a real number in the result of a workbook. All data is invented."""

import datetime
import html
import random
import re
import shutil
import subprocess
import time
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
import pytest
import xlsxwriter
from pivot_files import Made, Pivot, make

from anonymizit import Settings, anonymize
from anonymizit.engines.sheet_read import spelled
from anonymizit.errors import LeakFound, Unsupported
from anonymizit.finders import Finder
from anonymizit.sheets.functions import _place, wildcard

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
SHEET = "xl/worksheets/sheet1.xml"
BASE = [["Item", "Amount"], ["a", 5100], ["b", 6200], ["c", 7300]]
KNOWN = {"known_names": ["Quill Demo Ltd. | Quill Demo | Quill", "Boreal Freight Demo Inc. | Boreal Freight | Boreal"]}


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


class Out:
    def __init__(self, path, report):
        self.path, self.report, self.parts = path, report.as_text(), parts(path)
        raw = [d.decode("utf-8", "ignore") for n, d in self.parts.items() if "theme" not in n]
        self.text = "\n".join(raw + [re.sub(r"<[^>]+>", "", t) for t in raw])

    def grid(self):
        sheet = openpyxl.load_workbook(self.path, data_only=True).worksheets[0]
        return [[c.value for c in row] for row in sheet.iter_rows()]


@pytest.fixture
def go(tmp_path):
    def run(rows, more=None, inject=None, **options):
        path = tmp_path / "in.xlsx"
        book = xlsxwriter.Workbook(path, {"in_memory": True})
        book.set_properties({"created": datetime.datetime(2025, 1, 2)})  # the same file, so the same shifts, every time
        sheet = book.add_worksheet("Sheet1")
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if isinstance(value, tuple):
                    sheet.write_formula(r, c, value[0], None, value[1])
                elif isinstance(value, str) and value.startswith("="):
                    sheet.write_formula(r, c, value, None, "")
                elif value is not None:
                    sheet.write(r, c, value)
        if more:
            more(book, sheet)
        book.close()
        if inject:
            held = parts(path)
            inject(held)
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                for name, data in held.items():
                    z.writestr(name, data)
        result = anonymize(path, tmp_path / "out.xlsx", find_names=False, ocr=False, **options)
        return Out(result.output, result.report)

    return run


def swap(old, new, name=SHEET):
    def change(held):
        assert old.encode() in held[name]
        held[name] = held[name].replace(old.encode(), new.encode(), 1)

    return change


def add_part(held, name, data, kind, owner, link=None):
    held[name] = data.encode()
    types = "[Content_Types].xml"
    held[types] = held[types].replace(b"</Types>", f'<Override PartName="/{name}" ContentType="{kind}"/></Types>'.encode())
    if link:
        folder, base = owner.rsplit("/", 1)
        rels = f"{folder}/_rels/{base}.rels"
        empty = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        held[rels] = held.get(rels, empty).replace(b"</Relationships>", f'<Relationship Id="rId990" Type="{OFFICE}/{link}" Target="/{name}"/></Relationships>'.encode())


def said(out, word):
    """The report has a line for a person to look at, with this word in it."""
    look = out.report.split("## Look at these")[-1].split("## Hidden")[0] if "## Look at these" in out.report else ""
    return re.search(word, look, re.I)


# --- names --------------------------------------------------------------------------------------------------


def test_lambda_call_keeps_a_listed_name(go):
    def more(book, sheet):
        book.define_name("Boreal_Rate", "=_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)")
        sheet.write_formula("D1", "=Boreal_Rate(B2)", None, 10200)

    assert "Boreal" not in go(BASE, more, **KNOWN).text


@pytest.mark.parametrize("formula", ["=QuillPrice(B2)", "=_xll.QUILL_PRICE(B2)"])
def test_add_in_function_keeps_a_listed_name(go, formula):
    assert not re.search("quill", go([*BASE, ["d", (formula, 5)]], **KNOWN).text, re.I)


def _summit(book, sheet):
    sheet.insert_textbox("D2", "Report for Summit Power")
    book.add_worksheet("Summit Power 2024")


CLIENTS = [["Client", "Amount"], ["Summit Power", 5100], ["Zentrix", 6100]]


def test_client_of_ordinary_words_stays_outside_its_column(go):
    assert "Summit Power" not in go(CLIENTS, _summit).text


def test_report_holds_that_client(go):
    def more(book, sheet):
        book.add_worksheet("Summit Power 2024").write(0, 0, "Notes of Summit Power on price")

    assert "Summit Power" not in go(CLIENTS, more).report


def test_header_with_a_font_code_inside_the_name(go):
    header = '&amp;C&amp;"Arial,Bold"Quill &amp;"Arial,Regular"Demo Ltd.'
    out = go(BASE, inject=swap("</sheetData>", f"</sheetData><headerFooter><oddHeader>{header}</oddHeader></headerFooter>"), known_names=["Quill Demo Ltd."])
    assert "Quill" not in out.text


def test_custom_sort_list(go):
    sort = '</sheetData><sortState ref="A2:B4"><sortCondition ref="A2:A4" customList="Quill Demo,Other"/></sortState>'
    assert "Quill" not in go(BASE, inject=swap("</sheetData>", sort), **KNOWN).text


def _table(book, sheet):
    sheet.add_table(0, 0, 3, 1, {"name": "Sales", "columns": [{"header": "Item"}, {"header": "Amount"}]})


def test_cell_style_names_in_a_table(go):
    def inject(held):
        name = next(n for n in held if n.startswith("xl/tables/"))
        held[name] = held[name].replace(b"<table ", b'<table headerRowCellStyle="Quill Demo" ', 1).replace(b"<tableColumn ", b'<tableColumn dataCellStyle="Quill Demo" ', 1)
        held["xl/styles.xml"] = held["xl/styles.xml"].replace(b"</cellStyles>", b'<cellStyle name="Quill Demo" xfId="0"/></cellStyles>')

    assert "Quill" not in go(BASE, _table, inject, **KNOWN).text


def test_number_format_with_escaped_letters(go):
    out = go(BASE, lambda book, sheet: sheet.write(1, 1, 5100, book.add_format({"num_format": r"0\ \Q\u\i\l\l"})), **KNOWN)
    assert "Quill" not in out.text.replace("\\", "")


def test_strings_of_unknown_metadata(go):
    data = f'<metadata xmlns="{MAIN}"><metadataTypes count="1"><metadataType name="XLDAPR"/></metadataTypes><metadataStrings><s v="Quill Demo"/></metadataStrings></metadata>'
    assert "Quill" not in go(BASE, inject=lambda held: add_part(held, "xl/metadata.xml", data, f"{TYPE}.sheetMetadata+xml", "xl/workbook.xml", "sheetMetadata"), **KNOWN).text


@pytest.mark.parametrize("old,new", [('<row r="2"', '<row note="Quill Demo" r="2"'), ("<worksheet ", '<worksheet xmlns:quilldemo="http://quill-demo.example/quill" ')])
def test_unknown_attributes_and_namespaces(go, old, new):
    assert not re.search("quill", go(BASE, inject=swap(old, new), **KNOWN).text, re.I)


# --- parts and cells that are never read ------------------------------------------------------------------------

LOST = f'<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>648123</v></c><c r="B1" t="inlineStr"><is><t>odile.vasseur</t></is></c></row></sheetData></worksheet>'


@pytest.mark.parametrize("link", [None, "worksheet"])
def test_a_sheet_that_the_workbook_does_not_list(go, link):
    assert "648123" not in go(BASE, inject=lambda held: add_part(held, "xl/worksheets/sheet9.xml", LOST, f"{TYPE}.worksheet+xml", "xl/workbook.xml", link)).text


def test_second_part_with_shared_strings(go):
    data = f'<sst xmlns="{MAIN}"><si><t>648 123 $</t></si></sst>'
    assert "648 123" not in go(BASE, inject=lambda held: add_part(held, "xl/sharedStrings2.xml", data, f"{TYPE}.sharedStrings+xml", "xl/workbook.xml", "sharedStrings")).text


def test_table_part_whose_link_has_other_capitals(go):
    """Excel does not look at capitals in the names of parts. Here the link is dropped and the part stays, unread."""

    def inject(held):
        name = next(n for n in held if n.startswith("xl/tables/"))
        held["xl/tables/Table1.xml"] = held.pop(name).replace(b'name="Item"', b'name="648 123 $"')

    assert "648 123" not in go(BASE, _table, inject).text


@pytest.mark.parametrize("cell", ['<c r="B2"><v>5100</v><v>648123</v></c>', '<c r="B2"><v>5100</v><is><t>648123</t></is></c>', '<c r="B2"><v>648123</v></c><c r="B2"><v>5100</v></c>', '<c r="B2" t="b"><v>648123</v></c>'])
def test_second_content_of_a_cell(go, cell):
    assert "648123" not in go(BASE, inject=swap('<c r="B2"><v>5100</v></c>', cell)).text


# --- amounts that stay without a word in the report -----------------------------------------------------------------


@pytest.mark.parametrize(
    "formula,saved",
    [
        ("=520000+498123", 1018123), ("=498123*1.05", 523029.15), ("=ROUND(498123/12,2)", 41510.25), ("=-498123", -498123), ("=IFERROR(498123,0)", 498123),
        ("=IFERROR(B2*498123,0)", 2540427300), ('=SUMIF(B2:B4,">498123")', 0), ("=PMT(0.05/12,60,-498123)", 9400.18), ("=SUM({498123,5})", 498128),
    ],
)
def test_amount_typed_into_a_formula(go, formula, saved):
    out = go([*BASE, ["d", (formula, saved)]])
    assert "498123" not in out.text or said(out, "amount")


def test_axis_of_a_sparkline(go):
    inside = f'<x14:sparklineGroups xmlns:xm="{XM}"><x14:sparklineGroup manualMax="648123" maxAxisType="custom"><x14:sparklines><x14:sparkline><xm:f>Sheet1!B2:B4</xm:f><xm:sqref>C2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups>'
    out = go(BASE, inject=swap("</worksheet>", f'<extLst><ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" xmlns:x14="{X14}">{inside}</ext></extLst></worksheet>'))
    assert "648123" not in out.text or said(out, "amount")


def test_limit_inside_a_number_format(go):
    out = go(BASE, lambda book, sheet: sheet.write(1, 1, 5100, book.add_format({"num_format": '[>=648123]0.0,"K";0'})))
    assert "648123" not in out.text or said(out, "amount")


def test_list_of_amounts_to_choose_from(go):
    out = go(BASE, lambda book, sheet: sheet.data_validation("D1", {"validate": "list", "source": ["648123", "748123"]}))
    assert "648123" not in out.text or said(out, "amount")


def test_error_bars_of_a_chart(go):
    def more(book, sheet):
        chart = book.add_chart({"type": "line"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$4", "y_error_bars": {"type": "fixed", "value": 648123}})
        sheet.insert_chart("D2", chart)

    assert "648123" not in go(BASE, more).text


CHART = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart><c:ser><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>648123</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>'
WATERFALL = '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart><cx:plotArea><cx:axis id="1"><cx:valScaling max="648123"/></cx:axis></cx:plotArea></cx:chart></cx:chartSpace>'


@pytest.mark.parametrize("name,data,kind", [("chart9", CHART, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"), ("chartEx9", WATERFALL, "application/vnd.ms-office.chartex+xml")])
def test_chart_copy_without_a_formula_and_axis_of_a_new_chart(go, name, data, kind):
    assert "648123" not in go(BASE, inject=lambda held: add_part(held, f"xl/charts/{name}.xml", data, kind, SHEET, "chart")).text


def test_difference_to_a_typed_zero_is_the_real_amount(go):
    out = go([["Item", "Budget", "Actual", "Variance"], ["a", 0, 13007, "=C2-B2"], ["b", 9005, 9105, "=C3-B3"], ["c", 7105, 7005, "=C4-C4"]])
    assert "13007" not in out.text or said(out, "real numbers")


# --- getting the real numbers back ------------------------------------------------------------------------------------


def test_a_typed_total_gives_the_shift(go):
    real = [52137, 88412, 61903, 71255, 93418]
    now = [row[1] for row in go([["Cost", "Amount"], *([f"c{i}", v] for i, v in enumerate(real)), ["Total", sum(real)]]).grid()[1:]]
    shift = (sum(now[:5]) - now[5]) / 4
    assert round(now[0] - shift) != real[0]


def test_a_typed_variance_gives_the_shift(go):
    out = go([["Cost", "Budget", "Actual", "Variance"], ["a", 58162, 46963, -11199], ["b", 119279, 146093, 26814], ["c", 221394, 197139, -24255]])
    _, budget, actual, variance = out.grid()[2]
    assert budget - (variance - (actual - budget)) != 119279


def test_a_typed_percentage_and_a_kept_gap_give_the_amount(go):
    rows = [["Cost", "Budget", "Actual", "Variance", "Var %"], ["a", 648123, 698123, "=C2-B2", None], ["b", 9000, 9100, "=C3-B3", None]]
    out = go(rows, lambda book, sheet: sheet.write(1, 4, 50000 / 648123, book.add_format({"num_format": "0.0%"})))
    row = out.grid()[1]
    assert round(row[3] / row[4]) != 648123


def test_round_numbers_do_not_show_how_far_they_moved(go):
    real = [50000, 60000, 65000, 70000, 80000, 90000, 100000]
    now = [row[1] for row in go([["Item", "Salary"], *([f"i{i}", v] for i, v in enumerate(real))]).grid()[1:]]
    assert len({b - a for a, b in zip(real, now)}) == 1 and now[0] != real[0]
    assert (now[0] - real[0]) % 1000 == 0  # an odd shift on round numbers would be easy to take off again


# --- formulas, gaps and time -------------------------------------------------------------------------------------------


def test_a_gap_written_as_a_sum_stays_or_is_reported(go):
    out = go([["Item", "Budget", "Actual", "Variance"], ["a", 13007, 12000, ("=SUM(B2,-C2)", 1007)], ["b", 9005, 8505, ("=B3+(-C3)", 500)]])
    now = out.grid()
    assert (now[1][3], now[2][3]) == (1007, 500) or said(out, "Differences")


def test_indirect_to_a_renamed_table(go):
    def more(book, sheet):
        sheet.add_table(0, 0, 3, 1, {"name": "BorealSales", "columns": [{"header": "Item"}, {"header": "Amount"}]})
        sheet.write_formula("D1", '=SUM(INDIRECT("BorealSales[Amount]"))', None, 18600)

    out = go(BASE, more, **KNOWN)
    assert out.grid()[0][3] != "#REF!" or said(out, "Sheet1!D1")


def test_a_short_text_in_a_formula_does_not_stop_the_clock(go):
    start = time.process_time()
    go([*BASE, ["d", ('=IF(B1="' + "m" * 24 + '!",1,0)', 0)]])
    assert time.process_time() - start < 15


def test_few_sums_over_a_long_range(go):
    start = time.process_time()
    go([["Client", "Amount", "Sum"], *([f"c{i}", 1000 + i, f"=SUMPRODUCT((A$2:A$65536=A{i + 2})*B$2:B$65536)"] for i in range(5))])
    assert time.process_time() - start < 40


def test_one_small_file_with_a_huge_array_formula(go):
    with pytest.raises(Unsupported, match="too many cells"):
        go(BASE, inject=swap("</sheetData>", '<row r="9"><c r="D9"><f t="array" ref="D9:D1000009">B2</f></c></row></sheetData>'))


# --- what a second reader found --------------------------------------------------------------------------------------------

SALES = [481230, 512870, 390410, 610233, 455120]


def _line(xs, ys):
    """The slope of a straight line through these points."""
    x, y = sum(xs) / len(xs), sum(ys) / len(ys)
    return sum((a - x) * (b - y) for a, b in zip(xs, ys)) / sum((a - x) ** 2 for a in xs)


def test_a_typed_commission_does_not_give_the_sales_away(go):
    rates = [0.05, 0.07, 0.04, 0.06, 0.05]
    rows = [["Seller", "Sales", "Rate", "Commission"], *([f"s{i}", sale, rate, round(sale * rate, 2)] for i, (sale, rate) in enumerate(zip(SALES, rates)))]
    now = go(rows).grid()[1:]
    shift = -_line([row[2] for row in now], [row[3] - row[2] * row[1] for row in now])
    assert abs(now[0][1] - shift - SALES[0]) > 1000


def test_a_typed_share_of_the_total_moves_with_it(go):
    rows = [["Region", "Sales", "Share of total"], *([f"r{i}", sale, round(sale / sum(SALES), 4)] for i, sale in enumerate(SALES)), ["Total", sum(SALES), None]]
    now = go(rows).grid()[1:]
    assert now[0][1] != SALES[0] and abs(now[0][2] - now[0][1] / now[-1][1]) < 0.0001 and now[-1][1] == sum(row[1] for row in now[:-1])


def test_a_typed_total_above_its_parts(go):
    now = [row[1] for row in go([["Cost", "Amount"], ["Total costs", sum(SALES)], *([f"c{i}", v] for i, v in enumerate(SALES))]).grid()[1:]]
    assert now[0] == sum(now[1:]) and now[1] != SALES[0]


def test_a_raise_of_the_same_part_for_everybody(go):
    pay = [92767, 50312, 41809, 38718, 32597, 82637]
    rows = [["Who", "Current salary", "New salary"], *([f"p{i}", v, round(v * 1.03)] for i, v in enumerate(pay))]
    now = go(rows).grid()[1:]
    assert all(abs((row[2] - row[1]) / 0.03 - v) > 1000 for row, v in zip(now, pay)) and all(row[2] > row[1] for row in now)
    worked = go([["Who", "Salary", "New", "Increase"], *([f"p{i}", v, round(v * 1.03), f"=C{i + 2}-B{i + 2}"] for i, v in enumerate(pay))])
    assert said(worked, "same share of every amount")


def test_a_variance_in_front_of_its_two_sides(go):
    now = go([["Item", "Variance", "Budget", "Actual"], ["a", 11199, 46963, 58162], ["b", 26814, 119279, 146093], ["c", 24255, 197139, 221394]]).grid()[1:]
    assert [row[1] for row in now] == [11199, 26814, 24255] == [row[3] - row[2] for row in now] and now[0][2] != 46963


def test_a_chart_and_a_list_from_another_workbook(go):
    def more(book, sheet):
        chart = book.add_chart({"type": "line"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$4", "name": "=Sheet1!$B$1"})
        sheet.insert_chart("D2", chart)
        sheet.data_validation("D1", {"validate": "list", "source": "=Sheet1!$A$2:$A$4"})

    def inject(held):
        name = "xl/charts/chart1.xml"
        held[name] = held[name].replace(b"Sheet1!$B$2:$B$4", b"'[Harbo budget.xlsx]Vexa'!$B$2:$B$4")
        held[SHEET] = held[SHEET].replace(b"Sheet1!$A$2:$A$4", b"'[1]Harbo rates'!$A$1:$A$4")

    assert "Harbo" not in go(BASE, more, inject).text


def test_words_that_could_be_names_outside_the_cells_are_reported(go):
    def more(book, sheet):
        sheet.data_validation("D1", {"validate": "list", "source": ["Silver Lake", "Harbour Gate"]})
        sheet.write_formula("D2", '=IF(B2>0,"Stone Bridge Mill","")', None, "Stone Bridge Mill")

    assert said(go(BASE, more), "could be names, in formulas")


def test_the_first_letters_of_a_removed_name_are_reported(go):
    assert said(go([["Client", "Amount"], ["Zentrix Corp", 5100], ["Quill Demo", 6100], [None, ('=IF(LEFT(A2,5)="Zentr",1,0)', 1)]]), "part of a name")


@pytest.mark.parametrize("code", ['"648123 $"', '0" of 648 123 $"'])
def test_amount_written_into_a_number_format(go, code):
    out = go(BASE, lambda book, sheet: sheet.write(1, 1, 5100, book.add_format({"num_format": code})))
    assert "648123" not in out.text.replace(" ", "")


def test_format_of_the_numbers_in_a_chart(go):
    def more(book, sheet):
        chart = book.add_chart({"type": "line"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$4", "data_labels": {"value": True, "num_format": '[>=648123]0.0,"K";0" for Harbo"'}})
        sheet.insert_chart("D2", chart)

    assert not re.search("648123|Harbo", go(BASE, more).text)


@pytest.mark.parametrize("formula,saved", [("=100000+498123", 598123), ("=B2+1000000", 1005100), ("=B2+2000", 7100), ("=IF(B3>1000000,1,2)", 2)])
def test_round_amounts_in_formulas(go, formula, saved):
    out = go([*BASE, ["d", (formula, saved)]])
    assert not re.search(r"<f>[^<]*(?:100000|1000000|2000)\b", out.parts[SHEET].decode()) or said(out, "amount")


def test_a_limit_that_is_also_an_account_number(go):
    out = go([["Account no", "Spent", "Flag"], [50000, 48123, ('=IF(B2>50000,"Over","OK")', "OK")], [61234, 52123, ('=IF(B3>50000,"Over","OK")', "Over")]])
    assert "B2>50000" in out.parts[SHEET].decode().replace("&gt;", ">") and "<v>50000</v>" not in out.text


def test_days_and_percentages_in_formulas_stay_like_those_in_the_cells(go):
    out = go([*BASE, ["d", ('=COUNTIF(A2:A5,"<3/15/2024")', 0)], ["e", ('=VALUE("12%")', 0.12)], ["f", ('=SUMIF(A2:A5,">=2024-02-15",B2:B5)', 7)]])
    assert not re.search("DATE_|PERCENT_", out.text) and out.grid()[6][1] is None


def test_a_name_that_stood_for_another_file(go):
    def inject(held):
        held["xl/workbook.xml"] = held["xl/workbook.xml"].replace(b"Sheet1!$A$2:$B$4", b"[1]Rates!$A$1:$B$9")

    out = go([*BASE, ["d", ('=VLOOKUP("b",Rates,2,FALSE)', 6200)]], lambda book, sheet: book.define_name("Rates", "=Sheet1!$A$2:$B$4"), inject)
    assert "Rates" not in out.text and isinstance(out.grid()[4][1], int | float)


@pytest.mark.parametrize("name", ["Zentrix", "Sales_Zentrix", "ZentrixTotal"])
def test_a_customer_in_the_name_of_a_range(go, name):
    out = go([["Client", "Amount"], ["Zentrix", 5100], ["Quillon", 6100]], lambda book, sheet: book.define_name(name, "=Sheet1!$B$2"))
    assert "entrix" not in out.text


def test_a_shared_formula_of_typed_numbers(go):
    def inject(held):
        held[SHEET] = held[SHEET].replace(b"<f>1200+300</f>", b'<f t="shared" ref="B5:B6" si="0">1200+300</f>').replace(b"<f>1200+300+0</f>", b'<f t="shared" si="0"/>')

    out = go([*BASE, ["d", ("=1200+300", 1500)], ["e", ("=1200+300+0", 1500)]], inject=inject)
    assert "1200" not in out.parts[SHEET].decode()


def test_a_long_list_and_a_short_title(go):
    names = [f"Ox{chr(97 + i)}" for i in range(26)] + [f"Ub{chr(97 + i)}" for i in range(20)]

    def more(book, sheet):
        sheet.data_validation("D1", {"validate": "list", "source": names})
        sheet.data_validation("D2", {"validate": "any", "input_title": "Ask Oxa, Oxb, Oxc or Oxd first"})

    text = go(BASE, more, known_names=names).parts[SHEET].decode()
    assert all(len(found) <= 257 for found in re.findall(r"<formula1>(.*?)</formula1>", text)) and len(re.search(r'promptTitle="([^"]*)"', text)[1]) <= 32


def test_a_listed_name_of_two_letters(go):
    assert not re.search(r"\bTD\b", go([["Item", "Amount"], ["Paid to TD", 5100], ["Rent", 700]], known_names=["TD"]).text)


def test_two_spellings_of_one_word_stay_two(go):
    out = go([*BASE, ["d", ('=IF(A2="YES",1,0)', 0)], ["e", ('=IF(A2="Yes",1,0)', 0)]])
    assert '"YES"' in out.parts[SHEET].decode() and '"Yes"' in out.parts[SHEET].decode()


def test_a_day_of_birth_moves_and_other_days_stay(go):
    def more(book, sheet):
        day = book.add_format({"num_format": "yyyy-mm-dd"})
        for row, (born, hired) in enumerate([(29221, 45000), (31415, 45100)], 1):
            sheet.write(row, 1, born, day)
            sheet.write(row, 2, hired, day)

    now = go([["Employee", "Date of birth", "Hired"], ["Zentrix"], ["Quillon"]], more).parts[SHEET].decode()
    assert "29221" not in now and "31415" not in now and "45000" in now and "45100" in now


def test_many_codes_do_not_take_minutes(go):
    start = time.process_time()
    go([["Item", "Amount"], *([f"p{1000 + i}", 1000 + i * 7] for i in range(1000))])
    assert time.process_time() - start < 40


# --- and what was still open after that ---------------------------------------------------------------------------------------


def _moved_apart(real, now):
    """Not one shift for all, which a reader can solve."""
    return len({round(b - a, 2) for a, b in zip(real, now)}) > 1


def test_sums_by_a_text_that_ends_in_a_year(go):
    rows = [["Phase", "Cost"], ["Phase 2024", 5100], ["Phase 2025", 4870], ["Phase 2024", 7300], ["Phase 2024", 12000, "=SUMIF(A2:A4,A5,B2:B4)", "=B5-C5"]]
    out = go([["Phase", "Cost", "Spent", "Variance"], *rows[1:]])
    assert out.grid()[4][3] == -400


def test_small_numbers_that_add_up(go):
    real = [[12, 15, 11, 14, 52], [21, 18, 24, 19, 82], [8, 9, 7, 11, 35]]
    now = [row[1:] for row in go([["Product (M$)", "Q1", "Q2", "Q3", "Q4", "Full year"], *([f"p{i}", *row] for i, row in enumerate(real))]).grid()[1:]]
    assert all(sum(row[:4]) == row[4] for row in now) and now != real


@pytest.mark.parametrize("formula,shown", [('=SWITCH(A2,50000,"Cash",61234,"Rent","?")', "Cash"), ('=IF(OR(A3={61234,61235}),"Rent","?")', "Rent")])
def test_account_numbers_in_a_list_inside_a_formula(go, formula, shown):
    out = go([["Account no", "Spent", "Name"], [50000, 48123, (formula, shown)], [61234, 52123]])
    assert out.grid()[1][2] == shown and not re.search("50000|61234", out.parts[SHEET].decode())


def test_a_typed_rate_that_fits_by_chance_stays(go):
    rows = [["Hours", "Price", "Discount rate", "Net"], *([h, p, 0.1, f"=A{i}*B{i}*(1-C{i})"] for i, (h, p) in enumerate([(8, 80), (5, 95), (7, 140), (6, 75)], 2))]
    assert [row[2] for row in go(rows).grid()[1:]] == [0.1] * 4


def test_two_tables_below_each_other(go):
    second = [455120, 612870, 390410]
    rows = [["Item", "Amount"], ["a", 481230], ["b", 512870], ["c", 390410], ["Total", "=SUM(B2:B4)"], [], ["Item", "Amount"], *([f"d{i}", v] for i, v in enumerate(second)), ["Total", sum(second)]]
    now = [row[1] for row in go(rows).grid()[7:]]
    assert sum(now[:3]) == now[3] and now[0] != second[0]


@pytest.mark.parametrize("off", [1, -2])
def test_a_typed_total_of_rounded_numbers(go, off):
    real = [481, 513, 390, 610, 455]
    now = [row[1] for row in go([["Cost", "Amount"], *([f"c{i}", v] for i, v in enumerate(real)), ["Total costs", sum(real) + off]]).grid()[1:]]
    assert now[5] - sum(now[:5]) == off and now[0] != real[0]


@pytest.mark.parametrize("bonus", [False, True])
def test_a_raise_with_one_promotion_or_a_bonus_between(go, bonus):
    pay = [92767, 50312, 41809, 38718, 32597, 82637]
    new = [round(v * (1.1 if i == 2 else 1.03)) for i, v in enumerate(pay)]
    middle = [[4000 + 137 * i] for i in range(6)] if bonus else [[]] * 6
    now = go([["Who", "Current salary", *(["Bonus"] if bonus else []), "New salary"], *([f"p{i}", a, *m, b] for i, (a, m, b) in enumerate(zip(pay, middle, new)))]).grid()[1:]
    assert _moved_apart([pay[0], new[0]], [now[0][1], now[0][-1]])


def test_steady_growth(go):
    real = [812345, 877333, 947519, 1023321]
    assert _moved_apart(real, go([["Year", "2021 a", "2022 a", "2023 a", "2024 a"], ["Revenue", *real]]).grid()[1][1:])


def test_typed_shares_without_a_total_and_in_hundreds(go):
    whole = sum(SALES)
    now = go([["Region", "Sales", "Share"], *([f"r{i}", v, round(v / whole, 4)] for i, v in enumerate(SALES))]).grid()[1:]
    assert abs(now[0][2] - now[0][1] / sum(row[1] for row in now)) < 0.0001
    now = go([["Region", "Sales", "Share %"], *([f"r{i}", v, round(100 * v / whole, 1)] for i, v in enumerate(SALES)), ["Total", whole, 100]]).grid()[1:]
    assert abs(now[0][2] - 100 * now[0][1] / now[-1][1]) < 0.1 and now[0][1] != SALES[0]


def test_a_commission_with_its_rate_typed_as_5(go):
    rates = [5, 7, 4, 6, 5]
    now = go([["Seller", "Sales", "Rate %", "Commission"], *([f"s{i}", v, r, round(v * r / 100, 2)] for i, (v, r) in enumerate(zip(SALES, rates)))]).grid()[1:]
    assert all(abs(row[3] - row[1] * row[2] / 100) < 0.01 for row in now) and now[0][1] != SALES[0]


@pytest.mark.parametrize("two", [False, True])
def test_a_bank_statement_with_typed_balances(go, two):
    changes = [-1234.5, 8200, -310.25, -4477.1, 6150, -95.4]
    balance, rows = 50000, [["Text", *(["Money out", "Money in"] if two else ["Amount"]), "Balance"], ["Opening", *([None, None] if two else [None]), 50000]]
    for i, change in enumerate(changes):
        balance = round(balance + change, 2)
        rows.append([f"x{i}", *([-change if change < 0 else None, change if change > 0 else None] if two else [change]), balance])
    now = [row[-1] for row in go(rows).grid()[1:]]
    assert all(abs((b - a) - change) > 0.02 for a, b, change in zip(now, now[1:], changes))


def test_a_name_from_another_file_in_rules_lists_and_names(go):
    def more(book, sheet):
        book.define_name("Harbo_rates", "=Sheet1!$A$2:$A$4")
        book.define_name("Second", "=OFFSET(Harbo_rates,1,0)")
        sheet.data_validation("D1", {"validate": "list", "source": "=Harbo_rates"})
        sheet.conditional_format("B2:B4", {"type": "formula", "criteria": "=B2>MAX(Harbo_rates)", "format": book.add_format({"bold": True})})

    def inject(held):
        held["xl/workbook.xml"] = held["xl/workbook.xml"].replace(b">Sheet1!$A$2:$A$4<", b">[1]Rates!$A$1:$A$4<")

    assert "Harbo" not in go(BASE, more, inject).text


def test_a_new_kind_of_chart_from_another_workbook(go):
    chart = WATERFALL.replace("<cx:chart>", "<cx:chartData><cx:data id=\"0\"><cx:strDim type=\"cat\"><cx:f>'[Harbo budget.xlsx]Vexa'!$A$2:$A$4</cx:f></cx:strDim></cx:data></cx:chartData><cx:chart>")
    assert "Harbo" not in go(BASE, inject=lambda held: add_part(held, "xl/charts/chartEx9.xml", chart, "application/vnd.ms-office.chartex+xml", SHEET, "chart")).text


@pytest.mark.parametrize("head", ["D.O.B.", "Née le", "Né(e) le", "Birth", "Date de naiss."])
def test_days_of_birth_under_other_heads(go, head):
    def more(book, sheet):
        day = book.add_format({"num_format": "yyyy-mm-dd"})
        other = book.add_worksheet("Two")
        other.write(0, 0, head)
        for place in (sheet, other):
            place.write(1, 1 if place is sheet else 0, 29221, day)

    out = go([["Employee", head], ["Zentrix"]], more)
    first, second = (re.search(r"<v>(\d{5})</v>", out.parts[f"xl/worksheets/sheet{n}.xml"].decode())[1] for n in (1, 2))
    assert first == second != "29221"


def test_the_report_does_not_call_a_year_an_amount(go):
    out = go([*BASE, ["d", ('=SUMIF(A2:A4,"FY2024",B2:B4)', 0)], ["e", ('=COUNTIF(A2:A4,">=2024-01-01")', 0)]])
    assert not said(out, "Amounts typed into formulas")


def test_equal_rows_are_one_chance_and_not_six(go):
    now = go([["Name", "Hours per day", "Days", "Hourly rate", "Pay"], *([f"p{i}", 8, 20, 40, f"=B{i}*C{i}*D{i}"] for i in range(2, 8))]).grid()[1:]
    assert all(row[3] != 40 and row[4] != 6400 for row in now)


def test_a_typed_amount_is_exactly_its_quantity_times_its_price(go):
    lines = [["Desk", 120, 125, 15000, 15000], ["Bolt", 1600, 31.25, 50000, 46500], ["Sofa", 96, 250, 24000, 12000]]
    now = go([["Item", "Qty", "Unit price", "Amount", "Paid", "Balance due"], *([*line, f"=D{i}-E{i}"] for i, line in enumerate(lines, 2))]).grid()[1:]
    assert [row[5] for row in now] == [0, 3500, 12000]
    assert all(abs(row[1] * row[2] - row[3]) < 0.01 for row in now)


def test_a_birthday_party_is_no_year_of_birth(go):
    now = go([["Item", "Budget", "Actual", "Variance"], ["Rent", 9005, 8900, "=C2-B2"], ["Birthday parties", 2000, 1950, "=C3-B3"], ["Travel", 7105, 7005, "=C4-B4"]]).grid()[1:]
    assert [row[3] for row in now] == [-105, -50, -100]


def test_a_subtotal_of_two_single_cells_is_a_total(go):
    now = [row[1] for row in go([["Item", "Amount"], ["a", 1207], ["b", 3308], ["Subtotal", "=B2+B3"], ["c", 2203], ["d", 2904], ["Subtotal", 5107], ["Total", 9622]]).grid()[1:]]
    assert now[3] + now[4] == now[5] and now[2] + now[5] == now[6] and now[3] != 2203


@pytest.mark.parametrize("growth", [0.2404, 0.24])
@pytest.mark.parametrize("rows", [1, 2, 4])
def test_equal_rows_with_a_growth_that_somebody_typed(go, growth, rows):
    now = go([["Client", "Sales A", "Sales B", "Growth %"], *([f"c{i}", 5012, 6217, growth] for i in range(rows))]).grid()[1:]
    assert all(abs(row[3] - (row[2] - row[1]) / row[1]) < 0.006 and row[3] != growth for row in now)


def test_equal_rows_with_a_commission(go):
    now = go([["Seller", "Sales", "Rate %", "Commission"], *([f"s{i}", 25012, 5, 1250.6] for i in range(4))]).grid()[1:]
    assert all(abs(row[1] * row[2] / 100 - row[3]) < 0.01 and row[1] != 25012 for row in now)


@pytest.mark.parametrize("head", ["DOB", "Naissance", "Année naissance", "Birthday", "Birthdate"])
def test_a_column_with_only_the_year_of_birth(go, head):
    real = [1985, 1972, 1990]
    now = [row[1] for row in go([["Name", head, "Salary"], *([f"p{i}", year, 50123 + 731 * i] for i, year in enumerate(real))]).grid()[1:]]
    assert all(a != b for a, b in zip(now, real))


def test_a_typed_amount_that_was_rounded_down_to_hundreds(go):
    go([["Item", "Qty", "Unit price", "Amount"], ["Desk", 602, 25, 15000], ["Sofa", 96, 250, 24000]])


# --- account numbers in quotes, and cells that a what-if table fills -----------------------------------------------------------

ACCOUNTS = [["Account no", "Amount"], [50000, 1200], [61234, 3400], [61234, 950], [72345, 800]]


@pytest.mark.parametrize("condition,shown", [("61234", 2), ("=61234", 2), ("<>61234", 2)])
def test_an_account_number_in_quotes(go, condition, shown):
    out = go([*ACCOUNTS, [None, None, (f'=COUNTIF(A2:A5,"{condition}")', shown), ('=IF(TEXT(A3,"0")="61234","Rent","?")', "Rent")]])
    assert out.grid()[5][2:] == [shown, "Rent"] and "61234" not in out.text


def test_a_limit_in_quotes_stays(go):
    out = go([["Item", "Amount"], ["a", 1200], ["b", 61234], ["c", 72345], [None, None, ('=COUNTIF(B2:B4,"<61234")', 1)]])
    assert '"&lt;61234"' in out.parts[SHEET].decode()


def test_account_numbers_to_choose_from(go):
    assert "61234" not in go(ACCOUNTS, lambda book, sheet: sheet.data_validation("D1", {"validate": "list", "source": ["50000", "61234"]})).text


def test_account_numbers_in_a_filter(go):
    def more(book, sheet):
        sheet.autofilter("A1:B5")
        sheet.filter_column_list("A", ["61234"])

    assert "61234" not in go(ACCOUNTS, more).text


def test_a_what_if_table_that_is_too_large_is_refused(go):
    def table(area):
        return lambda held: held.update({SHEET: re.sub(rb'(<c r="B2"[^>]*>)<v>', rb'\1<f t="dataTable" ref="' + area.encode() + rb'" dt2D="1" dtr="1" r1="D1" r2="D2"/><v>', held[SHEET])})

    with pytest.raises(Unsupported):
        go(BASE, inject=table("B2:B200002"))
    assert go(BASE, inject=table("B2:B4"))


# --- files made to keep it busy forever -------------------------------------------------------------------------------------


def test_wildcards_find_what_a_slow_search_finds():
    chance = random.Random(4)
    for _ in range(4000):
        pattern = "".join(chance.choice("aab*?") for _ in range(chance.randint(0, 6)))
        text = "".join(chance.choice("aab") for _ in range(chance.randint(0, 9)))
        slow = "".join({"*": ".*?", "?": "."}.get(c, c) for c in pattern)
        assert bool(wildcard(pattern).fullmatch(text)) == bool(re.fullmatch(slow, text)), (pattern, text)
        found = re.search(slow, text)
        assert _place(pattern, text, 0) == (found.start() if found else None), (pattern, text)


def test_a_condition_with_many_stars_ends(go):
    start = time.process_time()
    stars = "*a" * 60 + "*b"
    out = go([["a" * 30_000, f'=COUNTIF(A1:A3,"{stars}")', f'=ISNUMBER(SEARCH("{stars}",A1))'], ["b"]])
    assert out.grid()[0][1:] == [0, False] and time.process_time() - start < 20


def test_a_long_chain_of_names_ends(go):
    names = "".join(f"<definedName name=\"chain_{i}\">chain_{i + 1}</definedName>" for i in range(6000)) + "<definedName name=\"chain_6000\">[1]Rates!$A$1</definedName>"
    start = time.process_time()
    out = go(BASE, lambda book, sheet: book.define_name("Mine", "=Sheet1!$A$2"), swap("<definedNames>", f"<definedNames>{names}", "xl/workbook.xml"))
    assert "chain_" not in out.text and "Mine" in out.text and time.process_time() - start < 20


def test_an_account_number_that_is_a_text_in_one_cell(go):
    out = go([["Account no", "Amount"], [50000, 1200], [61234, 3400], ["61234", 950], [72345, 800], [None, None, ('=IF(A4="61234",1,0)', 1), ('=COUNTIF(A2:A5,"61234")', 2), ('=IF(A3=61234,1,0)', 1)]])
    assert out.grid()[5][2:] == [1, 2, 1] and "61234" not in out.text


@pytest.mark.parametrize(
    "formula, shown",
    [
        ('=IF(EXACT(TEXT(A3,"0"),"61234"),"Rent","?")', "Rent"),
        ('=IF(A3=VALUE("61234"),"Rent","?")', "Rent"),
        ('=IF(ISNUMBER(SEARCH("61234",A3)),"Rent","?")', "Rent"),
        ('=IF(TEXT(A3,"00000000")="00061234","Rent","?")', "Rent"),
        ('=IF(A3=IF(B3>0,VALUE("61234"),0),"Rent","?")', "Rent"),
        ('=IF(COUNTIF(A2:A5,IF(B3>5,"61234","72345"))>1,"Rent","?")', "Rent"),
    ],
)
def test_an_account_number_in_quotes_in_any_function(go, formula, shown):
    out = go([*ACCOUNTS, [None, None, (formula, shown)]])
    assert out.grid()[5][2] == shown and "61234" not in out.text


def test_many_codes_in_formulas_and_a_long_list_end(go):
    start = time.process_time()
    go([["Item", "Qty", "Price", "Amount", "x"], *([f"thing {i % 50}", 1 + i % 9, 12.5 + i * 37 % 800, f"=B{i + 2}*C{i + 2}", f'=IF(A{i + 2}="q{i}z",1,0)' if i < 700 else None] for i in range(4000))])
    assert time.process_time() - start < 60


@pytest.mark.parametrize("formula", ['=COUNTIF(A1:A9,"*"&REPT("a",15000)&"b*")', '=MATCH("*"&REPT("a",15000)&"b*",A1:A9,0)', '=SEARCH("*"&REPT("a",15000)&"b*",A1)', f'=COUNTIF(A1:A9,"*{"a" * 7000}b*")'])
def test_a_condition_with_one_very_long_word_ends(go, formula):
    start = time.process_time()
    go([*(["a" * (32_000 - i)] for i in range(9)), [formula]])
    assert time.process_time() - start < 20


@pytest.mark.parametrize(
    "formula",
    [
        '=IF(B2>VALUE("50000"),1,0)',
        '=IF(B2>"50000",1,0)',
        '=IF(VALUE( ("50000") )<=B2,1,0)',
        '=B2-VALUE("50000")',
        '=IF(B2>NUMBERVALUE("50000",".",","),1,0)',
        '=IF(B2>IF(C1=1,VALUE("50000"),VALUE("80000")),1,0)',
        '=MAX(B2,VALUE("50000"))',
        '=IF(IFERROR(VALUE("50000"),0)*2<B2,1,0)',
    ],
)
@pytest.mark.parametrize("as_text", [False, True])
def test_a_limit_in_quotes_that_is_also_an_account_number(go, formula, as_text):
    out = go([["Account no", "Amount"], [50000, 1200], [61234, 3400], *([["50000", 950]] if as_text else []), [None, None, (formula, 0)]])
    assert '"50000"' in out.parts[SHEET].decode()


def test_one_finder_for_two_workbooks(tmp_path):
    settings = Settings(find_names=False, ocr=False)
    finder = Finder(settings)
    out = []
    for n, name in enumerate(["Zentrix", "Quarvex"]):
        path = tmp_path / f"{n}.xlsx"
        book = xlsxwriter.Workbook(path)
        sheet = book.add_worksheet()
        for r, row in enumerate([["Client", "Amount"], [name, 5100], ["Mirelto", 6200]]):
            sheet.write_row(r, 0, row)
        sheet.write_formula("C2", '=IF(B2>1,"31,555.20","77,412.10")', None, "31,555.20")
        sheet.insert_textbox("E2", f"Ask {name} first")
        book.close()
        anonymize(path, tmp_path / f"out{n}.xlsx", settings=settings, finder=finder)
        out.append("".join(d.decode("utf-8", "ignore") for d in parts(tmp_path / f"out{n}.xlsx").values()))
    assert "Zentrix" not in out[0] and "Quarvex" not in out[1]


def test_a_formula_with_thousands_of_brackets_ends(go):
    start = time.process_time()
    go([*ACCOUNTS, [None, None, ("=" + "VALUE(" * 6000 + '"1"' + ',"1")' * 6000, 0)]])
    assert time.process_time() - start < 15


def test_letters_written_as_codes(go):
    """In cells and in the name of a sheet, with a sign in between that nobody sees."""
    def inject(held):
        held["xl/sharedStrings.xml"] = held["xl/sharedStrings.xml"].replace(b">Quill Demo<", b">Qu_x0069_ll_x0007_ D_x0065__x006D_o<").replace(b">Boreal<", b">_x0042_oreal<")
        held["xl/workbook.xml"] = held["xl/workbook.xml"].replace(b'name="Sheet1"', b'name="B_x006f_real"')

    out = go([["Client", "Amount"], ["Quill Demo", 5100], ["Boreal", 6200], ["=B2+B3", 8300]], inject=inject, **KNOWN)
    assert not re.search(r"_x0|Quill|oreal", out.text) and out.parts["xl/sharedStrings.xml"].count(b"COMPANY_") == 2


@pytest.mark.parametrize(
    "written,read", [("a_x005F_x0041_", "a_x005F_x0041_"), ("_xD83D__xDE00_", "\U0001f600"), ("_x_x0030_041_", "A"), ("a_x000D_\nb", "a_x000d_\nb"), ("a_x00A0_b", "a\xa0b"), ("_xD83D_", "\ufffd"), ("_xlfn.XLOOKUP", "_xlfn.XLOOKUP")]
)
def test_what_a_code_stands_for(written, read):
    assert spelled(written) == read


def test_codes_in_a_formula_stay(go):
    """They can be part of what it counts, and part of the name of a range."""
    rows = [["Item", "Amount"], ["a", 5100], ["b", 6200], [None, ('=LEN("_x0041_")+rate_x2024_a', 5107)]]
    out = go(rows, more=lambda book, sheet: book.define_name("rate_x2024_a", "=Sheet1!$B$2"), hide_details=False)
    assert b'LEN("_x0041_")+rate_x2024_a' in out.parts[SHEET].replace(b"&quot;", b'"') and b'name="rate_x2024_a"' in out.parts["xl/workbook.xml"]


def test_a_name_in_codes_in_a_formula_stops_the_file(go):
    with pytest.raises(LeakFound):
        go([["Client", "Amount"], ["Quill Demo", 5100], [None, ('=IF(A2="Qu_x0069_ll Demo",1,0)', 1)]], hide_details=False, **KNOWN)


def test_many_formulas_with_codes_end(go):
    start = time.process_time()
    go([["Item", "Amount"], *([f"Line {i}", (f'=LEN("_x0041_ {i}")', 9)] for i in range(3000))], hide_details=False)
    assert time.process_time() - start < 30


def test_codes_inside_codes_end():
    text = "A"
    for _ in range(12):
        text = f"_x{'_x0030_' * 2}41_" if text == "A" else text.replace("0030", "0_x0030_30")
    start = time.process_time()
    with pytest.raises(Unsupported, match="codes inside codes"):
        spelled(text)
    assert time.process_time() - start < 5


@pytest.mark.parametrize("text", ["Quill Demo", "jo.bloggs@vexalor.example", "Call 514-555-0199", "2024-13-45 Quill"])
@pytest.mark.parametrize("formula", ["", "<f>B2</f>"])
def test_a_date_that_is_none(go, text, formula):
    def inject(held):
        held[SHEET] = re.sub(rb'<c r="A2" t="s"><v>\d+</v></c>', f'<c r="A2" t="d">{formula}<v>{text}</v></c>'.encode(), held[SHEET])

    assert not re.search("quill|bloggs|0199", go(BASE, inject=inject, **KNOWN).text, re.I)


def test_a_date_with_its_zone(go):
    out = go(BASE, inject=lambda held: held.update({SHEET: re.sub(rb'<c r="A2" t="s"><v>\d+</v></c>', b'<c r="A2" t="d"><v>2024-05-06T10:00:00+05:00</v></c>', held[SHEET])}))
    assert b"2024-05-06" in out.parts[SHEET]


def test_a_name_on_two_lines(go):
    out = go([["Client", "Amount"], ["Zentrol\nGranvex", 5100], ["Mirelto", 6200]])
    assert "Zentrol" not in out.text and "Granvex" not in out.text


@pytest.mark.parametrize("mode", ["scale", "jitter"])
def test_a_chart_gives_away_the_factor(tmp_path, mode):
    """The chart kept its copy of the cells. One real amount beside its scaled cell is the factor, and with it every other amount."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    for row, values in enumerate(BASE):
        sheet.write_row(row, 0, values)
    chart = book.add_chart({"type": "column"})
    chart.add_series({"categories": "=Data!$A$2:$A$4", "values": "=Data!$B$2:$B$4", "data_labels": {"value": True, "custom": [{"value": "=Data!$B$2"}]}})
    chart.set_y_axis({"min": 5100, "max": 7300})
    sheet.insert_chart("D2", chart)
    sheet.insert_textbox("D20", "6200", {"textlink": "=Data!$B$3"})
    book.close()
    held = parts(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=mode, find_names=False, ocr=False).output)
    for name, data in held.items():
        if name.startswith(("xl/charts/", "xl/drawings/", "xl/worksheets/")):
            assert not re.search(rb">(?:5100|6200|7300)(?:\.0)?<|val=\"(?:5100|7300)", data), name
    assert b"Data!$B$2:$B$4" in held["xl/charts/chart1.xml"]


@pytest.mark.parametrize("mode", ["scale", "jitter"])
def test_a_page_header_and_a_typed_insurance_number_stayed(tmp_path, mode):
    """&CZentrix read as one word, so neither the cleaning nor the check saw the name. And a SIN in a cell of numbers was not looked at."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write_row(0, 0, ["SIN", "Amount"])
    sheet.write_row(1, 0, [123456782, 5100])
    sheet.set_header("&CZentrix confidential")
    book.close()
    held = parts(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=mode, known_names=["Zentrix"], find_names=False, ocr=False).output)
    assert not any(b"Zentrix" in data or b"123456782" in data for data in held.values())


R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _add_parts(path, parts_to_add, types, sheet=None):
    """Rewrite an xlsxwriter file with more parts in it, the way Excel writes them."""
    held = parts(path)
    for name, kind in types.items():
        entry = f'<Default Extension="{name}" ContentType="{kind}"/>' if "/" not in name else f'<Override PartName="/{name}" ContentType="{kind}"/>'
        held["[Content_Types].xml"] = held["[Content_Types].xml"].replace(b"</Types>", entry.encode() + b"</Types>")
    held.update(parts_to_add)
    if sheet:
        held["xl/worksheets/sheet1.xml"] = sheet(held["xl/worksheets/sheet1.xml"])
    with zipfile.ZipFile(path, "w") as z:
        for name, data in held.items():
            z.writestr(name, data)


def test_parts_of_unknown_kinds_were_copied(tmp_path):
    """SmartArt, ink, printer settings and the names in a pivot table were written as they were."""
    path = tmp_path / "in.xlsx"
    book = xlsxwriter.Workbook(path)
    sheet = book.add_worksheet("Data")
    sheet.write_row(0, 0, ["Item", "Amount"])
    sheet.set_landscape()
    book.close()
    office = "application/vnd.openxmlformats-officedocument."
    _add_parts(path, {
        "xl/diagrams/data1.xml": b'<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst><dgm:pt modelId="1"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Zentrix Payroll</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>',
        "xl/ink/ink1.xml": b"<inkml:ink xmlns:inkml='http://www.w3.org/2003/InkML'><inkml:annotation>Zentrix</inkml:annotation></inkml:ink>",
        "xl/printerSettings/printerSettings1.bin": b"\\\\ZENTRIX-SRV\\Payroll printer",
        "xl/worksheets/_rels/sheet1.xml.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="{R_NS}/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>'.encode(),
        "xl/pivotTables/pivotTable1.xml": b'<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" dataCaption="Values" grandTotalCaption="Zentrix total"><pivotFields count="1"><pivotField><items count="1"><item n="Zentrix" x="0"/></items></pivotField></pivotFields><pivotTableStyleInfo name="PivotStyleLight16"/></pivotTableDefinition>',
    }, {
        "xl/diagrams/data1.xml": office + "drawingml.diagramData+xml",
        "xl/ink/ink1.xml": "application/inkml+xml",
        "bin": office + "spreadsheetml.printerSettings",
        "xl/pivotTables/pivotTable1.xml": office + "spreadsheetml.pivotTable+xml",
    }, sheet=lambda xml: re.sub(rb"<pageSetup ([^>]*)/>", rb'<pageSetup \1 r:id="rId9"/>', xml))
    result = anonymize(path, tmp_path / "out.xlsx", numbers="scale", known_names=["Zentrix"], find_names=False, ocr=False)
    held = parts(result.output)
    assert not any(b"Zentrix" in data or b"ZENTRIX" in data for data in held.values())
    assert "xl/ink/ink1.xml" not in held and "xl/printerSettings/printerSettings1.bin" not in held
    assert b'name="PivotStyleLight16"' in held["xl/pivotTables/pivotTable1.xml"] and "Handwriting" in result.report.hidden_parts
    # Nothing points to a part that is gone, so that Excel opens the file without repairing it.
    assert b"r:id=" not in held["xl/worksheets/sheet1.xml"] and b"printerSettings" not in held["xl/worksheets/_rels/sheet1.xml.rels"]
    assert b"/xl/ink/" not in held["[Content_Types].xml"]
    openpyxl.load_workbook(result.output)


SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def test_links_to_parts_that_are_gone(tmp_path):
    """Links to other files and slicers go. The workbook and the sheet kept pointing to them, so Excel had to repair the file."""
    path = tmp_path / "in.xlsx"
    book = xlsxwriter.Workbook(path)
    book.add_worksheet("Data").write("A1", 1)
    book.close()
    x14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
    rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'
    held = parts(path)
    workbook = held["xl/workbook.xml"].replace(b"</sheets>", b'</sheets><externalReferences><externalReference r:id="rId90"/></externalReferences>')
    workbook = workbook.replace(b"</workbook>", f'<extLst><ext uri="{{BBE1A952-AA13-448e-AADC-164F8A28A991}}" {x14}><x14:slicerCaches><x14:slicerCache r:id="rId91"/></x14:slicerCaches></ext></extLst></workbook>'.encode())
    workbook_rels = held["xl/_rels/workbook.xml.rels"].replace(b"</Relationships>", f'<Relationship Id="rId90" Type="{R_NS}/externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rId91" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"/></Relationships>'.encode())
    _add_parts(path, {
        "xl/workbook.xml": workbook,
        "xl/_rels/workbook.xml.rels": workbook_rels,
        "xl/externalLinks/externalLink1.xml": b"<externalLink/>",
        "xl/slicerCaches/slicerCache1.xml": b"<slicerCacheDefinition/>",
        "xl/slicers/slicer1.xml": b"<slicers/>",
        "xl/worksheets/_rels/sheet1.xml.rels": rels.format('<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="../slicers/slicer1.xml"/>').encode(),
    }, {
        "xl/externalLinks/externalLink1.xml": SHEET_TYPE + "externalLink+xml",
        "xl/slicerCaches/slicerCache1.xml": "application/vnd.ms-excel.slicerCache+xml",
        "xl/slicers/slicer1.xml": "application/vnd.ms-excel.slicer+xml",
    }, sheet=lambda xml: xml.replace(b"</worksheet>", f'<extLst><ext uri="{{A8765BA9-456A-4dab-B4F3-ACF838C121DE}}" {x14}><x14:slicerList><x14:slicer r:id="rId1"/></x14:slicerList></ext></extLst></worksheet>'.encode()))
    out = anonymize(path, tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False).output
    held = parts(out)
    for part, rels_part in (("xl/workbook.xml", "xl/_rels/workbook.xml.rels"), ("xl/worksheets/sheet1.xml", "xl/worksheets/_rels/sheet1.xml.rels")):
        ids = {rel.get("Id") for rel in ET.fromstring(held[rels_part])}
        root = ET.fromstring(held[part])
        # Every relationship that a part names must be in its list (Open Packaging Conventions), and these lists may not be empty.
        assert all(value in ids for element in root.iter() for key, value in element.attrib.items() if key.startswith(f"{{{R_NS}}}")), part
        assert all(len(element) for element in root.iter() if element.tag.rsplit("}", 1)[-1] in {"externalReferences", "slicerCaches", "slicerList", "ext", "extLst"}), part
    openpyxl.load_workbook(out)


@pytest.mark.parametrize("mode", ["scale", "jitter"])
@pytest.mark.parametrize("source", ['ref="A1:E5" sheet="Data"', 'name="Sales"'])
def test_a_pivot_table_gives_the_factor_away(tmp_path, mode, source):
    """The cache kept numbers of the cells, real or moved otherwise than the cells, and the sums on the sheet moved by their heading
    ("Sum of Widgets") over cells that stayed. One real number beside a moved one is the factor."""
    clients = ["Zentrix", "Marlow", "Zentrix", "Marlow"]
    table = [["Client", "Year", "Price", "Widgets", "Total"], *([c, 2023 + i % 2, 51.5 + 11 * i, 4321 + 1111 * i, (f"=C{i + 2}*2", (51.5 + 11 * i) * 2)] for i, c in enumerate(clients))]
    more = (lambda book, data, front: data.add_table("A1:E5", {"name": "Sales", "columns": [{"header": h} for h in table[0]]})) if "name" in source else None
    pivot = Pivot(["Client"], [("Widgets", "sum"), ("Total", "sum")], pages={"Year": 2024}, source=source)
    path = make(tmp_path / "in.xlsx", table, pivot, more=more)
    result = anonymize(path, tmp_path / "out.xlsx", numbers=mode, known_names=["Zentrix", "Marlow"], find_names=False, ocr=False)
    held = parts(result.output)

    rows = table[1:]
    real = {v for row in rows for v in (row[1], row[2], row[3], row[4][1])}
    for pick in (lambda row: True, lambda row: row[1] == 2024):  # the sums, with and without the filter
        for client in (*clients, None):
            chosen = [row for row in rows if pick(row) and client in (None, row[0])]
            real |= {sum(row[3] for row in chosen), sum(row[4][1] for row in chosen)}
    factor = openpyxl.load_workbook(result.output)["Data"]["C2"].value / 51.5
    given_away = {round(v, 4) for v in real} | ({round(v * factor, 4) for v in real} if mode == "scale" else set())
    pivots = {name: data for name, data in held.items() if "pivot" in name.lower()}
    assert not any("Records" in name for name in pivots)
    for name, data in pivots.items():
        numbers = {round(float(n), 4) for n in re.findall(rb'="(-?\d+(?:\.\d+)?)"', data) if float(n) >= 15}
        assert not numbers & given_away, name
        assert not re.search(rb"<(?:n|d)\b|minValue|maxValue|minDate|maxDate", data), name
    shown = [cell.value for row in openpyxl.load_workbook(result.output)["Report"].iter_rows() for cell in row if cell.value is not None]
    assert shown and all(isinstance(value, str) for value in shown)  # labels stay, every number goes, totals and the filtered year too
    assert not any(name in value for value in shown for name in clients)

    cache = ET.fromstring(held["xl/pivotCache/pivotCacheDefinition1.xml"])
    assert (cache.get("saveData"), cache.get("refreshOnLoad")) == ("0", "1")  # Excel fills it in again from the cells
    items = [[item.tag.rsplit("}", 1)[-1] for item in field.find(f"{{{MAIN}}}sharedItems")] for field in cache.iter(f"{{{MAIN}}}cacheField")]
    assert all(kinds.count("m") <= 1 for kinds in items)
    table_part = ET.fromstring(held["xl/pivotTables/pivotTable1.xml"])
    for number, field in enumerate(table_part.iter(f"{{{MAIN}}}pivotField")):
        for item in field.iter(f"{{{MAIN}}}item"):
            assert item.get("x") is None or int(item.get("x")) < len(items[number]), (number, item.attrib)
    [line] = [line for line in result.report.to_review if line.startswith("Pivot tables keep their layout")]
    assert "Sheet2!A4" in line and "Widgets" not in line and "Zentrix" not in line

    if shutil.which("soffice") and mode == "scale":
        again = tmp_path / "again"
        subprocess.run(["soffice", f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(again), str(result.output)], check=True, capture_output=True, timeout=600)
        assert openpyxl.load_workbook(again / result.output.name)["Report"]


GROUPED_TABLE = [["Client", "Year", "Sales"], *([c, 2023 + i % 2, 1000 + 137 * i] for i, c in enumerate(["Zentrix", "Marlow", "Odile", "Quill"]))]


@pytest.mark.parametrize("mode", ["scale", "jitter"])
def test_groups_that_somebody_made(tmp_path, mode):
    """A name of a group with a digit of the data in it stayed, and another took the name of a group that was there; Excel names its own "Group2".
    The list of which item is in which group was left as it was, and over numbers that went it was left with nothing in it:
    that pivot table goes now, and the other one stays whole."""
    clients = {"Zentrix": "Friends of Odile", "Marlow": "Group2", "Odile": "Region 9", "Quill": "Friends of Odile"}
    years = {2023: "Up to 2023", 2024: "Group2"}
    made = {
        "Client2": Made("Client", ["Friends of Odile", "Region 9", "Group2"], clients.get, '<discretePr count="4"><x v="0"/><x v="2"/><x v="1"/><x v="0"/></discretePr>'),
    }
    by_year = {"Year2": Made("Year", ["Up to 2023", "Group2"], years.get, '<discretePr count="2"><x v="0"/><x v="1"/></discretePr>')}  # over numbers, which go
    path = make(tmp_path / "in.xlsx", GROUPED_TABLE, Pivot(["Client2"], [("Sales", "sum")], made=made), Pivot(["Year2"], [("Sales", "sum")], made=by_year, at=(3, 12)))
    result = anonymize(path, tmp_path / "out.xlsx", numbers=mode, known_names=["person: Odile"], find_names=False, ocr=False)
    held = parts(result.output)
    cache, table = ET.fromstring(held["xl/pivotCache/pivotCacheDefinition1.xml"]), ET.fromstring(held["xl/pivotTables/pivotTable1.xml"])
    fields = list(cache.iter(f"{{{MAIN}}}cacheField"))
    for number, field in enumerate(fields):
        groups, shared = field.find(f".//{{{MAIN}}}groupItems"), field.find(f"{{{MAIN}}}sharedItems")
        listed = len(groups) if groups is not None else len(shared) if shared is not None else 0
        chosen = field.find(f".//{{{MAIN}}}discretePr")
        group = field.find(f"{{{MAIN}}}fieldGroup")
        for key in ("par", "base"):  # a group points to a field that is there, and a parent to one that has groups
            if group is not None and group.get(key) is not None:
                assert int(group.get(key)) < len(fields)
        if group is not None and group.get("par") is not None:
            assert fields[int(group.get("par"))].find(f".//{{{MAIN}}}groupItems") is not None
        if chosen is not None:  # one group for each item that the base field still has, and only groups that are there
            base = fields[int(field.find(f"{{{MAIN}}}fieldGroup").get("base"))].find(f"{{{MAIN}}}sharedItems")
            assert int(chosen.get("count")) == len(chosen) == len(base) > 0  # the schema wants at least one
            assert all(int(x.get("v")) < listed for x in chosen)
        for item in list(table.iter(f"{{{MAIN}}}pivotField"))[number].iter(f"{{{MAIN}}}item"):
            assert item.get("x") is None or int(item.get("x")) < listed
        if groups is not None:
            assert not any("Odile" in group.get("v") or "2023" in group.get("v") or "Region" in group.get("v") for group in groups)
            assert len({group.get("v").casefold() for group in groups}) == len(groups)  # Excel wants each name once
    assert len(field.find(f"{{{MAIN}}}fieldGroup")) == 2  # the groups of clients stay
    # The table grouped by years is gone with its cache: no part, link, type or entry of the workbook points to them.
    assert not [name for name in held if name.endswith(("pivotTable2.xml", "pivotCacheDefinition2.xml", "pivotTable2.xml.rels", "pivotCacheDefinition2.xml.rels"))]
    assert not any(b"pivotTable2" in data or b"pivotCacheDefinition2" in data for name, data in held.items() if name.endswith((".rels", "].xml")))
    ids = {rel.get("Id") for rel in ET.fromstring(held["xl/_rels/workbook.xml.rels"])}
    caches = list(ET.fromstring(held["xl/workbook.xml"]).iter(f"{{{MAIN}}}pivotCache"))
    assert len(caches) == 1 and caches[0].get(f"{{{OFFICE}}}id") in ids
    report_cells = ET.fromstring(held["xl/worksheets/sheet2.xml"]).iter(f"{{{MAIN}}}c")  # openpyxl cannot read the groups of the other table
    numbers = [cell.get("r") for cell in report_cells if cell.get("t") in (None, "n") and cell.find(f"{{{MAIN}}}v") is not None]
    assert numbers == []  # the numbers of both tables stay out
    [line] = [line for line in result.report.to_review if line.startswith("These pivot tables are ordinary cells now")]
    assert "Sheet2!M4" in line and "Year" not in line
    assert "Odile" not in cache.get("refreshedBy", "")
    if mode == "scale" and shutil.which("soffice"):
        again = tmp_path / "again"
        subprocess.run(["soffice", f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(again), str(result.output)], check=True, capture_output=True, timeout=600)
        assert openpyxl.load_workbook(again / result.output.name)["Report"]


def _wrapped(held):
    """Two filters, each in a group of its own beside the other, with a column between."""
    name = "xl/pivotTables/pivotTable1.xml"
    held[name] = held[name].replace(b'rowPageCount="1" colPageCount="1"', b'rowPageCount="1" colPageCount="2"').replace(b"<pivotTableDefinition ", b'<pivotTableDefinition pageWrap="1" ')


@pytest.mark.parametrize("case", ["beside the filters", "beside a table of one column", "filters in two groups"])
def test_numbers_beside_a_pivot_table(tmp_path, case):
    """The table and its filters were taken as one rectangle: numbers of the sheet beside them went, and a filter in a second group stayed."""
    if case == "beside the filters":
        pivot = Pivot(["Client"], [("Sales", "sum"), ("Sales", "max", "Most")], pages={"Year": 2024}, at=(4, 0))  # a table of three columns, A5:C8
        beside, gone, kept = {"C3": 777, "C4": 888}, ["B3", "B7", "C7"], {"C3": 777, "C4": 888}
    elif case == "beside a table of one column":
        pivot, beside, gone, kept = Pivot(["Client"], [], pages={"Year": 2024}, at=(4, 0)), {"B6": 777, "B7": 888}, ["B3"], {"B6": 777, "B7": 888}
    else:
        pivot, beside, gone, kept = Pivot(["Client"], [("Sales", "sum")], pages={"Year": 2024}, at=(4, 0)), {"D3": "Region", "E3": 2023, "G3": 555}, ["B3", "E3"], {"G3": 555}
    path = make(tmp_path / "in.xlsx", GROUPED_TABLE, pivot, beside=beside, change=_wrapped if case == "filters in two groups" else None)
    result = anonymize(path, tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    sheet = openpyxl.load_workbook(result.output)["Report"]
    assert [sheet[place].value for place in gone] == [None] * len(gone)
    assert {place: sheet[place].value for place in kept} == kept  # the sheet's own numbers are no part of the table


def _day(number):
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=number)


MONTH_NAMES = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
BINS = ["<1000", "1000-1499", "1500-1999", ">2000"]
RANGES = {
    "years": ("Day", ["<1/9/2024", "2024", "2025", ">3/1/2025"], lambda n: str(_day(n).year), '<rangePr groupBy="years" startDate="2024-01-09T00:00:00" endDate="2025-03-01T00:00:00"/>'),
    "months": ("Day", ["<1/9/2024", *MONTH_NAMES, ">3/1/2025"], lambda n: MONTH_NAMES[_day(n).month - 1], '<rangePr groupBy="months" startDate="2024-01-09T00:00:00" endDate="2025-03-01T00:00:00"/>'),
    "bins": ("Sales", BINS, lambda n: BINS[min(3, max(0, (n - 500) // 500))], '<rangePr startNum="1000" endNum="1999" groupInterval="500"/>'),
}


@pytest.mark.parametrize("mode", ["scale", "jitter"])
@pytest.mark.parametrize("grouped", list(RANGES))
def test_a_pivot_table_grouped_by_ranges(tmp_path, mode, grouped):
    """Groups by years, months or ranges of numbers are named after numbers of the cells, and their limits are numbers too.
    The cache kept them, emptied: such a pivot table goes now with its cache, and the other one stays whole."""
    base, captions, of, inside = RANGES[grouped]
    table = [["Day", "Client", "Sales"], *([45300 + 23 * i, ["Zentrix", "Marlow"][i % 2], 1000 + 137 * i] for i in range(8))]
    group = "Bins" if grouped == "bins" else "Group"
    pivots = (Pivot([group], [("Sales", "sum")], made={group: Made(base, captions, of, inside)}), Pivot(["Client"], [("Sales", "sum")], at=(3, 12)))
    result = anonymize(make(tmp_path / "in.xlsx", table, *pivots, looks={0: "yyyy-mm-dd"}), tmp_path / "out.xlsx", numbers=mode, known_names=["Zentrix", "Marlow"], find_names=False, ocr=False)
    held = parts(result.output)

    assert not [name for name in held if re.search(r"pivot(?:Table|CacheDefinition|CacheRecords)1\.xml", name)]
    assert not any(re.search(rb"pivot(?:Table|CacheDefinition)1\.xml", data) for name, data in held.items() if name.endswith((".rels", "].xml")))
    ids = {rel.get("Id") for rel in ET.fromstring(held["xl/_rels/workbook.xml.rels"])}
    caches = list(ET.fromstring(held["xl/workbook.xml"]).iter(f"{{{MAIN}}}pivotCache"))
    assert len(caches) == 1 and caches[0].get(f"{{{OFFICE}}}id") in ids
    assert {"xl/pivotTables/pivotTable2.xml", "xl/pivotCache/pivotCacheDefinition2.xml"} <= set(held)  # the table without groups stays

    for name, data in held.items():  # neither the limits nor the names of the groups are anywhere
        assert not re.search(rb"startDate|endDate|startNum|endNum", data), name
        text = html.unescape(data.decode("utf-8", "replace"))
        assert not [c for c in captions if re.search(r"\d", c) and re.search(rf'[>"]{re.escape(c)}[<"]', text)], name
    cells = ET.fromstring(held["xl/worksheets/sheet2.xml"]).iter(f"{{{MAIN}}}c")
    assert not [cell.get("r") for cell in cells if cell.get("t") in (None, "n") and cell.find(f"{{{MAIN}}}v") is not None]
    if grouped == "months":
        assert "Jan" in openpyxl.load_workbook(result.output)["Report"]["A5"].value  # a name without a number stays
    [line] = [line for line in result.report.to_review if line.startswith("These pivot tables are ordinary cells now")]
    assert "Sheet2!A4" in line and "Sheet2!M4" not in line and "build them again" in line


def _as_inline(*places):
    """The same texts written in their cells instead of in the shared list."""
    def change(held):
        strings = [html.unescape(m) for m in re.findall(r"<si><t[^>]*>([^<]*)</t></si>", held["xl/sharedStrings.xml"].decode())]
        for place in places:
            held["xl/worksheets/sheet2.xml"] = re.sub(
                rf'<c r="({place})"([^>]*?) t="s"([^>]*)><v>(\d+)</v></c>'.encode(),
                lambda m: f'<c r="{m[1].decode()}"{m[2].decode()} t="inlineStr"{m[3].decode()}><is><t>{strings[int(m[4])]}</t></is></c>'.encode(),
                held["xl/worksheets/sheet2.xml"],
            )
    return change


@pytest.mark.parametrize("written", ["shared", "inline"])
def test_names_of_groups_of_a_pivot_table_that_went(tmp_path, written):
    """The names of the groups of a pivot table that went, and the totals named after them, go from its cells and nowhere else.
    A text with a digit stays in the table when it names no group, and a shared text stays wherever a cell outside the table uses it."""
    caps = ["<1/9/2024", "2024", "2025", ">3/1/2025"]
    table = [["Day", "Shop 2", "Sales"], *([45300 + 40 * i, ["Store 12", "Store 7"][i % 2], 1000 + 137 * i] for i in range(10))]
    years = Made("Day", caps, lambda n: str(_day(n).year), '<rangePr groupBy="years" startDate="2024-01-09T00:00:00" endDate="2025-03-01T00:00:00"/>')
    pivots = (Pivot(["Years", "Shop 2"], [("Sales", "sum")], made={"Years": years}, layout="outline"), Pivot(["Shop 2"], [("Sales", "sum")], at=(3, 12)))
    beside = {"A30": "2024", "H2": "Store 12", "A9": "2024 Total"}  # A9 is in the table, as Excel writes the total of a group
    change = _as_inline("A5", "A8", "A9", "A30") if written == "inline" else None
    path = make(tmp_path / "in.xlsx", table, *pivots, looks={0: "yyyy-mm-dd"}, beside=beside, change=change)
    out = anonymize(path, tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False).output
    book = openpyxl.load_workbook(out)
    report, data = book["Report"], book["Data"]
    assert [report[place].value for place in ("A5", "A8", "A9")] == [None, None, None]  # "2024", "2025", "2024 Total" went
    assert (report["A30"].value, report["H2"].value, report["B4"].value) == ("2024", "Store 12", "Shop 2")  # outside, and a heading
    assert (report["B6"].value, report["M5"].value, data["B2"].value, data["B1"].value) == ("Store 12", "Store 12", "Store 12", "Shop 2")
    held = parts(out)
    texts = [html.unescape(m) for m in re.findall(r"<t[^>]*>([^<]*)</t>", held["xl/sharedStrings.xml"].decode())]
    assert "2025" not in texts and "2024 Total" not in texts  # nothing outside used them


def test_a_year_in_a_heading_kept_the_real_amounts(tmp_path):
    """"Year" in "Prior Year Revenue" said that the column held years, so its amounts stayed real beside scaled ones and gave the factor away."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    money = book.add_format({"num_format": "#,##0.00"})
    sheet.write_row(0, 0, ["Year", "Prior Year Revenue", "Amount", "Units", "Period 1"])
    rows = [(2023, 1234567.89, 5100.5, 12, 4), (2024, 2345678, 6200.25, 15, 7)]
    for row, (year, prior, amount, units, period) in enumerate(rows, 1):
        sheet.write(row, 0, year)
        sheet.write(row, 1, prior, money)
        sheet.write(row, 2, amount, money)
        sheet.write(row, 3, units, money)  # a count, though written like an amount
        sheet.write(row, 4, period)
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    cells = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output)["Data"].iter_rows(min_row=2)]
    factor = cells[0][2] / 5100.5
    assert factor != pytest.approx(1)
    assert [row[1] for row in cells] == pytest.approx([1234567.89 * factor, 2345678 * factor], rel=1e-6)  # one factor, like the amounts
    assert [row[0] for row in cells] == [2023, 2024] and [row[3] for row in cells] == [12, 15] and [row[4] for row in cells] == [4, 7]
    [line] = [line for line in result.report.to_review if line.startswith("Numbers that are still the real ones")]
    assert "Sheet1!D (2)" in line and "Sheet1!E (2)" in line and "Sheet1!A" not in line  # nothing that looks like an amount stays unsaid


@pytest.mark.parametrize("heads,values,goes", [
    ([["Month"], ["Revenue"]], [5100.5, 6200], "moves"),
    ([["Fiscal Year"], [2024], ["Revenue"]], [5100.5, 6200], "moves"),
    ([["Month"], [45292], ["Revenue"]], [5100.5, 6200], "moves"),
    ([["Period"], ["Jan"], ["Cost"]], [5100.5, 6200], "moves"),
    ([["Month"], ["Year"], ["Cost"]], [5100.5, 6200], "moves"),
    ([["Fiscal Year"], ["Employee ID"]], [48213377, 48213378], "hidden"),
    ([["Revenue"], ["Year"]], [5100.5, 6200], "moves"),
    ([["Employee ID"], ["Period"]], [48213377, 48213378], "hidden"),
    ([["Month"], ["Jan"]], [5100, 6200], "listed"),
    ([["Month"]], [5100.5, 6200.5], "listed"),
    ([["Period"]], [51000, 62000], "listed"),
    ([["Fiscal Year"], ["Year"]], [2023, 2024], "stays"),
    ([["Year"]], [2023, "Total revenue"], "stays"),
    ([["Year"]], [2023, 2024, "Revenue", 2025], "stays"),
])
def test_a_heading_in_two_rows_kept_the_real_amounts(tmp_path, heads, values, goes):
    """"Month" above "Revenue" settled the column, so its amounts stayed real beside scaled ones, and no line of the report said so."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    for row, (head,) in enumerate(heads):
        sheet.write_row(row, 0, ["Note" if isinstance(head, str) else 2023, head, "Amount" if row == len(heads) - 1 else "Group"])
    for row, value in enumerate(values, len(heads)):
        sheet.write_row(row, 0, ["x", value, 8000.25])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows(min_row=len(heads) + 1)]
    factor = rows[0][2] / 8000.25
    assert factor != pytest.approx(1)
    before, after = ([v for v in column if not isinstance(v, str)] for column in (values, [row[1] for row in rows]))
    if goes == "moves":
        assert after == pytest.approx([value * factor for value in before], rel=1e-6)
    elif goes == "hidden":
        assert not set(before) & set(after) and after != pytest.approx([value * factor for value in before], rel=1e-6)
    else:
        assert after == before
    assert any("Sheet1!B" in line for line in result.report.to_review) is (goes == "listed")


def test_years_in_a_row_under_a_heading_kept_the_real_amounts(tmp_path):
    """2023, 2024 and 2025 under "Fiscal Year" kept the amounts of the first year real beside the scaled ones of the others."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.merge_range(0, 1, 0, 3, "Fiscal Year")
    sheet.write_row(0, 4, ["Year", "Region", "Year", "Amount"])
    sheet.write_row(1, 1, [2023, 2024, 2025])
    amounts = [[5100.5, 6200.25, 7300.75], [4100.5, 5200.25, 6300.75], [3100.5, 4200.25, 5300.75]]
    for row, (values, year, region) in enumerate(zip(amounts, [2021, 2022, 2023], ["North", "South", "West"]), 2):
        sheet.write_row(row, 1, [*values, year, region, year, 9000.5 + row])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows(min_row=3)]
    factor = rows[0][1] / 5100.5
    assert factor != pytest.approx(1)
    assert [row[1:4] for row in rows] == [pytest.approx([value * factor for value in values], rel=1e-6) for values in amounts]
    assert [row[4] for row in rows] == [row[6] for row in rows] == [2021, 2022, 2023]
    assert [row[7] for row in rows] == pytest.approx([(9002.5 + row) * factor for row in range(3)], rel=1e-6)
    assert not any("Sheet1!E" in line or "Sheet1!G" in line for line in result.report.to_review)


@pytest.mark.parametrize("heads", [["Date", "Year", "Customer"], ["Posting Date", "Fiscal Year", "Name"], ["Order Date", "Year", "Shipped"]])
def test_two_columns_of_years_were_taken_for_a_row_of_headings(tmp_path, heads):
    """A date and a year in each row of a table looked like a heading row, so the years were listed as real amounts."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    day = book.add_format({"num_format": "yyyy-mm-dd"})
    sheet.write_row(0, 0, heads)
    for row, name in enumerate(["Acme", "Beta", "Cora"], 1):
        sheet.write_number(row, 0, 45291 + row, day)
        sheet.write_number(row, 1, 2021 + row)
        if heads[2] == "Shipped":
            sheet.write_number(row, 2, 45299 + row, day)
        else:
            sheet.write_string(row, 2, name)
    sheet.write_row(4, 1, ["Total revenue", "All"])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows(min_row=2, max_row=4)]
    assert [row[1] for row in rows] == [2022, 2023, 2024]
    assert [row[0].date() for row in rows] == [datetime.date(2024, 1, d) for d in (1, 2, 3)]
    assert not any("Sheet1!A" in line or "Sheet1!B" in line for line in result.report.to_review)


@pytest.mark.parametrize("first,beside", [("Year", 2023), ("Customer", "x")])
def test_one_year_between_two_headings_kept_the_real_amounts(tmp_path, first, beside):
    """"Fiscal Year" over 2024 over "Revenue": the lower heading decides, also when 2024 is not the only number of its row."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write_row(0, 0, [first, "Fiscal Year", "Region", "Amount"])
    sheet.write_row(1, 0, [beside, 2024, "Group"])
    sheet.write_row(2, 0, ["Name", "Revenue", "Area"])
    for row, (name, value) in enumerate([("Acme", 5100), ("Beta", 6200)], 3):
        sheet.write_row(row, 0, [name, value, "North", 8000.25])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows(min_row=4)]
    factor = rows[0][3] / 8000.25
    assert factor != pytest.approx(1)
    assert [row[1] for row in rows] == pytest.approx([5100 * factor, 6200 * factor], rel=1e-6)


def test_a_text_below_one_row_of_years_made_them_amounts(tmp_path):
    """"Year | Customer" over "2023 | Acme" over "FY2024 | Beta": the text under the first year took the column for one of amounts."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    for row, values in enumerate([["Year", "Customer"], [2023, "Acme"], ["FY2024", "Beta"], [2024, "Cora"], [2025, "Dune"]]):
        sheet.write_row(row, 0, values)
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False)
    column = [row[0].value for row in openpyxl.load_workbook(result.output).active.iter_rows(min_row=2)]
    assert [value for value in column if not isinstance(value, str)] == [2023, 2024, 2025]
    assert not any("Sheet1!A" in line for line in result.report.to_review)


@pytest.mark.parametrize("numbers", ["scale", "jitter"])
def test_a_language_tag_made_dates_amounts(tmp_path, numbers):
    """[$-409]m/d/yyyy has a $ in its tag, so the dates were scaled like amounts and gave the factor away."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    codes = ["[$-409]m/d/yyyy", "[$-F800]dddd, mmmm dd, yyyy", "[h]:mm", '#,##0.00" (100%)"', "#,##0.00"]
    formats = [book.add_format({"num_format": code}) for code in codes]
    sheet.write_row(0, 0, ["Posted", "Due", "Time spent", "Revenue", "Amount"])
    for row in range(1, 4):
        for col, (value, fmt) in enumerate(zip([45291 + row, 45320 + row, 1.25 * row, 5100.5 * row, 8000.25 * row], formats)):
            sheet.write_number(row, col, value, fmt)
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=numbers, find_names=False, ocr=False)
    before, after = ([[cell.value for cell in row] for row in openpyxl.load_workbook(path).active.iter_rows(min_row=2)] for path in (tmp_path / "in.xlsx", result.output))
    assert [row[:3] for row in after] == [row[:3] for row in before]
    assert all(new[3] != old[3] and new[4] != old[4] for new, old in zip(after, before))
    if numbers == "scale":
        factor = after[0][4] / before[0][4]
        assert [row[3] for row in after] == pytest.approx([row[3] * factor for row in before], rel=1e-6)


@pytest.mark.parametrize("numbers", ["scale", "jitter"])
@pytest.mark.parametrize("heads", [["Company", "Amount"], ["Client", "Revenue"], ["Client", "Region"]])
def test_a_row_of_headings_was_taken_for_the_title_of_a_client(tmp_path, numbers, heads):
    """"Company | Amount" read like "Company: Acme", so "Amount" became a company and the companies under "Company" stayed."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write_row(0, 0, ["Client:", "Harbourline"])
    sheet.write_row(2, 0, heads)
    sheet.write_row(3, 0, ["Acme Holdings", 1234.56 if heads[1] != "Region" else "North"])
    sheet.write_row(4, 0, ["Brightwater Partners", 987.65 if heads[1] != "Region" else "South"])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=numbers, find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows()]
    assert rows[2] == heads
    assert rows[0][0] == "Client:" and rows[0][1].startswith("COMPANY_")
    assert not {"Acme Holdings", "Brightwater Partners", "Harbourline"} & {value for row in rows for value in row}
    assert all(row[0].startswith("COMPANY_") and not str(row[1]).startswith("COMPANY_") for row in rows[3:5])


@pytest.mark.parametrize("numbers", ["scale", "jitter"])
def test_a_title_of_a_client_headed_the_column_below_it(tmp_path, numbers):
    """"Client | Harbourline Group" headed column A, so the heading "Item" and the label "Widgets" of the table below became companies."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write_row(0, 0, ["Client", "Harbourline Group"])
    sheet.write_row(2, 0, ["Item", "Amount"])
    sheet.write_row(3, 0, ["Widgets", 1234.56])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=numbers, find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows()]
    assert rows[0][0] == "Client" and rows[0][1].startswith("COMPANY_")
    assert rows[2] == ["Item", "Amount"]
    assert rows[3][0] == "Widgets"


@pytest.mark.parametrize("numbers", ["scale", "jitter"])
@pytest.mark.parametrize("title", [["Client", "Region"], ["Client", "General Services"]])
def test_a_client_heading_named_the_table_below_it(tmp_path, numbers, title):
    """"Client" headed column A to the end of the sheet, so "Item" and "Widgets" of the table after an empty row became companies."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write_row(0, 0, title)
    if title[1] == "Region":
        sheet.write_row(1, 0, ["Acme Holdings", "North"])
        sheet.write_row(2, 0, ["Brightwater Partners", "South"])
    sheet.write_row(4, 0, ["Item", "Amount"])
    sheet.write_row(5, 0, ["Widgets", 1234.56])
    book.close()
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=numbers, find_names=False, ocr=False)
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows()]
    assert rows[0][0] == "Client"
    assert rows[4] == ["Item", "Amount"]
    assert rows[5][0] == "Widgets"
    if title[1] == "Region":
        assert all(row[0].startswith("COMPANY_") for row in rows[1:3])


def _inline_texts(path):
    """The same workbook with its texts written in their cells instead of in the shared list."""
    with zipfile.ZipFile(path) as zf:
        held = {name: zf.read(name) for name in zf.namelist()}
    strings = [html.unescape(m) for m in re.findall(r"<si><t[^>]*>([^<]*)</t></si>", held["xl/sharedStrings.xml"].decode())]
    held["xl/worksheets/sheet1.xml"] = re.sub(
        rb'<c r="([A-Z]+\d+)"([^>]*?) t="s"([^>]*)><v>(\d+)</v></c>',
        lambda m: f'<c r="{m[1].decode()}"{m[2].decode()} t="inlineStr"{m[3].decode()}><is><t>{html.escape(strings[int(m[4])])}</t></is></c>'.encode(),
        held["xl/worksheets/sheet1.xml"],
    )
    held["xl/sharedStrings.xml"] = re.sub(rb"<si>.*?</si>", b"<si><t></t></si>", held["xl/sharedStrings.xml"])
    with zipfile.ZipFile(path, "w") as zf:
        for name, data in held.items():
            zf.writestr(name, data)


LISTS_WITH_A_GAP = {
    "gap": ([["Client", "Region"], ["Acme Holdings", "North"], [], ["Brightwater Partners", "South"], ["Zentrix Dynamics", "East"]], []),
    "gaps": ([["Client", "Region"], ["Acme Holdings", "North"], [], [], [], ["Brightwater Partners", "South"], ["Zentrix Dynamics", "East"]], []),
    "amounts": ([["Client", "Amount"], ["Acme Holdings", 1234.56], [], ["Brightwater Partners", 987.65], ["Zentrix Dynamics", 500.25]], []),
    "tbd": ([["Client", "Amount"], ["Acme Holdings", 1234.56], [], ["Brightwater Partners", "TBD"], ["Zentrix Dynamics", 500.25]], []),
    "again": ([["Client", "Amount"], ["Acme Holdings", 1234.56], [], ["Client", "Amount"], ["Brightwater Partners", 987.65], ["Zentrix Dynamics", 500.25]], [3]),
    # A table beside the list, which ended it too
    "beside": ([["Client", "Region", None, None, None, None], ["Acme Holdings", "North", None, None, None, None], [], ["Brightwater Partners", "South", None, None, "Region", "Revenue"], ["Zentrix Dynamics", "East", None, None, None, 1200]], []),
    "beside alone": ([["Client", "Region", None, None, None, None], ["Acme Holdings", "North", None, None, None, None], [], [None, None, None, None, "Region", "Revenue"], ["Brightwater Partners", "South", None, None, "West", 1200], ["Zentrix Dynamics", "East", None, None, None, None]], [3]),
}


@pytest.mark.parametrize("numbers", ["scale", "jitter"])
@pytest.mark.parametrize("written", ["shared", "inline"])
@pytest.mark.parametrize("chunk", [None, 64])
@pytest.mark.parametrize("layout", list(LISTS_WITH_A_GAP))
def test_an_empty_row_ended_a_list_of_clients(tmp_path, monkeypatch, numbers, written, chunk, layout):
    """An empty row ended the list under "Client", so the clients after it stayed. Only a table that starts there ends it,
    also when the rows around the gap are read in two pieces, and a heading "Client" of its own stays readable."""
    if chunk:
        monkeypatch.setattr("anonymizit.engines.sheet_stream._STREAM_CHUNK_SIZE", chunk)
    rows, heads = LISTS_WITH_A_GAP[layout]
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    for number, row in enumerate(rows):
        sheet.write_row(number, 0, row)
    book.close()
    if written == "inline":
        _inline_texts(tmp_path / "in.xlsx")
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=numbers, find_names=False, ocr=False)
    out = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows()]
    assert not {"Acme Holdings", "Brightwater Partners", "Zentrix Dynamics"} & {value for row in out for value in row}
    for number, row in enumerate(rows):
        if number == 0 or number in heads:
            assert out[number] == row
        elif row:
            assert out[number][0].startswith("COMPANY_")
            assert row[1] == "TBD" or isinstance(row[1], float) or out[number][1] == row[1]


@pytest.mark.parametrize("written", ["shared", "inline"])
@pytest.mark.parametrize("chunk", [None, 64])
@pytest.mark.parametrize("numbers", ["scale", "jitter"])
def test_a_table_after_a_list_of_clients_lists_no_clients(tmp_path, monkeypatch, written, chunk, numbers):
    """A table that starts after an empty row ends the list of clients above it, in its texts written in the cells too."""
    if chunk:
        monkeypatch.setattr("anonymizit.engines.sheet_stream._STREAM_CHUNK_SIZE", chunk)
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    for number, row in enumerate([["Client", "Region"], ["Acme Holdings", "North"], [], ["Item", "Amount"], ["Widgets", 1234.56]]):
        sheet.write_row(number, 0, row)
    book.close()
    if written == "inline":
        _inline_texts(tmp_path / "in.xlsx")
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=numbers, find_names=False, ocr=False)
    out = [[cell.value for cell in row] for row in openpyxl.load_workbook(result.output).active.iter_rows()]
    assert out[1][0].startswith("COMPANY_")
    assert out[3] == ["Item", "Amount"] and out[4][0] == "Widgets"


@pytest.mark.parametrize("hide_details", [True, False])
@pytest.mark.parametrize("layout", [*LISTS_WITH_A_GAP, "alone", "ordinary", "formula"])
def test_shift_ended_a_list_of_clients_at_an_empty_row(go, layout, hide_details):
    """--numbers shift did too, and without the models the names after the gap stayed. Nothing in the report said so."""
    rows, heads = {
        "alone": ([["Client", "Amount"], ["Acme Holdings", 1200], [], ["Brightwater Partners"], ["Zentrix Dynamics", 900]], []),
        "ordinary": ([["Client", "Amount"], ["Acme Holdings", 1200], [], ["Target"], ["Brightwater Partners", 800], ["Zentrix Dynamics", 900]], []),
        "formula": ([["Client", "Amount"], ["Acme Holdings", 1200], [], ["Brightwater Partners", ("=B2*2", 2400)], ["Zentrix Dynamics", 900]], []),
        **LISTS_WITH_A_GAP,
    }[layout]
    out = go(rows, hide_details=hide_details)
    assert not re.search("Acme|Holdings|Brightwater|Zentrix", out.text)
    grid = out.grid()
    for number, row in enumerate(rows):
        if number == 0 or number in heads:
            assert grid[number] == row
        elif row:
            assert grid[number][0].startswith("COMPANY_")


@pytest.mark.parametrize("table", [
    [["Item", "Amount"], ["Widgets", 900]],
    [["Item", "Amount"], ["Widgets", ("=B2*2", 2400)]],
    [["Costs", 2024, 2025], ["Rent", 900, 950]],
])
@pytest.mark.parametrize("second", [["Amount", 1200], ["Region", "North"]])
def test_a_table_after_a_list_of_clients_stays_readable_in_shift(go, table, second):
    """With "Client | Region" above, "Amount" stood in a column of places, and "Item", "Amount" and "Widgets" became clients and places."""
    grid = go([["Client", second[0]], ["Acme Holdings", second[1]], [], *table]).grid()
    assert grid[1][0].startswith("COMPANY_")
    assert [row[0] for row in grid[3:5]] == [row[0] for row in table]


# --- numbers of one person, in filters and with --keep-details -----------------------------------------------------------------


@pytest.mark.parametrize("hide_details", [True, False])
@pytest.mark.parametrize("shown", ["E-61234", "61234 (old)", "No. 61234"])
def test_an_account_number_with_words_around_it_in_a_filter(go, shown, hide_details):
    """The cell got another number, and the filter still named the real one."""

    def more(book, sheet):
        sheet.autofilter("A1:B5")
        sheet.filter_column_list("A", [shown])

    assert "61234" not in go(ACCOUNTS, more, hide_details=hide_details).text


def _filter_on(column, shown):
    """The filter of a table, which xlsxwriter does not write."""

    def inject(held):
        held["xl/tables/table1.xml"] = re.sub(rb'(<autoFilter ref="[^"]+")/>', rb'\1><filterColumn colId="%d"><filters><filter val="%s"/></filters></filterColumn></autoFilter>' % (column, shown.encode()), held["xl/tables/table1.xml"])

    return inject


def _filter_shown(out, in_table):
    if in_table:
        root = ET.fromstring(out.parts["xl/tables/table1.xml"])
    else:
        root = ET.fromstring(out.parts["xl/worksheets/sheet1.xml"])
    return [e.get("val") for e in root.iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}filter")]


@pytest.mark.parametrize("in_table", [False, True])
def test_a_filter_over_years_got_the_new_number_of_a_company_code(go, in_table):
    """Company code 2024 got another number, and so did "Year 2024" in a filter over a column of years, which then showed no row."""
    rows = [["Company Code", "Year", "Amount"], [2024, 2024, 1200], [1000, 2023, 3400]]

    def more(book, sheet):
        if in_table:
            sheet.add_table("A1:C3", {"name": "Sales", "columns": [{"header": h} for h in rows[0]]})
        else:
            sheet.autofilter("A1:C3")
            sheet.filter_column_list("B", ["Year 2024"])

    out = go(rows, more, inject=_filter_on(1, "Year 2024") if in_table else None)
    assert [row[0] for row in out.grid()[1:]] != [2024, 1000]
    assert _filter_shown(out, in_table) == ["Year 2024"]


@pytest.mark.parametrize("in_table", [False, True])
def test_an_account_number_in_the_filter_of_its_own_column(go, in_table):
    def more(book, sheet):
        if in_table:
            sheet.add_table("A1:B5", {"name": "Accounts", "columns": [{"header": h} for h in ACCOUNTS[0]]})
        else:
            sheet.autofilter("A1:B5")
            sheet.filter_column_list("A", ["E-61234"])

    out = go(ACCOUNTS, more, inject=_filter_on(0, "E-61234") if in_table else None, hide_details=False)
    (shown,) = _filter_shown(out, in_table)
    assert re.fullmatch(r"E-\d{5}", shown) and shown == f"E-{out.grid()[2][0]}" and "61234" not in out.text


@pytest.mark.parametrize("saved", [True, False])
def test_a_filter_over_a_column_of_formulas_that_show_an_account(go, saved):
    """The column shows the accounts through =A2, so it holds none of them typed, and the filter kept the real one."""

    def more(book, sheet):
        look = book.add_format({"num_format": '"E-"0'})
        for row, (account, _) in enumerate(ACCOUNTS[1:], 1):
            sheet.write_formula(row, 2, f"=A{row + 1}", look, account)
        sheet.autofilter("A1:C5")
        sheet.filter_column_list("C", ["E-61234"])

    def inject(held):
        if not saved:
            held["xl/worksheets/sheet1.xml"] = re.sub(rb"(</f>)<v>[^<]*</v>", rb"\1", held["xl/worksheets/sheet1.xml"])

    out = go(ACCOUNTS, more, inject=inject, hide_details=False)
    assert "61234" not in out.text


@pytest.mark.parametrize("hide_details", [True, False])
@pytest.mark.parametrize("look", ["General", "000-000-000", "000 000 000", "[<=999999999]000-000-000;@", "#,##0", "0.00"])
@pytest.mark.parametrize("head", ["SIN", "NAS", "Employee SIN", "Employee #", "Employee ID", "Staff ID", "Matricule", "Employee number", "Staff no", "ID of employee", "Numéro d'employé", "No d'employé", "Matricule de l'employé"])
def test_the_number_of_a_person_stayed_with_keep_details(go, head, look, hide_details):
    """Only some headings and some ways to write a number counted. The others were taken for an amount, which --keep-details leaves."""

    def more(book, sheet):
        sheet.write_number("A2", 946454286, book.add_format({"num_format": look}))

    out = go([[head, "Amount"], [None, 5100]], more, hide_details=hide_details)
    assert "946454286" not in out.text
    new, amount = out.grid()[1]
    assert len(str(new)) == 9 and (hide_details or amount == 5100)


@pytest.mark.parametrize("name", ["SIN", "NAS :", "Employee #", "Employee ID", "Employee SIN"])
def test_the_number_of_a_person_in_a_form(go, name):
    """"Field" and "Value" stand above it, and what it is stands beside it."""
    assert "946454286" not in go([["Field", "Value"], [name, 946454286]], hide_details=False).text


@pytest.mark.parametrize("head", ["SIN premiums", "# of employees", "Employee benefits", "Employee cost"])
def test_what_counts_people_or_money_stays_with_keep_details(go, head):
    assert go([[head, "Amount"], [48213377, 5100]], hide_details=False).grid()[1] == [48213377, 5100]


@pytest.mark.parametrize("hide_details", [True, False])
def test_an_amount_beside_social_security_was_taken_for_an_insurance_number(go, hide_details):
    """1,250,000 for social security on a line of expenses got a random number of seven digits, and the total no longer added up."""

    def more(book, sheet):
        sheet.write_number("B3", 1250000, book.add_format({"num_format": "#,##0"}))

    out = go([["Expense", "Amount"], ["Rent", 300000], ["Social security", None], ["Total", ("=SUM(B2:B3)", 1550000)]], more, hide_details=hide_details)
    grid = out.grid()
    assert "- reference:" not in out.report
    assert hide_details or grid[2][1] == 1250000


@pytest.mark.parametrize("hide_details", [True, False])
@pytest.mark.parametrize("look,number,where", [
    ("#,##0", 946454286, "under"), ("0.00", 946454286, "under"), ("#,##0", 946454286, "beside"), ("0.00", 946454286, "beside"), ("000-000-000", 46454286, "under"),
])
def test_an_insurance_number_written_like_an_amount(go, look, number, where, hide_details):
    """Nine digits, or the layout of an insurance number, are still one, with --keep-details too."""
    rows, cell = ([["SIN", "Amount"], [None, 5100]], "A2") if where == "under" else ([["Field", "Value"], ["Social security", None]], "B2")
    out = go(rows, lambda book, sheet: sheet.write_number(cell, number, book.add_format({"num_format": look})), hide_details=hide_details)
    assert str(number) not in out.text


@pytest.mark.parametrize("hide_details", [True, False])
@pytest.mark.parametrize("look", ["General", "#,##0"])
@pytest.mark.parametrize("head", ["Number of employees", "No. of staff", "Number of workers", "Nombre d'employés"])
def test_a_count_of_people_was_taken_for_their_numbers(go, head, look, hide_details):
    """How many people there are is a count. It got new random numbers like an employee number, also with --keep-details."""

    def more(book, sheet):
        sheet.write_number("A2", 12500, book.add_format({"num_format": look}))
        sheet.write_number("A3", 13750, book.add_format({"num_format": look}))

    grid = go([[head, "Amount"], [None, 5100], [None, 4100]], more, hide_details=hide_details).grid()
    if hide_details:
        assert grid[2][0] - grid[1][0] == 1250  # moved like a number, so the difference stays
    else:
        assert [grid[1][0], grid[2][0]] == [12500, 13750]


def test_a_company_code_changed_the_same_number_in_a_footer(go):
    """Company code 2024 got a new number, and so did the year in a footer. Only filters show the cells."""

    def more(book, sheet):
        sheet.set_footer("&CBudget for 2024")

    out = go([["Company Code", "Amount"], [2024, 1200], [1000, 3400]], more)
    assert [row[0] for row in out.grid()[1:]] != [2024, 1000]
    assert openpyxl.load_workbook(out.path).worksheets[0].oddFooter.center.text == "Budget for 2024"
