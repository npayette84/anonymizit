"""Every way that was found once to read a name or a real number in the result of a workbook. All data is invented."""

import datetime
import re
import time
import zipfile

import openpyxl
import pytest
import xlsxwriter

from anonymizit import anonymize
from anonymizit.errors import Unsupported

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
    start = time.time()
    go([*BASE, ["d", ('=IF(B1="' + "m" * 24 + '!",1,0)', 0)]])
    assert time.time() - start < 15


def test_few_sums_over_a_long_range(go):
    start = time.time()
    go([["Client", "Amount", "Sum"], *([f"c{i}", 1000 + i, f"=SUMPRODUCT((A$2:A$65536=A{i + 2})*B$2:B$65536)"] for i in range(5))])
    assert time.time() - start < 40


def test_one_small_file_with_a_huge_array_formula(go):
    with pytest.raises(Unsupported, match="too many cells"):
        go(BASE, inject=swap("</sheetData>", '<row r="9"><c r="D9"><f t="array" ref="D9:D1000009">B2</f></c></row></sheetData>'))
