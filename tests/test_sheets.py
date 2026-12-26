"""Workbooks: names go, numbers move, gaps and formulas stay, and nothing hides behind the cells. All invented, no model needed."""

import datetime
import re
import shutil
import subprocess
import zipfile

import openpyxl
import pytest
import workbooks
import xlsxwriter
from lxml import etree
from measure_sheets import compare, worked_out

from anonymizit import Unsupported, anonymize
from anonymizit.finders import names

needs_models = pytest.mark.skipif(not names.available(), reason="needs anonymizit[names] and the language models")
OPTIONS = {"find_names": False, "ocr": False}
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def rebuilt(path, change):
    held = parts(path)
    change(held)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in held.items():
            z.writestr(name, data)
    return path


def add_part(held, name, data, content_type, owner, kind):
    held[name] = data
    held["[Content_Types].xml"] = held["[Content_Types].xml"].replace(b"</Types>", f'<Override PartName="/{name}" ContentType="{content_type}"/></Types>'.encode())
    folder, base = owner.rsplit("/", 1)
    rels = f"{folder}/_rels/{base}.rels"
    empty = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    held[rels] = held.get(rels, empty).replace(b"</Relationships>", f'<Relationship Id="rId990" Type="{OFFICE}/{kind}" Target="/{name}"/></Relationships>'.encode())


def everything(path):
    """Every character of the result, with and without its tags."""
    raw = [data.decode("utf-8", "ignore") for data in parts(path).values()]
    return "\n".join(raw + [re.sub(r"<[^>]+>", "", text) for text in raw])


@pytest.fixture
def workbook(tmp_path):
    """Writes a workbook from rows. Formulas are texts that start with =."""

    def make(rows, name="in.xlsx", more=lambda book, sheet: None, title="Sheet1", **options):
        book = xlsxwriter.Workbook(tmp_path / name, {"in_memory": True, **options})
        book.set_properties({"created": datetime.datetime(2025, 1, 2)})  # the same file, so the same shifts, every time
        sheet = book.add_worksheet(title)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if isinstance(value, str) and value.startswith("="):
                    sheet.write_formula(r, c, value, None, "")
                elif value is not None:
                    sheet.write(r, c, value)
        more(book, sheet)
        book.close()
        return tmp_path / name

    return make


def run(source, **options):
    return anonymize(source, source.with_name("out.xlsx"), **{**OPTIONS, **options})


def cells(path, shown=False):
    return openpyxl.load_workbook(path, data_only=shown).worksheets[0]


BUDGET = [
    ["Item", "Budget", "Actual", "Variance"],
    ["Sales", 520000, 498000, "=C2-B2"],
    ["Salaries", 210000, 215300, "=C3-B3"],
    ["Rent", 60000, 60000, "=C4-B4"],
    ["Total costs", "=SUM(B3:B4)", "=SUM(C3:C4)", "=C5-B5"],
    ["Net profit", "=B2-B5", "=C2-C5", "=C6-B6"],
    ["Profit target", 240000, 240000],
    ["Gap to target", "=B6-B7", "=C6-C7"],
]


# --- numbers --------------------------------------------------------------------------------------------------


def test_gaps_stay_to_the_cent_and_no_typed_number_survives(workbook):
    result = run(workbook(BUDGET))
    before = {"D2": -22000, "D3": 5300, "D4": 0, "D5": 5300, "D6": -27300, "B8": 10000, "C8": -17300}
    shown = cells(result.output, shown=True)
    assert {place: shown[place].value for place in before} == before
    after = {cell.value for row in shown.iter_rows() for cell in row}
    assert not after & {520000, 498000, 210000, 215300, 60000, 240000, 250000, 222700}


def test_formulas_are_the_same_formulas(workbook):
    result = run(workbook(BUDGET))
    now = cells(result.output)
    assert [now[place].value for place in ("D2", "B5", "B6", "D6", "C8")] == ["=C2-B2", "=SUM(B3:B4)", "=B2-B5", "=C6-B6", "=C6-C7"]


def test_all_gaps_keeps_the_real_profit_and_says_so(workbook):
    result = run(workbook(BUDGET), gaps="all")
    shown = cells(result.output, shown=True)
    assert shown["B6"].value == 250000 and shown["B2"].value != 520000
    assert run(workbook(BUDGET)).report.needs_review


def test_keep_details_leaves_the_numbers(workbook):
    result = run(workbook([["Client", "Amount"], ["Zentrix Corp", 1250]]), hide_details=False)
    assert cells(result.output)["B2"].value == 1250 and cells(result.output)["A2"].value == "COMPANY_1"


def test_a_price_moves_and_the_quantity_stays(workbook):
    result = run(workbook([["Item", "Qty", "Price A", "Amount A", "Price B", "Amount B", "Variance"], ["Lamp", 40, 12.5, "=B2*C2", 13.25, "=B2*E2", "=F2-D2"], ["Shelf", 7, 310, "=B3*C3", 295, "=B3*E3", "=F3-D3"]]))
    shown = cells(result.output, shown=True)
    assert [shown[p].value for p in ("B2", "B3")] == [40, 7]
    assert [round(shown[p].value, 6) for p in ("G2", "G3")] == [30, -105]
    assert shown["C2"].value != 12.5 and shown["D3"].value != 2170


def test_an_unpaid_zero_does_not_give_the_shift_away(workbook):
    rows = [["Bill", "Amount", "Paid", "Variance"]] + [[f"b{i}", 1000 + 100 * i, 0 if i == 3 else 1000 + 100 * i, f"=B{i + 1}-C{i + 1}"] for i in range(1, 7)]
    result = run(workbook(rows))
    shown = cells(result.output, shown=True)
    shifts = [shown[f"B{i + 1}"].value - (1000 + 100 * i) for i in range(1, 7)]
    assert shown["D4"].value == 1300
    assert shifts[2] not in shifts[:2] + shifts[3:] or len(set(shifts)) > 1


def test_a_gap_to_an_empty_cell_stays_and_is_reported(workbook):
    result = run(workbook([["Item", "Budget", "Actual", "Variance"], ["Legal", None, 12000, "=C2-B2"], ["Rent", 900, 950, "=C3-B3"]]))
    assert cells(result.output, shown=True)["D2"].value == 12000
    assert any("Real numbers that had to stay" in line and "Sheet1!C2" in line for line in result.report.to_review)


def test_dates_years_percentages_and_line_numbers_stay(workbook):
    def more(book, sheet):
        sheet.write(1, 1, 45000, book.add_format({"num_format": "yyyy-mm-dd"}))
        sheet.write(1, 3, 0.07, book.add_format({"num_format": "0%"}))

    result = run(workbook([["#", "Date", 2024, "Rate"], [1, None, 5100, None], [2, None, 6200, None], [3, None, 7300, None]], more=more))
    now = cells(result.output)
    assert [now[p].value for p in ("A2", "A3", "A4", "C1", "D2")] == [1, 2, 3, 2024, 0.07]
    assert str(now["B2"].value).startswith("2023-03-15")
    assert now["C2"].value != 5100 and now["C4"].value - now["C2"].value == 2200


def test_rules_decide_the_same_way_where_that_is_possible(workbook):
    rows = [["Item", "Cost", "Size"]] + [[f"i{i}", v, f'=IF(B{i + 2}>50000,"Large","Small")'] for i, v in enumerate((9000, 48000, 52000, 91000))]
    result = run(workbook(rows))
    assert [cells(result.output, shown=True)[f"C{r}"].value for r in range(2, 6)] == ["Small", "Small", "Large", "Large"]


def test_a_sum_of_typed_numbers_moves_too(workbook):
    source = workbook([["Item", "Cost"], ["Trips", "=1200+345"], ["Rent", 2200], ["Total", "=B2+B3"]])

    def saved(held):
        name = "xl/worksheets/sheet1.xml"
        held[name] = held[name].replace(b"<f>1200+345</f><v></v>", b"<f>1200+345</f><v>1545</v>").replace(b't="str"', b"")

    sheet = parts(run(rebuilt(source, saved)).output)["xl/worksheets/sheet1.xml"].decode()
    assert "1200" not in sheet and "+345" not in sheet and re.search(r"<f>\d+\+\d+</f>", sheet)


def test_a_long_running_balance(workbook):
    rows = [["Text", "Out", "In", "Balance"], ["Opening", None, None, 5000]] + [["x", 10 + i % 7, 12, f"=D{i + 2}-B{i + 3}+C{i + 3}"] for i in range(3000)]
    result = run(workbook(rows))
    shown = cells(result.output, shown=True)
    assert isinstance(shown["D3002"].value, int | float) and shown["D2"].value != 5000


def test_a_formula_nobody_here_knows_is_left_for_excel(workbook):
    result = run(workbook([["A", 5100], ["B", "=BESSELJ(B1,2)"], ["C", "=B2-B1"]]))
    now, shown = cells(result.output), cells(result.output, shown=True)
    assert now["B2"].value == "=BESSELJ(B1,2)" and shown["B2"].value is None and shown["B3"].value is None
    assert any("no saved result" in line for line in result.report.to_review)
    assert b"fullCalcOnLoad" in parts(result.output)["xl/workbook.xml"]


def test_a_saved_result_that_differs_from_ours_is_not_trusted(workbook):
    """If Excel showed something else, this program works the formula out in the wrong way. Then it may not write a result."""
    source = workbook([["A", 5100], ["B", "=B1*2"], ["C", 900]])

    def other(held):
        name = "xl/worksheets/sheet1.xml"
        held[name] = held[name].replace(b"<f>B1*2</f><v></v>", b"<f>B1*2</f><v>777</v>").replace(b't="str"', b"")

    assert cells(run(rebuilt(source, other)).output, shown=True)["B2"].value is None


# --- names ---------------------------------------------------------------------------------------------------------


def test_names_below_a_head_go_without_being_listed(workbook):
    result = run(workbook([["Client", "Sales rep", "Amount"], ["Quillfeather", "Odile Vasseur", 1200], ["Internal", "Odile Vasseur", 90], ["Total", None, "=SUM(C2:C3)"]]))
    now = cells(result.output)
    assert [now[p].value for p in ("A1", "B1", "A2", "B2", "A3", "B3", "A4")] == ["Client", "Sales rep", "COMPANY_1", "PERSON_1", "COMPANY_2", "PERSON_1", "Total"]


def test_the_titles_of_courses_are_nobodys_job(workbook):
    result = run(workbook([["Code", "Title", "Credits"], ["PSY 100", "Social Psychology", 3], ["ANG1000", "Fundamentals of Grammar", 3]]))
    now = cells(result.output)
    assert not [now[p].value for p in ("A2", "B2", "A3", "B3") if not str(now[p].value).startswith("REFERENCE_")]
    result = run(workbook([["Name", "Title", "Phone"], ["Marie Roy", "Night baker", "514 555 0101"]]))
    assert cells(result.output)["B2"].value == "JOB_TITLE_1"


def test_sums_by_name_and_lookups_still_find_their_rows(workbook):
    rows = [
        ["Client", "Paid", "Invoice no"], ["Zentrix Corp", 100, 440210], ["Quill Demo Ltd.", 250, 440377], ["Zentrix Corp", 40, 440519], [],
        ["Zentrix Corp", '=SUMIF(A2:A4,A6,B2:B4)-SUMIF(A2:A4,"Zentrix Corp",B2:B4)', '=COUNTIF(A2:A4,"zentrix*")', "=VLOOKUP(A7,A2:B4,2,FALSE)-B3", "=INDEX(A2:A4,MATCH(440377,C2:C4,0))"], ["Quill Demo Ltd."],
    ]
    result = run(workbook(rows))
    shown = cells(result.output, shown=True)
    assert [shown[p].value for p in ("B6", "C6", "D6", "E6")] == [0, 2, 0, "COMPANY_2"]
    assert "440377" not in everything(result.output) and "Quill" not in everything(result.output)


def test_names_in_sheets_tables_columns_and_named_cells(workbook):
    def more(book, sheet):
        sheet.add_table(0, 0, 3, 2, {"name": "BorealSales", "columns": [{"header": "Boreal Freight"}, {"header": "Amount"}, {"header": "Twice", "formula": "=[@Amount]*2"}]})
        sheet.write_formula("E1", "=SUM(BorealSales[Amount])", None, "")
        sheet.write_formula("E2", "=COUNTA(BorealSales[Boreal Freight])", None, "")
        book.define_name("Boreal_Rate", "='Boreal 2024'!$B$2")
        sheet.write_formula("E3", "=Boreal_Rate+'Boreal 2024'!B3", None, "")

    source = workbook([["Boreal Freight", "Amount"], ["a", 10], ["b", 20], ["c", 30]], more=more, title="Boreal 2024")
    result = run(source, known_names=["Boreal Freight Demo Inc. | Boreal Freight | Boreal"])
    text = everything(result.output)
    assert "boreal" not in text.casefold()
    shown = cells(result.output, shown=True)
    assert shown["E2"].value == 3 and shown["E1"].value == shown["B2"].value + shown["B3"].value + shown["B4"].value
    assert shown["E3"].value == shown["B2"].value + shown["B3"].value


# --- what a workbook hides ---------------------------------------------------------------------------------------------


SECRET = "Quill Demo Ltd."


def test_words_all_over_the_file(workbook, picture):
    def more(book, sheet):
        sheet.write_comment("A1", SECRET, {"author": SECRET})
        sheet.set_header(f"&L&G&C{SECRET} &P", {"image_left": "logo.png", "image_data_left": picture()})
        sheet.set_footer(f"&R{SECRET}")
        sheet.write_url("A5", "https://quill-demo.example/x", string="our site", tip=SECRET)
        sheet.write_url("A6", f"internal:'{SECRET}'!A1", string="there")
        sheet.data_validation("B1", {"validate": "list", "source": [SECRET, "Other"], "input_title": SECRET[:30], "input_message": SECRET, "error_message": SECRET})
        sheet.conditional_format("A1:A4", {"type": "text", "criteria": "containing", "value": SECRET, "format": book.add_format({"bold": True})})
        sheet.write("C1", 5, book.add_format({"num_format": f'0 "{SECRET}"'}))
        sheet.insert_textbox("D2", f"Text of {SECRET}")
        sheet.insert_image("D9", "logo.png", {"image_data": picture(), "description": SECRET})
        sheet.add_sparkline("E1", {"range": f"'{SECRET}'!A1:A3"})
        sheet.write_rich_string("A7", "Dear ", book.add_format({"bold": True}), "Quill Demo", " Ltd., hello")
        other = book.add_worksheet(SECRET)
        other.write_column("A1", [4100, 5200, 6300])
        other.hide()
        chart = book.add_chart({"type": "column"})
        chart.add_series({"name": SECRET, "values": [SECRET, 0, 0, 2, 0], "categories": ["Sheet1", 0, 0, 3, 0]})
        chart.set_title({"name": f"Sales to {SECRET}"})
        sheet.insert_chart("F2", chart)
        book.set_properties({"author": SECRET, "company": SECRET, "keywords": SECRET})
        book.set_custom_property("Client", SECRET)

    result = run(workbook([[SECRET], ["x"], [SECRET + " again"]], more=more), known_names=[SECRET])
    text = everything(result.output)
    assert "Quill" not in text and "quill" not in text
    for real in ("4100", "5200", "6300"):
        assert real not in re.sub(r"<(?:a|xdr|c):[^>]*>", "", text)
    names = parts(result.output)
    assert not [n for n in names if re.search(r"comments|vmlDrawing|custom\.xml|thumbnail", n)]
    assert any(n.startswith("xl/charts/chart") for n in names) and b"sparkline" in names["xl/worksheets/sheet1.xml"]
    assert any("Hidden sheets" in line and "1 sheets" in line for line in result.report.to_review)


def test_the_copy_in_a_chart_follows_the_cells(workbook):
    def more(book, sheet):
        chart = book.add_chart({"type": "line"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$3", "categories": "=Sheet1!$A$2:$A$3"})
        chart.set_y_axis({"max": 9400, "min": 7000})
        sheet.insert_chart("D2", chart)

    def copy(held):
        name = "xl/charts/chart1.xml"
        held[name] = re.sub(rb"(<c:numRef><c:f>[^<]*</c:f>).*?</c:numRef>", rb'\1<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>7811</c:v></c:pt><c:pt idx="1"><c:v>9322</c:v></c:pt></c:numCache></c:numRef>', held[name], flags=re.S)

    result = run(rebuilt(workbook([["Client", "Amount"], ["Quill", 7811], ["Zentrix", 9322]], more=more), copy))
    chart = parts(result.output)["xl/charts/chart1.xml"].decode()
    now = cells(result.output)
    assert re.findall(r"<c:v>([^<]*)</c:v>", chart)[-2:] == [repr(float(now[p].value)) for p in ("B2", "B3")]
    assert "7811" not in chart and "9400" not in chart and "Quill" not in chart


def test_parts_that_hold_copies_go(workbook):
    source = workbook([["Item", "Amount"], ["a", 5100], ["b", "=[1]Costs!B2"], ["c", "=B2+B3"]])

    def more(held):
        sheet = held["xl/worksheets/sheet1.xml"]
        held["xl/worksheets/sheet1.xml"] = sheet.replace(b"<f>[1]Costs!B2</f><v></v>", b"<f>[1]Costs!B2</f><v>8123</v>").replace(b't="str"', b"").replace(
            b"</sheetData>",
            b'</sheetData><protectedRanges><protectedRange name="Odile" sqref="A1"/></protectedRanges><scenarios><scenario name="Odile" user="Odile"><inputCells r="B2" val="64200"/></scenario></scenarios>',
        )
        held["xl/workbook.xml"] = held["xl/workbook.xml"].replace(
            b"<bookViews>",
            b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15"><x15ac:absPath url="C:\\Users\\odile\\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent><bookViews>',
        )
        book = "xl/workbook.xml"
        copy = f'<externalLink xmlns="{MAIN}"><externalBook><sheetNames><sheetName val="Odile"/></sheetNames></externalBook></externalLink>'.encode()
        kind = "application/vnd.openxmlformats-officedocument.spreadsheetml"
        add_part(held, "xl/externalLinks/externalLink1.xml", copy, f"{kind}.externalLink+xml", book, "externalLink")
        add_part(held, "xl/pivotCache/pivotCacheRecords1.xml", f'<pivotCacheRecords xmlns="{MAIN}"><r><s v="Odile"/></r></pivotCacheRecords>'.encode(), f"{kind}.pivotCacheRecords+xml", book, "pivotCacheRecords")
        add_part(held, "xl/connections.xml", f'<connections xmlns="{MAIN}"><connection id="1" name="Odile"/></connections>'.encode(), f"{kind}.connections+xml", book, "connections")
        add_part(held, "xl/persons/person.xml", b'<personList displayName="Odile"/>', "application/vnd.ms-excel.person+xml", book, "person")
        add_part(held, "customXml/item1.xml", b"<x>Odile</x>", "application/xml", book, "customXml")
        add_part(held, "xl/strange.xml", b"<x>Odile</x>", "application/x-strange+xml", book, "strange")

    result = run(rebuilt(source, more))
    text = everything(result.output)
    assert not re.search("odile", text, re.I) and "64200" not in text and "8123" not in text and "[1]" not in text
    assert isinstance(cells(result.output)["B3"].value, int | float)
    assert any("1 formulas read another file" in line for line in result.report.to_review)


def test_rules_and_names_that_read_another_file_go_whole_and_are_counted(workbook):
    """An empty shell of one, or a wrong number of them, is what Excel calls damaged."""
    x14, xm = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", "http://schemas.microsoft.com/office/excel/2006/main"
    line = '<x14:sparkline><xm:f>{}Sheet1!B2:B3</xm:f><xm:sqref>{}</xm:sqref></x14:sparkline>'
    newer = (
        f'<extLst><ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}" xmlns:x14="{x14}"><x14:dataValidations count="1" xmlns:xm="{xm}"><x14:dataValidation type="list"><x14:formula1><xm:f>[1]X!A1:A2</xm:f></x14:formula1><xm:sqref>F1</xm:sqref></x14:dataValidation></x14:dataValidations></ext>'
        f'<ext uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}" xmlns:x14="{x14}"><x14:sparklineGroups xmlns:xm="{xm}"><x14:sparklineGroup><x14:sparklines>{line.format("[1]", "H1")}</x14:sparklines></x14:sparklineGroup>'
        f'<x14:sparklineGroup><x14:sparklines>{line.format("[1]", "H2")}{line.format("", "H3")}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>'
    )

    def more(book, sheet):
        for place, formula in (("C1:C9", "=[1]X!A1>1"), ("D1:D9", "=B2>1"), ("D1:D9", "=[1]X!A1>2")):
            sheet.conditional_format(place, {"type": "formula", "criteria": formula, "format": book.add_format({"bold": True})})
        sheet.data_validation("E1", {"validate": "whole", "criteria": "between", "minimum": "=[1]X!A1", "maximum": "=[1]X!A2"})
        sheet.data_validation("E2", {"validate": "whole", "criteria": ">", "value": 5})
        book.define_name("Rate", "=[1]X!$A$1")

    def inject(held):
        name = "xl/worksheets/sheet1.xml"
        held[name] = held[name].replace(b"</worksheet>", newer.encode() + b"</worksheet>")

    result = run(rebuilt(workbook([["Item", "Amount"], ["a", 5100], ["b", 6200]], more=more), inject))
    held = parts(result.output)
    root, book = etree.fromstring(held["xl/worksheets/sheet1.xml"]), etree.fromstring(held["xl/workbook.xml"])
    count = lambda kind: sum(etree.QName(e).localname == kind for e in root.iter())  # noqa: E731
    assert [count(kind) for kind in ("conditionalFormatting", "cfRule", "dataValidations", "dataValidation", "sparklineGroup", "sparkline", "ext")] == [1, 1, 1, 1, 1, 1, 1]
    assert root.find(f"{{{MAIN}}}dataValidations").get("count") == "1" and book.find(f"{{{MAIN}}}definedNames") is None
    assert any(line.startswith("7 rules or named values read another file") for line in result.report.to_review)


def test_a_column_of_a_table_stays_without_its_formula(workbook):
    def more(book, sheet):
        sheet.add_table("A1:B3", {"columns": [{"header": "Item"}, {"header": "Amount"}]})

    def inject(held):
        name = "xl/tables/table1.xml"
        held[name] = re.sub(rb'(<tableColumn id="2"[^>]*?)/>', rb"\1><calculatedColumnFormula>[1]X!A1*2</calculatedColumnFormula></tableColumn>", held[name])
        assert b"calculatedColumnFormula" in held[name]

    result = run(rebuilt(workbook([["Item", "Amount"], ["a", 5100], ["b", 6200]], more=more), inject))
    table = next(data for name, data in parts(result.output).items() if name.startswith("xl/tables/"))
    assert table.count(b"<tableColumn ") == 2 and b"calculatedColumnFormula" not in table


def test_a_text_of_a_deleted_cell_is_not_kept(workbook):
    source = workbook([["Item"], ["Odile"]])

    def forget(held):
        held["xl/worksheets/sheet1.xml"] = re.sub(rb'<c r="A2"[^>]*><v>1</v></c>', b"", held["xl/worksheets/sheet1.xml"])

    assert "Odile" not in everything(run(rebuilt(source, forget)).output)


def test_shared_and_array_formulas(workbook):
    source = workbook([["A", 5100, 5600], ["B", 6100, 6900], ["C", 7100, 7800]])

    def formulas(held):
        sheet = held["xl/worksheets/sheet1.xml"].decode()
        extra = ['<c r="D1"><f t="shared" ref="D1:D3" si="0">C1-B1</f><v>500</v></c>', '<c r="D2"><f t="shared" si="0"/><v>800</v></c>', '<c r="D3"><f t="shared" si="0"/><v>700</v></c>']
        whole = '<f t="array" ref="E1:E3">C1:C3-B1:B3</f>'
        for r, (cell, value) in enumerate(zip(extra, (500, 800, 700)), 1):
            cell += f'<c r="E{r}">{whole if r == 1 else ""}<v>{value}</v></c>'
            sheet = re.sub(rf'(<row r="{r}".*?)</row>', lambda m, c=cell: m[1] + c + "</row>", sheet, flags=re.S)
        held["xl/worksheets/sheet1.xml"] = sheet.encode()

    result = run(rebuilt(source, formulas))
    shown = cells(result.output, shown=True)
    assert [shown[f"D{r}"].value for r in (1, 2, 3)] == [500, 800, 700]
    assert [shown[f"E{r}"].value for r in (1, 2, 3)] == [500, 800, 700]
    assert shown["B1"].value != 5100


def test_strict_open_xml(workbook):
    source = workbook([["Client", "Amount"], ["Quill", 5100]])

    def strict(held):
        for name in [n for n in held if n.endswith((".xml", ".rels"))]:
            for old, new in ((MAIN, "http://purl.oclc.org/ooxml/spreadsheetml/main"), (OFFICE, "http://purl.oclc.org/ooxml/officeDocument/relationships")):
                held[name] = held[name].replace(old.encode(), new.encode())

    result = run(rebuilt(source, strict))
    assert "Quill" not in everything(result.output) and cells(result.output)["B2"].value not in {None, 5100}


@pytest.mark.parametrize("name", ["book.xltm", "book.xlsb", "book.xltx", "book.ods", "book.numbers"])
def test_other_kinds_of_workbooks_are_refused_with_a_way_out(tmp_path, name):
    (tmp_path / name).write_bytes(b"x")
    with pytest.raises(Unsupported, match="Save the workbook as .xlsx"):
        anonymize(tmp_path / name, tmp_path / "out.xlsx", **OPTIONS)


def test_an_xlsx_with_macros_or_macro_sheets_is_refused(workbook):
    """Excel opens no such file. One with macros is an .xlsm, see test_macros.py."""
    for part in ("xl/vbaProject.bin", "xl/macrosheets/sheet1.xml"):
        with pytest.raises(Unsupported):
            run(rebuilt(workbook([["a"]]), lambda held, part=part: held.update({part: b"x"})))


def test_a_word_file_cannot_smuggle_a_sheet(workbook, tmp_path):
    docx = pytest.importorskip("docx")
    docx.Document().save(tmp_path / "in.docx")
    sheet = parts(workbook([["Item", 64200]]))["xl/worksheets/sheet1.xml"]
    rebuilt(tmp_path / "in.docx", lambda held: add_part(held, "word/sheet1.xml", sheet, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", "word/document.xml", "worksheet"))
    result = anonymize(tmp_path / "in.docx", tmp_path / "out.docx", **OPTIONS)
    assert "64200" not in everything(result.output)


# --- whole workbooks ---------------------------------------------------------------------------------------------------------


def test_two_runs_give_the_same_file(tmp_path):
    made = workbooks.make("budget", 0, tmp_path)
    first, second = (anonymize(made.path, tmp_path / name, known_names=[made.company], **OPTIONS) for name in ("a.xlsx", "b.xlsx"))
    assert first.output.read_bytes() == second.output.read_bytes()


@pytest.mark.skipif(shutil.which("soffice") is None, reason="needs LibreOffice")
def test_libreoffice_gets_the_same_results(tmp_path):
    """Everything is read back and worked out by another program: gaps, results, formulas, formats and names that were listed."""
    jobs = []
    for seed, kind in enumerate(workbooks.KINDS):
        made = workbooks.make(kind, seed, tmp_path)
        people = [f"person: {v}" for v in workbooks.PEOPLE]
        others = [*workbooks.COMPANIES, *(f"place: {v}" for v in workbooks.SITES), *(c.split()[0] for c in workbooks.COMPANIES if c.split()[0] not in {"Groupe", "Boulangerie", "Pépinière"}), "Tessellia"]
        jobs.append((made, anonymize(made.path, tmp_path / f"{kind}-out.xlsx", known_names=[made.company, *people, *others], **OPTIONS).output))
    try:
        shown = worked_out([path for job in jobs for path in (job[0].path, job[1])], tmp_path)
    except subprocess.TimeoutExpired:
        pytest.fail("LibreOffice did not answer")
    wrong = [f"{made.path.name}: {line}" for made, result in jobs for line in compare(made, result, shown[made.path], shown[result])]
    assert not wrong


def test_the_report_holds_no_original(tmp_path):
    made = workbooks.make("ledger", 1, tmp_path)
    report = anonymize(made.path, tmp_path / "out.xlsx", known_names=[made.company], **OPTIONS).report.as_text()
    assert not [value for value in made.hidden if value in report]


def test_an_empty_workbook(workbook):
    assert run(workbook([])).output.exists()




# --- prices, and lists of names without a sentence around them -----------------------------------------------------


def test_an_hourly_rate_moves_when_no_gap_hangs_on_it(workbook):
    """Regular hours and overtime use the same rate. The hours stay, and the rate is still a rate in cents."""
    rows = [["Matricule", "Regular hours", "OT hours", "Hourly rate", "Gross pay", "Previous pay", "Difference"]]
    rows += [[f"E{n}", 80 - n, 4 + n, 31.75 + n, f"=B{n + 2}*D{n + 2}+C{n + 2}*D{n + 2}*1.5", 2700.4 + 7 * n, f"=E{n + 2}-F{n + 2}"] for n in range(4)]
    source = workbook(rows)
    shown, old = cells(run(source).output, shown=True), {f"G{n + 2}": (80 - n) * (31.75 + n) + (4 + n) * (31.75 + n) * 1.5 - 2700.4 - 7 * n for n in range(4)}
    for n in range(4):
        rate = shown[f"D{n + 2}"].value
        assert rate != 31.75 + n and rate == round(rate, 2)
        assert (shown[f"B{n + 2}"].value, shown[f"C{n + 2}"].value) == (80 - n, 4 + n)
        assert shown[f"G{n + 2}"].value == pytest.approx(old[f"G{n + 2}"], abs=1e-6)


def test_a_price_on_both_sides_of_a_gap_stays_and_the_report_says_so(workbook):
    """What was counted less what the books say, at one price: the gap can only stay when the price does."""
    result = run(workbook([["Item", "Book", "Counted", "Unit cost", "Book value", "Counted value", "Variance"], ["Bolts", 412, 409, 18.4, "=B2*D2", "=C2*D2", "=F2-E2"]]))
    shown = cells(result.output, shown=True)
    assert shown["D2"].value == 18.4 and shown["G2"].value == pytest.approx(-55.2)
    assert "prices and rates" in result.report.as_text()


@needs_models
def test_a_list_of_vehicles_is_not_refused(workbook):
    """Counting what is left must not find a name that nobody replaced: that refused the whole file."""
    rows = [["Plaque", "Chauffeur", "Odomètre début", "Odomètre fin", "Distance km", "Litres", "Coût du carburant"]]
    rows += [["RBZ 802", "Rachid Bouzidi", 35911, 38690, "=D2-C2", 317.2, 513.86], ["KCY 875", "Alexandre Rancourt", 82291, 86818, "=D3-C3", 535.3, 867.19], ["FBT 295", "Étienne Marcoux", 152345, 156652, "=D4-C4", 523.3, 847.75]]
    text = everything(run(workbook(rows), find_names=True).output)
    assert not [name for name in ("Bouzidi", "Rancourt", "Marcoux", "KCY 875") if name in text]


@pytest.mark.parametrize("name", ["Résidences du Vallon", "Viaduc des Érables", "Domaine de Beauport", "Manoir de Valbrume", "Osprey Point Marine", "Juniper Hollow Farms"])
def test_names_made_of_ordinary_words(workbook, name):
    text = everything(run(workbook([[f"{name} - bids"], ["Item", "Amount"], ["Paving", 5200.5], [f"Contact the site of {name} before Friday"]])).output)
    assert name not in text


def test_marie_eve(workbook):
    assert "Marie" not in everything(run(workbook([["Notes"], ["Surintendant : Marie-Ève Lachance, chantier"]])).output)


def test_lines_of_a_budget_are_no_company(workbook):
    text = everything(run(workbook([["Item", "Amount"], ["Total Net Dairy", 5100.5], ["Tour CNC", 812.4]])).output)
    assert "Total Net Dairy" in text and "Tour CNC" in text


@pytest.mark.parametrize("first, second", [("Quantity", "Returned"), ("Planned hours", "Actual hours"), ("Opening stock", "Units sold"), ("Regular hours", "OT hours")])
@pytest.mark.parametrize("target", [False, True])
def test_no_product_of_a_shared_price_stays_real(workbook, first, second, target):
    """The price moves in both products, or the two others do. Never one thing in one and another in the other."""
    typed = [(412 + 3 * n, 9 + 2 * n, 31.75 + n) for n in range(3)]
    rows = [["Item", first, second, "Unit price", "Sales", "Returns", *(["Sales target", "Variance"] if target else [])]]
    rows += [[f"P{n}", a, b, price, f"=B{n + 2}*D{n + 2}", f"=C{n + 2}*D{n + 2}", *([13000.5 + 400 * n, f"=E{n + 2}-G{n + 2}"] if target else [])] for n, (a, b, price) in enumerate(typed)]
    shown = cells(run(workbook([*rows, ["Total", None, None, None, "=SUM(E2:E4)", "=SUM(F2:F4)"]])).output, shown=True)
    for n, (a, b, price) in enumerate(typed):
        assert shown[f"E{n + 2}"].value != pytest.approx(a * price) and shown[f"F{n + 2}"].value != pytest.approx(b * price)
        if target:
            assert shown[f"G{n + 2}"].value != 13000.5 + 400 * n and shown[f"H{n + 2}"].value == pytest.approx(a * price - 13000.5 - 400 * n)
    assert shown["E5"].value != pytest.approx(sum(a * price for a, _, price in typed))


def test_a_long_sheet_treats_every_row_alike(workbook):
    rows = [["Item", "Planned hours", "Actual hours", "Hourly rate", "Planned cost", "Actual cost"]]
    rows += [[f"P{n}", 40 + n % 7, 38 + n % 9, 31.5 + n % 5, f"=B{n + 2}*D{n + 2}", f"=C{n + 2}*D{n + 2}"] for n in range(1200)]
    rows.append(["Total", None, None, None, "=SUM(E2:E1201)", "=SUM(F2:F1201)", "Variance", "=F1202-E1202"])
    shown = cells(run(workbook(rows)).output, shown=True)
    assert not [n for n in range(1200) if shown[f"E{n + 2}"].value == pytest.approx((40 + n % 7) * (31.5 + n % 5))]


@pytest.mark.parametrize("head", ["Condos Sold", "Résidence Principale", "Pont Roulant", "Quartier Général", "Inbound Ocean Freight", "Commercial Flat Roofing", "Frozen Packaged Foods", "Treasury Bond Holdings", "Tour de Contrôle", pytest.param("Pont de Glace", marks=needs_models)])
def test_headings_with_a_trade_in_them_stay(workbook, head):
    assert head in everything(run(workbook([["Item", head], ["May", 812.4]])).output)
