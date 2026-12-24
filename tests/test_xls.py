"""Excel 97 to 2003: LibreOffice writes the file anew, and nothing may be lost, changed or left behind on the way. All data is invented."""

import datetime
import http.server
import os
import re
import shutil
import signal
import struct
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import old_workbooks as old
import openpyxl
import pytest
import xlsxwriter
from lxml import etree
from openpyxl.utils.escape import unescape
from PIL import Image

import anonymizit
from anonymizit import Unsupported, anonymize
from anonymizit.cli import main
from anonymizit.engines import cfb, xls, xls_copy, xls_read
from anonymizit.sheets.formula import pieces, unquote_sheet

OPTIONS = {"find_names": False, "ocr": False}
SECRET = "Quill Demo Ltd."
KNOWN = {"known_names": ["Quill Demo Ltd. | Quill Demo | Quill"]}
needs_libreoffice = pytest.mark.skipif(shutil.which("soffice") is None, reason="needs LibreOffice")

ROWS = [["Item", "Budget", "Actual", "Variance"], ["Sales", 520000, 498000, "=C2-B2"], ["Salaries", 210000, 215300, "=C3-B3"], ["Total", "=SUM(B2:B3)", "=SUM(C2:C3)", "=C4-B4"]]


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def holds(path, word):
    """Whether a word is anywhere in the result, in any of the ways that Office writes letters."""
    held = parts(path)
    return any(word.encode(code).lower() in data.lower() for data in [*held.values(), *(n.encode() for n in held)] for code in ("utf-8", "utf-16-le", "utf-16-be", "latin-1"))


@pytest.fixture(scope="module")
def to_xls(tmp_path_factory):
    """LibreOffice as the program that saves an .xls file, with everything worked out."""
    profile = tmp_path_factory.mktemp("profile")
    (profile / "user").mkdir()
    (profile / "user" / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Calc/Formula/Load">'
        '<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item></oor:items>', encoding="utf-8")

    def convert(source):
        subprocess.run(["soffice", f"-env:UserInstallation={profile.as_uri()}", "--headless", "--convert-to", "xls:MS Excel 97", "--outdir", str(source.parent), str(source)], check=True, capture_output=True, timeout=600)
        return source.with_suffix(".xls")

    return convert


@pytest.fixture
def workbook(tmp_path, to_xls):
    """Writes an .xls file from rows. Formulas are texts that start with =. inject changes the parts of the .xlsx it is made from."""

    def make(rows=ROWS, more=None, inject=None, title="Sheet1", **options):
        path = tmp_path / "in.xlsx"
        book = xlsxwriter.Workbook(path, {"in_memory": True, **options})
        book.set_properties({"created": datetime.datetime(2025, 1, 2)})
        sheet = book.add_worksheet(title)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if value is not None:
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
        return to_xls(path)

    return make


def run(source, **options):
    return anonymize(source, source.with_name("out.xlsx"), **{**OPTIONS, **options})


def cells(result, shown=False, sheet=0):
    return openpyxl.load_workbook(result.output, data_only=shown).worksheets[sheet]


def says(result, words):
    return any(words in line for line in result.report.to_review)


def meaning(formula):
    """A formula without what each version of LibreOffice can write in its own way: spaces, capitals, quotes around a sheet, 1E+300 or 1E300."""
    found = [p for p in pieces(formula.removeprefix("=")) if p.kind != "space"]
    return [(p.kind, float(p.text) if p.kind == "number" else unquote_sheet(p.text) if p.kind == "sheet" else p.text if p.kind == "string" else p.function or p.text.upper()) for p in found]


def sheet_xml(result, number=1):
    return etree.fromstring(parts(result.output)[f"xl/worksheets/sheet{number}.xml"])


def empty_shells(root):
    """What holds only other things, and holds none, or another number of them than it says."""
    kinds = {"conditionalFormatting", "dataValidations", "definedNames"}
    return [e.tag for e in root.iter() if etree.QName(e).localname in kinds and (not len(e) or e.get("count", str(len(e))) != str(len(e)))]


# --- nothing is lost on the way ------------------------------------------------------------------------------


@needs_libreoffice
def test_numbers_move_and_gaps_and_formulas_stay(workbook):
    result = run(workbook())
    now, shown = cells(result), cells(result, shown=True)
    assert result.output.suffix == ".xlsx" and result.report.file_type == "xls"
    assert [now[p].value for p in ("D2", "D3", "B4", "D4")] == ["=C2-B2", "=C3-B3", "=SUM(B2:B3)", "=C4-B4"]
    assert [shown[p].value for p in ("D2", "D3", "D4")] == [-22000, 5300, -16700]
    assert not {520000, 498000, 210000, 215300, 730000} & {cell.value for row in shown.iter_rows() for cell in row}
    assert any("LibreOffice" in line for line in result.report.limits)


FORMULAS = [
    "=SUM($B$2:$C3)", "='Coûts d''été'!$A1*2", "=Taux*B2", '=IF(B2>1000,"Élevé","Bas")', '=VLOOKUP("Salaries",A2:C3,2,0)', "=SUM(B2:B3,D2)", "=SUMPRODUCT((B2:B3>100)*(C2:C3))", "=-B2^2", "=B2%",
    "=CHOOSE(2,B2,C2)", "=INDEX(B1:C3,2,2)", "=DATE(2024,3,5)", "=ROUND(B2/7,2)", '=B2&" $ "&"""x"""', "=IF(B2<>C2,1,2)", "=SUBTOTAL(9,B2:B3)", '=SUMIFS(B2:B3,A2:A3,"Sales")', "=IFERROR(1/0,5)",
    "=EOMONTH(40000,1)", "=1E+300*0.00001", "=SUM(Zone)", "=SUM(B2:INDEX(B1:B9,3))",
]


@needs_libreoffice
def test_every_formula_is_the_same_formula_with_the_same_result(workbook):
    def more(book, sheet):
        other = book.add_worksheet("Coûts d'été")
        other.write_column("A1", [10, 20, 30])
        book.define_name("Taux", "='Coûts d''été'!$A$2")
        book.define_name("Zone", "=Sheet1!$B$2:$B$3")
        for n, formula in enumerate(FORMULAS):
            sheet.write_formula(n, 7, formula)

    result = run(workbook(more=more), hide_details=False)
    assert [meaning(cells(result)[f"H{n}"].value) for n in range(1, len(FORMULAS) + 1)] == [meaning(formula) for formula in FORMULAS]
    shown = cells(result, shown=True)
    expected = [1443300, 20, 10400000, "Élevé", 210000, 708000, 713300, 270400000000, 5200, 498000, 498000, datetime.datetime(2024, 3, 5), 74285.71, '520000 $ "x"', 1, 730000, 520000, 5, 40056, 1e295, 730000, 730000]
    assert [shown[f"H{n}"].value for n in range(1, len(FORMULAS) + 1)] == [pytest.approx(v) if isinstance(v, int | float) else v for v in expected]
    assert not says(result, "no saved result") and not says(result, "LibreOffice")


@needs_libreoffice
@pytest.mark.parametrize("since_1904", [False, True])
def test_dates_stay_the_same_days(workbook, since_1904):
    def more(book, sheet):
        sheet.write_datetime("F1", datetime.datetime(2024, 3, 5), book.add_format({"num_format": "yyyy-mm-dd"}))
        sheet.write_formula("F2", "=YEAR(F1)")

    result = run(workbook(more=more, date_1904=since_1904))
    assert str(cells(result)["F1"].value).startswith("2024-03-05") and cells(result, shown=True)["F2"].value == 2024


@needs_libreoffice
def test_the_look_of_a_sheet_stays(workbook):
    def more(book, sheet):
        sheet.write("F1", 0.075, book.add_format({"num_format": "0.0%"}))
        sheet.write("F2", 0.5, book.add_format({"num_format": '#,##0.00 "$"', "bold": True}))
        sheet.merge_range("A6:C6", "Notes", book.add_format({"align": "center"}))
        sheet.set_column("B:B", 33)
        sheet.set_column("H:H", None, None, {"hidden": True})
        sheet.set_row(7, None, None, {"hidden": True})
        sheet.conditional_format("B2:B3", {"type": "cell", "criteria": ">", "value": 5, "format": book.add_format({"bold": True})})
        sheet.data_validation("G1", {"validate": "list", "source": ["Yes", "No"]})
        chart = book.add_chart({"type": "column"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$3", "categories": "=Sheet1!$A$2:$A$3"})
        sheet.insert_chart("J2", chart)
        book.add_worksheet("Later").hide()

    def freeze(rows):  # LibreOffice forgets this when it writes a file, and when it reads one
        at = next(n for n, (kind, data) in enumerate(rows) if kind == 0x23E)
        rows[at] = (0x23E, bytes([rows[at][1][0] | 8]) + rows[at][1][1:])
        rows.insert(at + 1, (0x41, struct.pack("<5H", 1, 1, 1, 1, 0)))

    result = run(old.change(workbook(more=more), freeze))
    sheet = cells(result)
    assert sheet["F1"].number_format == "0.0%" and "$" in sheet["F2"].number_format and sheet["F2"].font.bold
    assert [str(area) for area in sheet.merged_cells.ranges] == ["A6:C6"] and sheet.freeze_panes == "B2"
    assert 32 < sheet.column_dimensions["B"].width < 35 and sheet.column_dimensions["H"].hidden and sheet.row_dimensions[8].hidden
    assert not says(result, "are gone") and len(sheet.conditional_formatting) == 1 and sheet.data_validations.dataValidation[0].formula1 == '"Yes,No"'
    assert cells(result, sheet=1).sheet_state == "hidden"
    chart = next(data for name, data in parts(result.output).items() if name.startswith("xl/charts/chart"))
    assert b"$B$2:$B$3" in chart and [float(v) for v in re.findall(rb"<c:v>([\d.]+)</c:v>", chart)] == [sheet["B2"].value, sheet["B3"].value] != [520000, 210000]


@needs_libreoffice
def test_a_sheet_that_is_a_chart_becomes_a_sheet_with_a_chart(workbook):
    def more(book, sheet):
        chart = book.add_chart({"type": "line"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$3"})
        sheet.insert_chart("F2", chart)

    def edit(rows):
        first, last, _ = [n for n, (kind, _) in enumerate(rows) if kind in {old.BOF, old.EOF}][-3:]
        at = next(n for n, (kind, _) in enumerate(rows) if kind == old.SHEET)
        rows += rows[first : last + 1]
        rows.insert(at + 1, (old.SHEET, struct.pack("<IBBBB", 0, 0, 2, 5, 0) + b"Chart"))

    result = run(old.change(workbook(more=more), edit))
    charts = [data for data in parts(result.output).values() if b"<c:chartSpace" in data or b"<chartSpace" in data]
    assert says(result, "1 sheets that were only a chart") and len(charts) == 2 and not says(result, "charts could not be read")


@needs_libreoffice
def test_what_a_formula_showed_comes_from_the_old_file(workbook):
    """LibreOffice works everything out again. A yes becomes a 1, the time is another one, and it does not know the functions of a macro."""
    rows = [["A", 5100], ["B", "=B1>5"], ["C", "=NOW()"], ["D", "=_xlfn.IFS(B1>1,2)"], ["E", True], ["F", "=B4+1"]]
    source = workbook(rows, more=lambda book, sheet: sheet.write_formula("B7", "=B1>6", book.add_format({"num_format": "0"})))

    def edit(rows):
        old.formula(rows, 2, 1, shown=44000.5)
        old.formula(rows, 3, 1, shown=77.25)
        old.formula(rows, 6, 1, shown=b"\1\0\1\0\0\0\xff\xff")
        for at, (kind, data) in enumerate(rows):
            if kind == 0x18 and b"_xlfn.IFS" in data:
                rows[at] = (kind, data.replace(b"_xlfn.IFS", b"RateOfYou"))

    result = run(old.change(source, edit), hide_details=False)
    shown = cells(result, shown=True)
    assert shown["B2"].value is True and shown["B7"].value is True and shown["B5"].value is True
    assert cells(result)["B4"].value == 77.25  # the function is gone, so its result is a typed number now
    assert str(shown["B3"].value) in {"None", "44000.5"} or shown["B3"].value.year == 2020


@needs_libreoffice
def test_a_result_that_does_not_fit_its_formula_is_not_trusted(workbook):
    result = run(old.change(workbook([["A", 5100], ["B", "=B1*2"]]), lambda rows: old.formula(rows, 1, 1, shown=777)))
    assert cells(result)["B2"].value == "=B1*2" and cells(result, shown=True)["B2"].value is None
    assert says(result, "sheet 1, B2")


@needs_libreoffice
@pytest.mark.parametrize("beside", ["=NOW()", "=Day+1", "='[Other costs.xlsx]Costs'!B2", "=INDIRECT(\"B\"&DAY(TODAY()))"])
def test_a_result_that_does_not_fit_is_told_also_beside_a_formula_that_moves(workbook, beside):
    """The time gives something else each time, and so does what reads it. That says nothing about the other formulas."""
    rows = [["A", 5100], ["B", "=B1*2"], ["C", beside], ["D", "=B3*2"], ["E", "=SUM(B3:B4)"], ["F", "=B2+1"]]
    source = workbook(rows, more=lambda book, sheet: book.define_name("Day", "=TODAY()"))
    wrong = lambda rows: [old.formula(rows, n, 1, shown=777) for n in (1, 2, 3, 4, 5)]  # noqa: E731
    result = run(old.change(source, wrong), hide_details=False)
    assert [line for line in result.report.to_review if "show something else in LibreOffice" in line] == ["2 formulas show something else in LibreOffice than they did in the old file. Compare them with the source: sheet 1, B2; sheet 1, B6."]


@needs_libreoffice
def test_an_error_that_is_none_any_more_is_told(workbook):
    source = old.change(workbook([["A", 5100], ["B", "=B1*2"], ["C", "=1/0"]]), lambda rows: old.formula(rows, 1, 1, shown=b"\2\0\x07\0\0\0\xff\xff"))
    result = run(source, hide_details=False)
    assert says(result, "1 formulas show something else in LibreOffice than they did in the old file. Compare them with the source: sheet 1, B2.")


@needs_libreoffice
def test_another_error_is_told(workbook):
    source = old.change(workbook([["A", 5100], ["B", "=B1/0"]]), lambda rows: old.formula(rows, 1, 1, shown=b"\2\0\x24\0\0\0\xff\xff"))
    assert says(run(source, hide_details=False), "1 formulas show something else in LibreOffice than they did in the old file. Compare them with the source: sheet 1, B2.")


@needs_libreoffice
def test_a_name_that_means_something_else_on_each_sheet(workbook):
    """The day of today is different each time. The other one is not, so its difference is told."""
    def more(book, sheet):
        later = book.add_worksheet("Later")
        later.write("B1", "=Day*2")
        book.define_name("Sheet1!Day", "=TODAY()")
        book.define_name("Later!Day", "=5")

    source = workbook([["A", 5100], ["B", "=Day*2"]], more=more)
    result = run(old.change(source, lambda rows: [old.formula(rows, 1, 1, shown=777), old.formula(rows, 0, 1, shown=777, sheet=1)]), hide_details=False)
    assert says(result, "1 formulas show something else in LibreOffice than they did in the old file. Compare them with the source: sheet 2, B1.")


PICTURE = """<?xml version="1.0" encoding="UTF-8"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"
 xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
<office:body><office:spreadsheet><table:table table:name="Sheet1"><table:shapes><draw:frame svg:width="2cm" svg:height="2cm" svg:x="8cm" svg:y="1cm"><draw:image xlink:href="{}" xlink:type="simple"/></draw:frame></table:shapes>
<table:table-row><table:table-cell office:value-type="float" office:value="5100"/></table:table-row></table:table></office:spreadsheet></office:body></office:document>"""


@needs_libreoffice
def test_a_picture_in_another_file_is_not_opened(tmp_path, to_xls, monkeypatch):
    """LibreOffice would open any file that the workbook names. So it never sees the name."""
    picture = tmp_path / "private.png"
    Image.new("RGB", (40, 40), "red").save(picture)
    source = tmp_path / "in.fods"
    source.write_text(PICTURE.format(picture.as_uri()), encoding="utf-8")
    source = to_xls(source)
    name = "private.png".encode("utf-16-le")
    assert name in source.read_bytes()
    seen, convert = [], xls._convert
    monkeypatch.setattr(xls, "_convert", lambda data, folder: seen.append(data) or convert(data, folder))
    result = run(source)
    before, after = (xls.Container(data).read("workbook") for data in (source.read_bytes(), seen[0]))
    assert len(seen) == 1 and before.count(b"\5\xc1") > after.count(b"\5\xc1") == 0
    assert says(result, "1 pictures stand in other files") and not holds(result.output, "private")


NAME = "/home/someone/private.png\0".encode("utf-16-le")
RECORD = lambda kind, data: struct.pack("<HH", kind, len(data)) + data  # noqa: E731


def settings(*pairs, version=3, more=NAME):
    listed = b"".join(struct.pack("<HI", *pair) for pair in pairs)
    return struct.pack("<HHI", len(pairs) << 4 | version, 0xF00B, len(listed + more)) + listed + more


LINK = (0xC105, len(NAME))
TEXT = lambda letters, looks: (0x1B6, struct.pack("<10xHH4x", letters, looks))  # noqa: E731
MORE, OBJECT, CHART, END = 0x3C, (0x5D, bytes(26)), (old.BOF, struct.pack("<HH12x", 0x600, 0x20)), (old.EOF, b"")
FOR_CHART = (0x5D, struct.pack("<HHHH18x", 0x15, 0x12, 5, 1))
BLOCK, BLOCK_END, VIEW, VIEW_END = (0x1033, b""), (0x1034, b""), (0x1AA, bytes(64)), (0x1AB, b"\1\0")


def hides(size=None):
    """A part that says everything behind it is only its own content."""
    return struct.pack("<HHI", 0, 0xF011, len(settings((0x0181, 7), LINK)) if size is None else size)


def in_a_sheet(*rows, pictures=()):
    """A whole workbook with these records in its sheet. Those without a kind are drawings."""
    rows = [row if isinstance(row, tuple) else (0xEC, row) for row in rows]
    return old.stream_by_hand(rows=rows, before_sheet=[(0xEB, one) for one in pictures])


def around(*between, last=0xEC, at=20, first=()):
    """A list of settings that is cut, with other records between its halves."""
    listed = settings((0x0181, 7), LINK)
    return in_a_sheet(*first, (0xEC, listed[:at]), *between, (last, listed[at:]))


LINKED = {
    "in one piece": in_a_sheet(settings(LINK)),
    "in two pieces": around(last=MORE),
    "in pieces that cut the number": around(at=15),
    "in pieces of a selection": around(last=0xED),
    "behind an object": around(OBJECT, last=MORE),
    "behind an old picture": around(OBJECT, (0x7F, struct.pack("<HHI", 9, 1, 3) + b"a"), (MORE, b"bc"), last=MORE),
    "behind an empty text": around(TEXT(0, 0), last=MORE),
    "behind a text": around(TEXT(3, 16), (MORE, b"\0abc"), (MORE, bytes(16)), last=MORE),
    "behind a text without looks": around(TEXT(3, 0), (MORE, b"\0abc"), last=MORE),
    "around a chart": around(FOR_CHART, CHART, (0xEC, settings((0x0181, 7), more=b"")), END, last=MORE),
    "around a part of an older version": around((0x409, bytes(6)), END),
    "around a part of the oldest version": around((0x09, bytes(4)), END),
    "in a chart": in_a_sheet(CHART, settings(LINK), END),
    "in the look of a chart": in_a_sheet(CHART, (0x1066, settings((0x0181, 7), LINK)[:20]), (0x1066, settings((0x0181, 7), LINK)[20:]), END),
    "behind a wrong length": in_a_sheet(settings((0x8145, 0xFFFFFF), LINK)),
    "with a number for no reason": in_a_sheet(settings(LINK, version=0)),
    "in the background": in_a_sheet(settings((0xC187, len(NAME)))),
    # What LibreOffice passes over must not hide what follows.
    "behind the view of a person": around(first=[VIEW, hides(), VIEW_END]),
    "behind the rest of an object": around(first=[OBJECT, (MORE, hides())]),
    "behind the rest of an old picture": around(first=[(0x7F, bytes(8)), (MORE, hides())]),
    "behind the rest of a text": around(first=[TEXT(0, 0), (MORE, hides())]),
    "behind a selection": around(first=[(0xED, hides())]),
    "in a block of a chart": in_a_sheet(CHART, BLOCK, hides(len(settings(LINK))), BLOCK_END, settings(LINK), END),
    "behind the rest of another chart": around(first=[CHART, END, (MORE, hides())]),
    "behind empty records": around(*[(0, b"")] * 7),
}


@pytest.mark.parametrize("where", LINKED)
def test_no_setting_that_names_the_file_of_a_picture_is_left(where):
    copy = xls_copy.safe_copy(LINKED[where])
    assert (copy.linked, copy.lost) == (1, 0) and len(copy.data) == len(LINKED[where])
    listed = b"".join(data for kind, data in old.records(copy.data) if kind in {0xEC, 0xED, MORE, 0x1066})
    assert b"\x05\xc1" not in listed and b"\x87\xc1" not in listed and hides()[:4] not in listed


BROKEN = {
    "a part that is too long": in_a_sheet(settings(LINK) + struct.pack("<HHI", 3, 0xF00A, 9)),
    "bytes that belong to nothing": in_a_sheet(settings(LINK) + b"1234567"),
    "more settings than there is room": in_a_sheet(struct.pack("<HHI", 0xFFF3, 0xF00B, 6) + bytes(6)),
    "a group that says it is none": in_a_sheet(struct.pack("<HHI", 0, 0xF004, len(settings(LINK))) + settings(LINK)),
    "a shape that says it is a group": in_a_sheet(struct.pack("<HHI", 15, 0xF00A, 0)),
    "groups in groups without end": in_a_sheet(b"".join(struct.pack("<HHI", 15, 0xF003, 8 * n) for n in range(99, -1, -1))),
    "a picture where none belongs": in_a_sheet(struct.pack("<HHI", 0x6E00, 0xF01E, 20) + bytes(20)),
    "a rest that is missing": around((0x99, b""), last=0x99),
    "a rest behind another record": around((0x99, b""), last=MORE),
    "a text that is cut": around(TEXT(10, 0), (MORE, b"\0abc"), last=MORE),
    "looks that are cut": around(TEXT(0, 16), (MORE, bytes(8)), last=MORE),
    "a text in a short record": around((0x1B6, bytes(12)), last=MORE),
    "an old picture that is too long": around(OBJECT, (0x7F, struct.pack("<HHI", 9, 1, 3)), (MORE, b"abcd"), last=MORE),
}


@pytest.mark.parametrize("what", BROKEN)
def test_a_drawing_that_does_not_add_up_is_taken_out(what):
    """Nobody can say how another program reads it."""
    copy = xls_copy.safe_copy(BROKEN[what])
    assert (copy.linked, copy.lost) == (0, 1) and len(copy.data) == len(BROKEN[what])
    assert not {0xEC, 0xED} & {kind for kind, _ in old.records(copy.data)}


@pytest.mark.parametrize("rows", [[VIEW], [VIEW, CHART, END, VIEW_END], [CHART, BLOCK, END], [CHART, BLOCK, CHART, END, BLOCK_END, END], [CHART]], ids=["a view", "a chart in a view", "a block", "a chart in a block", "a chart"])
def test_a_sheet_that_ends_in_the_middle_of_something_is_refused(rows):
    with pytest.raises(Unsupported, match="damaged"):
        xls_copy.safe_copy(in_a_sheet(*rows))


def test_sheets_that_lie_in_each_other_are_refused():
    """What is put right in one of them would change the other."""
    data = in_a_sheet()
    at = data.index(struct.pack("<H", old.SHEET))
    place, size = struct.unpack_from("<I", data, at + 4)[0], 4 + struct.unpack_from("<H", data, at + 2)[0]
    row = data[at : at + 4] + struct.pack("<I", place + size) + data[at + 8 : at + size]
    twice = data[:at] + row + row + data[at + size :]
    with pytest.raises(Unsupported, match="damaged"):
        xls_copy.safe_copy(twice)


def test_the_first_part_must_be_the_list_of_sheets():
    """LibreOffice would look for it further on, and read another one."""
    data = bytearray(old.stream_by_hand())
    for shape in (0x10, 0x20):
        data[6] = shape
        with pytest.raises(Unsupported, match="damaged"):
            xls_copy.safe_copy(bytes(data))


def stored(kind, content, elsewhere=0, name=0):
    """The list of pictures, with one picture in it."""
    blip = struct.pack("<HHI", kind << 4, 0xF01E, 17 + len(content)) + bytes(17) + content if content else b""
    one = struct.pack("<20xII", len(blip), 1) + struct.pack("<IBBBB", elsewhere, 0, name, 0, 0) + blip
    store = struct.pack("<HHI", 2, 0xF007, len(one)) + one
    store = struct.pack("<HHI", 0x1F, 0xF001, len(store)) + store
    return struct.pack("<HHI", 15, 0xF000, len(store)) + store


PNG, SVG = b"\x89PNG\r\n\x1a\n" + b"dots" * 40, b'<svg xmlns:xlink="http://www.w3.org/1999/xlink"><image xlink:href="file:///home/someone/private.png"/></svg>' + b" " * 90


def test_only_pictures_made_of_dots_reach_libreoffice():
    """It would open the files that a drawing in a text names, and start other programs for some kinds."""
    for kind, content in ((0x6E0, PNG), (0x46A, b"\xff\xd8\xff" + PNG), (0x6E4, b"II*\0" + PNG), (0x6E0, b"")):
        data = in_a_sheet(pictures=[stored(kind, content)])
        assert xls_copy.safe_copy(data) == xls_copy.Copy(data)
    for kind, content in ((0x6E0, SVG), (0x46A, SVG), (0x7A8, SVG), (0x3D4, SVG), (0x216, PNG), (0x6E0, b"%!PS-Adobe-3.0 EPSF-3.0\n" + PNG), (0x6E0, b"short")):
        copy = xls_copy.safe_copy(in_a_sheet(pictures=[stored(kind, content)]))
        assert (copy.covered, copy.lost) == (1, 0) and b"private" not in copy.data and b"%!PS" not in copy.data and b"short" not in copy.data
        assert (b"\x89PNG" in copy.data) == (content != b"short")
    copy = xls_copy.safe_copy(in_a_sheet(pictures=[stored(0x6E0, PNG, elsewhere=77)]))  # it could point into another picture
    assert copy.covered == 0 and struct.pack("<I", 77) not in copy.data and PNG in copy.data


def test_a_picture_inside_the_settings_is_taken_out():
    for key in (0xC104, 0xC186, 0x81C5):
        copy = xls_copy.safe_copy(in_a_sheet(settings((key, len(SVG)), more=SVG)))
        assert struct.pack("<H", key) not in copy.data and copy.lost == 0


def test_a_background_is_only_kept_as_dots():
    for shape, stays in ((9, True), (2, False), (14, False)):
        data = in_a_sheet((0xE9, struct.pack("<HHI", shape, 1, 4) + b"abcd"))
        assert (0xE9 in dict(old.records(xls_copy.safe_copy(data).data))) == stays


def test_a_picture_in_the_file_is_not_missed():
    """Excel also writes where it came from. And in a picture, any bytes can look like a setting."""
    assert xls_copy.safe_copy(in_a_sheet(settings((0x4104, 1), LINK))).linked == 0
    data = in_a_sheet(pictures=[stored(0x6E0, PNG + settings(LINK))])
    assert xls_copy.safe_copy(data).data == data
    blob = in_a_sheet(settings((0xC3A9, len(settings(LINK))), more=settings(LINK)))  # a copy of the shape for newer programs
    assert xls_copy.safe_copy(blob).data == blob


@needs_libreoffice
def test_ordinary_shapes_stay(workbook):
    def more(book, sheet):
        chart = book.add_chart({"type": "column"})
        chart.add_series({"values": "=Sheet1!$B$2:$B$3"})
        sheet.insert_chart("H2", chart)
        for n in range(150):  # so many that the drawing goes on behind texts
            sheet.insert_textbox(20 + 3 * n, 8, f"Box {n} " + "a text " * 9)
            sheet.write_comment(n, 5, f"Remark {n}")

    data = xls.Container(workbook(more=more).read_bytes()).read("workbook")
    assert xls_copy.safe_copy(data) == xls_copy.Copy(data)


@pytest.mark.parametrize("data", [
    in_a_sheet(*[settings(*[(0x0181, 7)] * 1300)] * 4000),
    in_a_sheet(*[(old.BOF, b"")] * 60),
    in_a_sheet(*[(0xEC, b"")] * 1_100_000),
], ids=["settings", "parts", "pieces"])
def test_a_hostile_drawing_takes_no_time(data):
    start = time.process_time()
    with pytest.raises(Unsupported, match="damaged"):
        xls_copy.safe_copy(data)
    assert time.process_time() - start < 20


def test_whole_rows_lose_their_look_when_there_are_too_many():
    """LibreOffice needs megabytes for each change."""
    row = lambda n, look: (0x208, struct.pack("<HHHH4xHH", n, 0, 1, 300, 0x180 if look else 0x100, look))  # noqa: E731
    few, many, one_look = (in_a_sheet(*rows) for rows in ([row(n, 17 * (n % 2)) for n in range(150)], [row(n, 17 * (n % 2)) for n in range(250)], [row(n, 17) for n in range(5000)]))
    assert xls_copy.safe_copy(few) == xls_copy.Copy(few) and xls_copy.safe_copy(one_look) == xls_copy.Copy(one_look)
    copy = xls_copy.safe_copy(many)
    assert copy.plain_rows and all(data[12] == 0 for kind, data in old.records(copy.data) if kind == 0x208)


@needs_libreoffice
def test_only_the_workbook_reaches_libreoffice(workbook, monkeypatch):
    """Not a second one for an older Excel, and not a Word file that somebody put into it."""
    source = workbook()
    streams = old.streams(source)
    more = {"Book": old.stream_by_hand(987654, version=0x601), "MBD0001/WordDocument": b"private" * 900, "_SX_DB_CUR/0001": b"\x0a\0\0\0" * 9}
    source.write_bytes(old.container({**streams, **more}))
    seen, convert = [], xls._convert
    monkeypatch.setattr(xls, "_convert", lambda data, folder: seen.append(data) or convert(data, folder))
    result = run(source)
    assert xls.Container(seen[0]).names == {"workbook", "_sx_db_cur", "_sx_db_cur/0001"} and cells(result)["D2"].value == "=C2-B2"


def test_names_in_the_container_are_compared_letter_by_letter():
    held = xls.Container(old.container({"Workbook": b"x", "_VBA_PROJECT_CUR/VBA/Maß": b"1", "_VBA_PROJECT_CUR/VBA/Mass": b"2", "Book/part": b"3"}))
    assert held.read("_vba_project_cur/VBA/MAß")[:1] == b"1" and held.read("WORKBOOK")[:1] == b"x"
    assert "book" in held and not held.has_stream("book")


@needs_libreoffice
@pytest.mark.parametrize("password", [b"\0\0", b"\x34\x12"])
def test_a_locked_structure_is_cleaned(workbook, password):
    """When it has a password, Excel encrypts the file too, and that is refused. Other programs may not. What is left of the password goes."""
    def lock(rows):
        at = next(n for n, (kind, _) in enumerate(rows) if kind == 0x3D)
        rows[at:at] = [(0x12, b"\1\0"), (0x13, password)]

    result = run(old.change(workbook(), lock))
    assert cells(result)["D2"].value == "=C2-B2" and not re.search(rb"(?i)password|hash|1234", parts(result.output)["xl/workbook.xml"])


# How a cell held it, and what it has to show now. A line ends with \\n in .xlsx.
ODD = ["one\r\ntwo", "one\rtwo", "\r\n", "a\x07b", "a\x0bb", "\x07", "a\ufffeb", "_x0041_ b", "_x000D_", "a_x005F_b", "_x005F_x0041_", "_xD83D_", "FOO_x00e9_BAR", "\U0001f600 \t \u00e9"]


@needs_libreoffice
@pytest.mark.parametrize("text", ODD, ids=ascii)
def test_an_odd_text_does_not_stop_the_file_and_shows_the_same(workbook, text):
    def edit(rows):  # in the list of texts and in what the formula showed
        stands = struct.pack("<HB", 7, 0) + b"PLACE00"
        found = [at for at, (_, data) in enumerate(rows) if stands in data]
        assert {rows[at][0] for at in found} == {0xFC, 0x207}
        for at in found:
            rows[at] = (rows[at][0], rows[at][1].replace(stands, struct.pack("<HB", len(wide) // 2, 1) + wide))

    wide = text.encode("utf-16-le")
    result = run(old.change(workbook([["Notes", 5100], ["PLACE00", "=A2"]]), edit), hide_details=False)
    held = {e.get("r"): e for e in sheet_xml(result).iter(f"{{{S}}}c")}
    strings = ["".join(e.itertext()) for e in etree.fromstring(parts(result.output)["xl/sharedStrings.xml"]).iter(f"{{{S}}}si")]
    value = held["A2"].findtext(f"{{{S}}}v")
    expected = re.sub("[\x07\ufffe]", "", text.replace("\r\n", "\n").replace("\r", "\n"))  # signs that nobody sees can cut a name in two, so they go
    assert unescape(strings[int(value)] if held["A2"].get("t") == "s" else value) == expected
    shown = held["B2"].findtext(f"{{{S}}}v")
    assert held["B2"].findtext(f"{{{S}}}f") == "A2" and (shown is None or unescape(shown) == expected)  # None: Excel works it out
    assert not says(result, "show something else")


CELL = b"\x44\0\0\1\xc0"  # B1
AREA = b"\x25\0\0\2\0\1\xc0\1\xc0"  # B1:B3
WRONG = {
    "an unknown function": b"\x1e\1\0\x41\xf0\x01",
    "a function of old macros": CELL + b"\x42\1\xb9\0",
    "labels in place of cells": b"\x18\x01" + bytes(4),
    "a sign that nobody knows": b"\x1e\1\0\x3f",
    "an error typed as an argument": CELL + b"\x1c\x17\x42\2\1\0",
}


@needs_libreoffice
@pytest.mark.parametrize("what", WRONG)
def test_a_formula_that_cannot_be_read_becomes_what_it_showed(workbook, what):
    source = old.change(workbook([["A", 5100], ["B", "=B1*2"], ["C", 3]]), lambda rows: old.formula(rows, 1, 1, WRONG[what], shown=4321))
    result = run(source, hide_details=False)
    assert cells(result)["B2"].value == 4321 and says(result, "1 formulas could not be read. What they showed is now a typed value: sheet 1, B2.")


def reads_deleted(form):
    """=ISERROR(#REF!)+7 in B2 and B3, in each way that a file can hold it."""
    wrap = lambda cell: cell + b"\x41\x03\0\x1e\x07\0\x03"  # noqa: E731
    gone = wrap(b"\x2a\0\0\0\0")

    def edit(rows):
        if form == "its sheet is gone":
            at, listed = next((n, data) for n, (kind, data) in enumerate(rows) if kind == 0x17)
            count, file = struct.unpack_from("<HH", listed)
            rows[at] = (0x17, struct.pack("<H", count + 1) + listed[2:] + struct.pack("<Hhh", file, -1, -1))
            code = wrap(b"\x3a" + struct.pack("<HHH", count, 0, 0xC001))
        else:
            code = gone if form == "one by one" else b"\1" + struct.pack("<HH", 1, 1)
        for row in (1, 2):
            old.formula(rows, row, 1, code, shown=8)
        if form in {"shared", "array"}:
            kind, spare = (0x4BC, 2) if form == "shared" else (0x221, 6)
            at = next(n for n, (k, data) in enumerate(rows) if k == 6 and struct.unpack_from("<HH", data) == (1, 1))
            rows.insert(at + 1, (kind, struct.pack("<HHBB", 1, 2, 1, 1) + bytes(spare) + struct.pack("<H", len(gone)) + gone))

    return edit


@needs_libreoffice
@pytest.mark.parametrize("form", ["one by one", "shared", "array", "its sheet is gone"])
def test_a_formula_that_reads_deleted_cells_stays(workbook, form):
    """LibreOffice 26 writes the same for what it cannot read, and that goes."""
    rows = [["A", 5100], ["B", "=B1*2"], ["C", "=B2+3" if form in {"one by one", "its sheet is gone"} else "=B2*2"], ["D", "=Later!B1"]]
    result = run(old.change(workbook(rows, more=lambda book, sheet: book.add_worksheet("Later")), reads_deleted(form)), hide_details=False)
    held = cells(result)["B2"].value
    assert "#REF!" in getattr(held, "text", held) and not says(result, "could not be read")


@needs_libreoffice
def test_a_cell_of_another_file_is_told(workbook):
    """Whether the formula or the name goes at once or later, it is counted."""
    rows = [["A", 5100], ["B", "=SUM('[Other costs.xlsx]Costs'!B2:B4)"], ["C", "=Rate*2"]]
    source = workbook(rows, more=lambda book, sheet: book.define_name("Rate", "='[Other costs.xlsx]Costs'!$B$2"))
    result = run(old.change(source, lambda rows: [old.formula(rows, 1, 1, shown=b"\2\0\x17\0\0\0\xff\xff"), old.formula(rows, 2, 1, shown=4321)]), hide_details=False)
    assert cells(result)["B2"].value == "#REF!" and cells(result)["B3"].value == 4321
    assert says(result, "is now a typed value") and says(result, "named values") and b"Rate" not in parts(result.output)["xl/workbook.xml"]


@needs_libreoffice
def test_an_end_of_a_line_that_a_formula_makes_is_no_difference(workbook):
    result = run(workbook([["A", '=A1&CHAR(13)&"b"'], ["B", '=A1&CHAR(13)&CHAR(10)&"b"'], ["C", '=A1&CHAR(10)&"b"']]), hide_details=False)
    assert not says(result, "show something else")


def with_rules(book, sheet):
    bold = book.add_format({"bold": True})
    sheet.conditional_format("B1:B2", {"type": "cell", "criteria": ">", "value": 5, "format": bold})
    sheet.conditional_format("C1:C2", {"type": "formula", "criteria": "=B1>4", "format": bold})
    sheet.data_validation("D1", {"validate": "custom", "value": "=B1>4"})
    book.define_name("Mine", "=Sheet1!$B$1*2")


UNREADABLE = struct.pack("<H", 6) + WRONG["labels in place of cells"]


def without_colour_formula(rows):
    at = [n for n, (kind, _) in enumerate(rows) if kind == 0x1B1][1]
    data = rows[at][1]
    rows[at] = (0x1B1, data[:2] + UNREADABLE[:2] + data[4 : len(data) - struct.unpack_from("<H", data, 2)[0]] + UNREADABLE[2:])


def without_input_formula(rows):  # behind four texts without letters
    patched(rows, 0x1BE, lambda data: data[:20] + UNREADABLE[:2] + bytes(2) + UNREADABLE[2:] + data[24 + struct.unpack_from("<H", data, 20)[0] :])


def without_name(rows):
    patched(rows, 0x18, lambda data: data[:4] + UNREADABLE[:2] + data[6 : 15 + data[3]] + UNREADABLE[2:])


def with_a_newer_rule(rows):
    """The way newer programs write a rule that Excel 2003 did not have."""
    at = next(n for n, (kind, _) in enumerate(rows) if kind == 0x1B0)
    rows.insert(at, (0x87A, bytes(40)))


@needs_libreoffice
@pytest.mark.parametrize("edit, left", [(without_colour_formula, (1, 1, 1)), (without_input_formula, (2, 0, 1)), (without_name, (2, 1, 0)), (with_a_newer_rule, (2, 1, 1))])
def test_a_rule_or_a_name_that_is_gone_is_counted(workbook, edit, left):
    result = run(old.change(workbook([["A", 5100], ["B", 6200]], more=with_rules), edit), hide_details=False)
    assert says(result, "1 rules for colours or for what may be typed, or named values, could not be read and are gone.")
    root, book = sheet_xml(result), etree.fromstring(parts(result.output)["xl/workbook.xml"])
    assert (len(list(root.iter(f"{{{S}}}cfRule"))), len(list(root.iter(f"{{{S}}}dataValidation"))), len(list(book.iter(f"{{{S}}}definedName")))) == left
    assert not empty_shells(root) and not empty_shells(book)


@needs_libreoffice
def test_rules_that_need_a_macro_are_counted(workbook):
    def more(book, sheet):
        sheet.conditional_format("C1:C2", {"type": "formula", "criteria": "=_xlfn.IFS(B1>1,2)>1", "format": book.add_format({"bold": True})})
        sheet.data_validation("D1", {"validate": "custom", "value": "=_xlfn.IFS(B1>1,2)>1"})
        book.define_name("Mine", "=_xlfn.IFS(Sheet1!$B$1>1,2)")

    def edit(rows):
        rows[:] = [(kind, data.replace(b"_xlfn.IFS", b"RateOfYou")) for kind, data in rows]

    result = run(old.change(workbook([["A", 5100], ["B", 6200]], more=more), edit), hide_details=False)
    counted = [int(line.split()[0]) for line in result.report.to_review if line.endswith("are gone.")]
    assert sum(counted) == 3
    root, book = sheet_xml(result), etree.fromstring(parts(result.output)["xl/workbook.xml"])
    assert not list(root.iter(f"{{{S}}}cfRule", f"{{{S}}}dataValidation")) and not empty_shells(root) and not empty_shells(book)


@needs_libreoffice
def test_two_rules_that_say_the_same_are_not_missed(workbook):
    """LibreOffice makes one of them, for both places. One that allows everything and says nothing is not written at all."""
    def more(book, sheet):
        for place in ("D1", "F5"):
            sheet.data_validation(place, {"validate": "whole", "criteria": "between", "minimum": 1, "maximum": 9})
            sheet.data_validation(place.replace("D", "E").replace("F", "G"), {"validate": "any"})

    def edit(rows):  # Excel notes the name of a function that is newer than the format
        at = next(n for n, (kind, _) in enumerate(rows) if kind == old.EOF)
        rows.insert(at, (0x18, struct.pack("<HBBH8xB", 1, 0, 9, 2, 0) + b"_xlfn.IFS\x1c\x1d"))

    assert not says(run(old.change(workbook(more=more), edit)), "are gone")


@needs_libreoffice
def test_formulas_the_way_excel_writes_them(workbook):
    signs = {
        "=SUM((B1:B3,C1:C2))": b"\x29\x13\0" + AREA + b"\x25\0\0\1\0\2\xc0\2\xc0\x10\x15\x42\1\4\0",
        "=SUM(A2:IV2)": b"\x25\1\0\1\0\0\xc0\xff\xc0\x19\x10\0\0",
        "=SUM(B1:B3 C1:C2)": b"\x29\x13\0" + AREA + b"\x25\0\0\1\0\2\xc0\2\xc0\x0f\x19\x10\0\0",
        "=ROUND(B1,)": CELL + b"\x16\x41\x1b\0",
        "=B1+NA()": CELL + b"\x1c\x2a\x03",
        '="é""~"': b"\x17\3\1" + 'é"~'.encode("utf-16-le"),
    }
    source = workbook([["A", 1, 2], ["B", 3, 4], ["C", 5], *[[None, None, None, "=B1*2"] for _ in signs]])

    def edit(rows):
        for n, code in enumerate(signs.values()):
            old.formula(rows, 3 + n, 3, code)

    now = cells(run(old.change(source, edit), hide_details=False))
    assert [meaning(now[f"D{4 + n}"].value) for n in range(len(signs))] == [meaning(formula) for formula in signs]


@needs_libreoffice
def test_a_what_if_table_stays_one(workbook):
    def table(held):
        name = "xl/worksheets/sheet1.xml"
        held[name] = held[name].replace(b'<c r="B4"><v>', b'<c r="B4"><f t="dataTable" ref="B4:C5" dt2D="1" dtr="1" r1="B1" r2="A1"/><v>')

    source = workbook([[2, 12, 1000], [], ["=C1*A1+B1", 1, 2], [3, 0, 0], [4, 0, 0]], inject=table)

    def edit(rows):  # the way Excel writes this record. LibreOffice puts the two cells elsewhere
        at = next(n for n, (kind, _) in enumerate(rows) if kind == 0x236)
        rows[at] = (0x236, struct.pack("<HHBB5H", 3, 4, 1, 2, 0x0C, 0, 1, 0, 0))

    formulas = [e for e in sheet_xml(run(old.change(source, edit), hide_details=False)).iter(f"{{{S}}}f")]
    tables = [dict(e.attrib) for e in formulas if e.get("t") == "dataTable"]
    assert tables == [{"t": "dataTable", "ref": "B4:C5", "dt2D": "1", "dtr": "1", "r1": "B1", "r2": "A1"}]
    assert [meaning(e.text) for e in formulas if e.text] == [meaning("C1*A1+B1")]  # and nothing that only LibreOffice knows


# --- nothing is left behind ----------------------------------------------------------------------------------


S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
KIND = "application/vnd.openxmlformats-officedocument.spreadsheetml"


def add_part(held, name, data, kind, owner=None, link=None, number=1):
    held[name] = data.encode()
    held["[Content_Types].xml"] = held["[Content_Types].xml"].replace(b"</Types>", f'<Override PartName="/{name}" ContentType="{KIND}.{kind}+xml"/></Types>'.encode())
    if owner:
        folder, base = owner.rsplit("/", 1)
        rels = f"{folder}/_rels/{base}.rels"
        empty = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        held[rels] = held.get(rels, empty).replace(b"</Relationships>", f'<Relationship Id="rId99{number}" Type="{R}/{link}" Target="/{name}"/></Relationships>'.encode())


def pivot(held):
    """A table that sums up two columns. Its copy of the source still has a client and an amount that no cell shows."""
    clients, amounts = ["Zentrix", "Vexalor Corp"], [100, 987654]
    shared = "".join(f'<s v="{v}"/>' for v in clients)
    fields = f'<cacheField name="Client" numFmtId="0"><sharedItems count="2">{shared}</sharedItems></cacheField><cacheField name="Amount" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="100" maxValue="987654"/></cacheField>'
    add_part(held, "xl/pivotCache/pivotCacheDefinition1.xml", f'<pivotCacheDefinition xmlns="{S}" xmlns:r="{R}" r:id="rId991" refreshedBy="Vexalor" recordCount="2"><cacheSource type="worksheet"><worksheetSource ref="A1:B3" sheet="Sheet1"/></cacheSource><cacheFields count="2">{fields}</cacheFields></pivotCacheDefinition>', "pivotCacheDefinition", "xl/workbook.xml", "pivotCacheDefinition")
    rows = "".join(f'<r><x v="{n}"/><n v="{v}"/></r>' for n, v in enumerate(amounts))
    add_part(held, "xl/pivotCache/pivotCacheRecords1.xml", f'<pivotCacheRecords xmlns="{S}" count="2">{rows}</pivotCacheRecords>', "pivotCacheRecords", "xl/pivotCache/pivotCacheDefinition1.xml", "pivotCacheRecords")
    items = '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items>'
    add_part(held, "xl/pivotTables/pivotTable1.xml", f'<pivotTableDefinition xmlns="{S}" name="Pivot" cacheId="7" dataCaption="Values"><location ref="E1:F4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0">{items}</pivotField><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Sum of Amount" fld="1"/></dataFields></pivotTableDefinition>', "pivotTable", "xl/worksheets/sheet1.xml", "pivotTable")
    add_part(held, "xl/other.xml", "<x/>", "other", "xl/pivotTables/pivotTable1.xml", "other")
    held["xl/pivotTables/_rels/pivotTable1.xml.rels"] = f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}/pivotCacheDefinition" Target="/xl/pivotCache/pivotCacheDefinition1.xml"/></Relationships>'.encode()
    held["xl/workbook.xml"] = held["xl/workbook.xml"].replace(b"</workbook>", b'<pivotCaches><pivotCache cacheId="7" r:id="rId991"/></pivotCaches></workbook>')


def patched(rows, kind, data):
    at = next(n for n, (k, _) in enumerate(rows) if k == kind)
    rows[at] = (kind, data(rows[at][1]))


def with_user_name(rows):
    patched(rows, 0x5C, lambda data: struct.pack("<HB", len(SECRET), 0) + SECRET.encode().ljust(109))


def with_client(book, sheet):
    book.set_properties({"author": SECRET, "company": SECRET, "title": SECRET, "comments": SECRET, "manager": SECRET})


def with_comment(book, sheet):
    sheet.write_comment("A1", SECRET, {"author": SECRET})


def with_hidden_sheet(book, sheet):
    other = book.add_worksheet("Kept")
    other.write("A1", SECRET)
    other.very_hidden()


def with_link(book, sheet):
    sheet.write_formula("F1", "='[Quill costs.xlsx]Costs'!B2")


def with_words(book, sheet):
    sheet.set_header(f"&C{SECRET}")
    sheet.data_validation("F1", {"validate": "list", "source": [SECRET, "Other"], "input_title": "Quill", "input_message": SECRET})
    sheet.write_url("F2", "https://quill-demo.example/x", string="our site", tip=SECRET)
    sheet.insert_textbox("G2", f"Text of {SECRET}")
    sheet.write("F3", 5, book.add_format({"num_format": f'0 "{SECRET}"'}))
    book.define_name("Quill_Rate", "=Sheet1!$B$2")
    chart = book.add_chart({"type": "column"})
    chart.add_series({"name": SECRET, "values": "=Sheet1!$B$2:$B$3"})
    chart.set_title({"name": f"Sales to {SECRET}"})
    sheet.insert_chart("J2", chart)


WIDE = SECRET.encode("utf-16-le")
# What is added to the .xlsx it is made from, to the records, to the streams beside them, and behind them all.
PLACES = {
    "author, company and title": (with_client, None, {}, b""),
    "the user who saved it last": (None, with_user_name, {}, b""),
    "a comment": (with_comment, None, {}, b""),
    "a sheet that Excel does not even list": (with_hidden_sheet, None, {}, b""),
    "a link to another file": (with_link, None, {}, b""),
    "headers, lists, links, formats, names and charts": (with_words, None, {}, b""),
    "deleted data that is still on the disk": (None, None, {}, SECRET.encode() + WIDE * 200),
    "an older version": (None, None, {"Revision Log": SECRET.encode() + WIDE, "User Names": WIDE}, b""),
    "a file inside the file": (None, None, {"MBD0001A2B3/Package": SECRET.encode() + WIDE, "MBD0001A2B3/\x01Ole10Native": WIDE}, b""),
    "the copy behind a pivot table": (None, None, {"_SX_DB_CUR/0001": SECRET.encode() + WIDE}, b""),
    "a macro": (None, None, {"_VBA_PROJECT_CUR/VBA/dir": SECRET.encode(), "_VBA_PROJECT_CUR/PROJECT": SECRET.encode() + WIDE}, b""),
    "a stream that nobody knows": (None, None, {"Quill Demo Ltd.": SECRET.encode()}, b""),
}


@needs_libreoffice
@pytest.mark.parametrize("place", PLACES)
def test_nothing_survives_in(workbook, place):
    more, edit, add, left_over = PLACES[place]
    source = workbook(more=more)
    if edit or add or left_over:
        old.change(source, edit, add, left_over)
    assert any(word in source.read_bytes() for word in (b"Quill", "Quill".encode("utf-16-le")))
    result = run(source, **KNOWN)
    assert not holds(result.output, "Quill")
    assert cells(result)["D2"].value == "=C2-B2"


@needs_libreoffice
def test_no_old_value_survives_behind_a_pivot_table(workbook):
    source = workbook([["Client", "Amount"], ["Zentrix", 100], ["Vexalor Corp", 987654]], inject=pivot)
    held = old.streams(source)
    behind = next(name for name in held if name.startswith("_sx_db_cur/"))
    assert b"Vexalor Corp" in held[behind]
    result = run(old.change(source, add={behind: held[behind].replace(b"Vexalor Corp", b"Harbo Foodsy")}), known_names=["Vexalor Corp | Vexalor", "Harbo Foodsy | Harbo", "Zentrix"])
    assert not [word for word in ("Vexalor", "Harbo", "987654", "Zentrix") if holds(result.output, word)]


@needs_libreoffice
def test_macros_are_taken_out_and_the_report_says_so(workbook):
    source = workbook()
    assert not says(run(source), "macros")
    result = run(old.change(source, add={"_VBA_PROJECT_CUR/VBA/dir": b"x", "_VBA_PROJECT_CUR/VBA/ThisWorkbook": b"x"}))
    assert says(result, "This workbook had macros. They were taken out") and "Macros" in result.report.hidden_parts
    assert not [name for name in parts(result.output) if "vba" in name.lower()]


@needs_libreoffice
def test_the_report_holds_no_original(workbook):
    source = old.change(workbook([["Client", "Amount"], [SECRET, 64200], ["Zentrix", "=B2*2"]], title="Quill 2024"), lambda rows: old.formula(rows, 2, 1, shown=5))
    text = run(source, **KNOWN).report.as_text()
    assert not [word for word in ("Quill", "64200", "Zentrix") if word in text]


@needs_libreoffice
def test_nothing_else_is_asked_or_opened(workbook, tmp_path):
    """A server on this computer that no file may call, and a file beside the workbook that it may not read.

    This says how LibreOffice behaves the way it is started here. It does not say that the settings are the reason:
    version 24.2 asks for nothing without them either, and no file is known that makes it. Whether LibreOffice
    takes the settings is what test_libreoffice_takes_every_setting looks at.
    """
    asked = []

    class Server(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            asked.append(self.path)
            self.send_error(404)

        do_HEAD = do_OPTIONS = do_PROPFIND = do_GET

        def log_message(self, *args):
            pass

    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Server)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    place = f"http://127.0.0.1:{server.server_port}"
    (tmp_path / "beside.csv").write_text("Vexalor,2\n", encoding="utf-8")
    beside = (tmp_path / "beside.csv").as_uri().replace("beside.csv", "[beside.csv]beside")

    def more(book, sheet):
        for n, formula in enumerate([f'=_xlfn.WEBSERVICE("{place}/a")', f"='{place}/[b.xls]Sheet1'!A1", f"=INDIRECT(\"'{place}/[c.xls]Sheet1'!A1\")", f"='{beside}'!A1", f"=INDIRECT(\"'{beside}'!A1\")"]):
            sheet.write_formula(n, 7, formula)
        sheet.write_url("I1", f"{place}/d")

    try:
        result = run(workbook(more=more), hide_details=False)
    finally:
        server.shutdown()
        server.server_close()
    assert not asked and not holds(result.output, "Vexalor")


@needs_libreoffice
def test_libreoffice_takes_every_setting(tmp_path, monkeypatch):
    """When it ends, it writes down the settings that it knows, and forgets the others. One with a wrong name would do nothing, and nobody would notice."""
    monkeypatch.setattr(xls, "_SETTINGS", (*xls._SETTINGS, ("Office.Common/Security/Scripting", "NoSuchSetting", "true")))
    xls._convert(old.by_hand(), tmp_path)
    kept = (tmp_path / "profile" / "user" / "registrymodifications.xcu").read_text(encoding="utf-8")
    taken = {(path, name, value) for path, name, value in re.findall(r'<item oor:path="/org\.openoffice\.([^"]+)"><prop oor:name="(\w+)"[^>]*><value>([^<]*)</value>', kept)}
    assert "NoSuchSetting" not in kept and set(xls._SETTINGS[:-1]) <= taken


@pytest.fixture
def private(tmp_path, monkeypatch):
    """The place for temporary files, empty before each test."""
    place = tmp_path / "temporary files"
    place.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(place))
    return place


@needs_libreoffice
def test_no_copy_stays_on_the_disk(workbook, private, monkeypatch):
    source = workbook([["Client"], [SECRET]])
    run(source, **KNOWN)
    assert not list(private.iterdir())
    monkeypatch.setattr(xls.sheet, "run", lambda *args: 1 / 0)
    with pytest.raises(Unsupported):
        run(source)
    assert not list(private.iterdir())


# --- LibreOffice itself --------------------------------------------------------------------------------------


@needs_libreoffice
def test_the_same_file_gives_the_same_result_also_at_the_same_time(workbook, tmp_path):
    def more(book, sheet):
        sheet.write_formula("F1", "=NOW()")
        sheet.insert_textbox("F3", "Notes")
        for kind in ("column", "line"):
            chart = book.add_chart({"type": kind})
            chart.add_series({"values": "=Sheet1!$B$2:$B$3"})
            sheet.insert_chart("J2", chart)

    source = workbook([["Client", "Budget", "Actual", "Gap"], ["Zentrix", 5100, 6200, "=C2-B2"], ["Harbo", 7300, 7900, "=C3-B3"]], more=more)
    folder = tmp_path / "Été à venir"
    folder.mkdir()
    copy = shutil.copy(source, folder / "coûts & budget 2024.xls")
    jobs = [(source, tmp_path / "a.xlsx"), (copy, folder / "coûts propres.xlsx"), (source, tmp_path / "c.xlsx")]
    with ThreadPoolExecutor(2) as pool:
        first, *others = [result.output.read_bytes() for result in pool.map(lambda job: anonymize(*job, **OPTIONS), jobs)]
    assert all(other == first for other in others)


@needs_libreoffice
def test_the_command(workbook, tmp_path, capsys):
    source, out = workbook([["Client"], [SECRET]]), tmp_path / "out"
    out.mkdir()
    before = source.read_bytes()
    command = [str(source), "-o", str(out), "--no-models", "--name", "Quill Demo Ltd. | Quill"]
    assert main(command) == 0 and main(command) == 0  # the second time over its own result
    assert sorted(path.name for path in out.iterdir()) == ["document-anonymized.report.json", "document-anonymized.report.md", "document-anonymized.xlsx"]
    assert source.read_bytes() == before
    assert main([str(source), "-o", str(tmp_path / "clean.xls"), "--no-models"]) == 1 and "must end in .xlsx" in capsys.readouterr().err


def test_without_libreoffice_the_message_says_what_to_do(tmp_path, monkeypatch):
    (tmp_path / "in.xls").write_bytes(old.by_hand())
    monkeypatch.setattr(xls.shutil, "which", lambda name, path=None: None)
    monkeypatch.setattr(xls, "_ON_A_MAC", str(tmp_path / "nothing"))
    with pytest.raises(Unsupported, match="need LibreOffice, and it is not installed. Get it from libreoffice.org"):
        run(tmp_path / "in.xls")
    assert sorted(path.name for path in tmp_path.iterdir()) == ["in.xls"]


def pretend(tmp_path, monkeypatch, script):
    """Another program in the place of LibreOffice."""
    program = tmp_path / "soffice"
    program.write_text(f"#!/bin/sh\n{script}\n", encoding="utf-8")
    program.chmod(0o755)
    monkeypatch.setattr(xls.shutil, "which", lambda name, path=None: str(program))
    (tmp_path / "in.xls").write_bytes(old.by_hand(5100))
    return tmp_path / "in.xls"


def test_it_is_stopped_when_it_takes_too_long(tmp_path, private, monkeypatch):
    source = pretend(tmp_path, monkeypatch, "sleep 3000 & sleep 3000")
    monkeypatch.setattr(xls, "TIMEOUT", 1)
    with pytest.raises(Unsupported, match="did not finish"):
        run(source)  # it only comes back when both of them have ended
    assert not list(private.iterdir()) and not (tmp_path / "out.xlsx").exists()


def ended(number):
    state = subprocess.run(["ps", "-o", "stat=", "-p", str(number)], capture_output=True, text=True).stdout.strip()
    return not state or state.startswith("Z")


@pytest.mark.parametrize("name", ["SIGTERM", "SIGHUP"])
def test_a_command_that_is_stopped_leaves_nothing(tmp_path, private, name):
    """Somebody closes the window, or the computer shuts down, while a program in the place of LibreOffice is at work."""
    programs, started = tmp_path / "programs", tmp_path / "started"
    programs.mkdir()
    (programs / "soffice").write_text(f'#!/bin/sh\nsleep 3000 &\necho $$ $! > "{started}.new"\nmv "{started}.new" "{started}"\nsleep 3000\n', encoding="utf-8")
    (programs / "soffice").chmod(0o755)
    (tmp_path / "in.xls").write_bytes(old.by_hand())
    env = {**os.environ, "PATH": f"{programs}{os.pathsep}{os.environ['PATH']}", "TMPDIR": str(private), "PYTHONPATH": str(Path(anonymizit.__file__).parents[1])}
    out = tmp_path / "out"
    process = subprocess.Popen([sys.executable, "-m", "anonymizit.cli", str(tmp_path / "in.xls"), "-o", f"{out}/", "--no-models"], env=env)
    try:
        until = time.monotonic() + 60
        while not started.exists() and time.monotonic() < until:
            time.sleep(0.05)
        assert list(private.rglob("in.xls"))
        process.send_signal(getattr(signal, name))
        assert process.wait(30) == 128 + getattr(signal, name)
    finally:
        process.kill()
    assert not list(private.iterdir()) and not list(out.iterdir())
    assert all(ended(number) for number in started.read_text().split())


def test_only_a_folder_with_a_whole_path_is_searched_for_libreoffice(tmp_path, monkeypatch):
    """"." in PATH is the folder that somebody happens to stand in."""
    for folder in ("here", "programs"):
        (tmp_path / folder).mkdir()
        (tmp_path / folder / "soffice").write_text(f'#!/bin/sh\ntouch "{tmp_path}/{folder}.ran"\nexit 1\n', encoding="utf-8")
        (tmp_path / folder / "soffice").chmod(0o755)
    (tmp_path / "in.xls").write_bytes(old.by_hand())
    monkeypatch.chdir(tmp_path / "here")
    monkeypatch.setenv("PATH", os.pathsep.join([".", "", str(tmp_path / "programs"), "/usr/bin", "/bin"]))
    with pytest.raises(Unsupported, match="LibreOffice cannot read this file"):
        run(tmp_path / "in.xls")
    assert (tmp_path / "programs.ran").exists() and not (tmp_path / "here.ran").exists()


@pytest.mark.parametrize("script", ["exit 1", "exit 0", 'while [ "$1" != "--outdir" ]; do shift; done; mkdir -p "$2"; echo no zip > "$2/in.xlsx"'])
def test_a_failure_of_libreoffice_is_a_refusal(tmp_path, private, monkeypatch, script):
    with pytest.raises(Unsupported):
        run(pretend(tmp_path, monkeypatch, script))
    assert not list(private.iterdir()) and not (tmp_path / "out.xlsx").exists()


@pytest.mark.parametrize("wrong", [5200, "5100", None])
def test_a_cell_that_comes_out_different_stops_the_file(tmp_path, monkeypatch, wrong):
    """The old file has one number, 5100. The new one is written by a program that got it wrong."""
    book = xlsxwriter.Workbook(tmp_path / "other.xlsx")
    book.add_worksheet("Sheet").write(0, 0, wrong)
    book.close()
    source = pretend(tmp_path, monkeypatch, f'while [ "$1" != "--outdir" ]; do shift; done; mkdir -p "$2"; cp "{tmp_path}/other.xlsx" "$2/in.xlsx"')
    with pytest.raises(Unsupported, match="LibreOffice reads other cells in this file than it holds"):
        run(source)


def test_macros_are_switched_off(tmp_path, private, monkeypatch):
    source = pretend(tmp_path, monkeypatch, f'cp profile/user/registrymodifications.xcu "{tmp_path}/settings"; exit 1')
    with pytest.raises(Unsupported):
        run(source)
    settings = dict(re.findall(r'oor:name="(\w+)"[^>]*><value>(\w+)', (tmp_path / "settings").read_text(encoding="utf-8")))
    assert settings["DisableMacrosExecution"] == "true" and settings["Load"] == settings["Executable"] == "false" and settings["Link"] == "2"


# --- files that are refused ----------------------------------------------------------------------------------


REFUSED = {
    "a password": (old.by_hand(before_sheet=[(0x2F, bytes(54))]), "protected by a password"),
    "a password of a newer Excel": (old.container({"EncryptedPackage": b"x", "EncryptionInfo": b"x"}), "protected by a password"),
    "Excel 95": (old.by_hand(version=0x500, name="Book"), "Excel 95 or older"),
    "Excel 95 under the newer name": (old.by_hand(version=0x500), "Excel 95 or older"),
    "Excel 4": (b"\x09\x04\6\0\0\0\x10\0\0\0\x0a\0\0\0", "Excel 95 or older"),
    "a macro sheet": (old.by_hand(kind=1), "macro sheet of Excel 4"),
    "a Word file": (old.container({"WordDocument": b"x"}), "not an Excel workbook"),
    "a web page": (b"\xef\xbb\xbf\r\n<html><table><tr><td>5100</td></tr></table></html>", "a web page or an XML file"),
    "an XML file": ('<?xml version="1.0"?><Workbook/>'.encode("utf-16"), "a web page or an XML file"),
    "a plain list": (b"Client,Amount\nZentrix,5100\n", "not an Excel workbook"),
    "an empty file": (b"", "not an Excel workbook"),
    "a formula that fills a whole sheet": (
        old.by_hand(rows=[(6, struct.pack("<HHHd6xH", 0, 1, 0, 1, 5) + b"\1\0\0\1\0"), (0x221, struct.pack("<HHBBHIH", 0, 65535, 1, 255, 0, 0, 3) + b"\x1e\1\0")]),
        "fill more than 1,000,000 cells",
    ),
    "links over a whole sheet": (old.by_hand(rows=[(0x1B8, struct.pack("<4H24x", 0, 65535, 0, 255))]), "fill more than 1,000,000 cells"),
    "two workbooks": (old.container({"Workbook": old.stream_by_hand(), "WORKBOOK": b"x"}), "damaged"),
    "half a file": (old.by_hand()[:2000], "damaged"),
    "only the first bytes": (old.by_hand()[:60], "damaged"),
    "a zip that is no workbook": (b"PK\3\4" + bytes(100), "cannot be opened"),
}


@pytest.mark.parametrize("what", REFUSED)
def test_refused_with_a_reason(tmp_path, monkeypatch, what):
    data, message = REFUSED[what]
    source = pretend(tmp_path, monkeypatch, f"touch '{tmp_path}/started'")
    source.write_bytes(data)
    with pytest.raises(Unsupported, match=message):
        run(source)
    assert not (tmp_path / "started").exists() and not (tmp_path / "out.xlsx").exists()


def test_a_macro_sheet_that_says_it_is_an_ordinary_one(tmp_path):
    for inside in (lambda rows: rows.__setitem__(3, (old.BOF, rows[3][1][:2] + b"\x40" + rows[3][1][3:])), lambda rows: rows.insert(4, (0x81, b"\x10\0"))):
        (tmp_path / "in.xls").write_bytes(old.by_hand())
        with pytest.raises(Unsupported, match="macro"):
            run(old.change(tmp_path / "in.xls", inside))


def test_a_file_that_points_in_circles_is_refused(tmp_path):
    data = bytearray(old.by_hand())
    table = 512 * (struct.unpack_from("<I", data, 76)[0] + 1)
    struct.pack_into("<I", data, table + 4, 0)  # the second piece of the workbook is followed by the first one again
    (tmp_path / "in.xls").write_bytes(data)
    with pytest.raises(Unsupported, match="damaged"):
        run(tmp_path / "in.xls")


def small_files_that_ask_for_much():
    """Each one names the same thing again and again, or puts folders into folders."""
    data, page = with_a_longer_table(old.by_hand())
    first = struct.unpack_from("<I", data, 512 * (page + 1))[0]
    struct.pack_into("<127I", data, 512 * (page + 1), *[first] * 127)
    struct.pack_into("<I", data, 44, 127)
    yield "the same table", bytes(data)
    yield "folders in folders", old.container({"Workbook": b"x", "/".join("abcdefghijklmnopqrstuvwxyz"): b"x"})
    begin = struct.pack("<HHHHHHII", old.BOF, 16, 0x600, 0x10, 0x0DBB, 0x07CC, 0, 6)
    sheet = begin + struct.pack("<HHHHHd", 0x203, 14, 0, 0, 0, 5100) * 20 + struct.pack("<HH", old.EOF, 0)
    head = begin[:6] + b"\5\0" + begin[8:]
    named = struct.pack("<HHIBBBB", old.SHEET, 13, len(head) + 400 * 17 + 4, 0, 0, 5, 0) + b"Sheet"
    yield "the same sheet", old.container({"Workbook": head + named * 400 + struct.pack("<HH", old.EOF, 0) + sheet})
    inside = struct.pack("<HH", 0x3C, len(sheet)) + sheet
    listed = lambda place: struct.pack("<HHIBBBB", old.SHEET, 13, place, 0, 0, 5, 0) + b"Sheet"  # noqa: E731
    place = len(head) + 20 * 17 + 4
    many = b"".join(begin + struct.pack("<HH", 0x3C, 8000) for _ in range(20))
    yield "sheets in sheets", old.container({"Workbook": head + b"".join(listed(place + 24 * n) for n in range(20)) + struct.pack("<HH", old.EOF, 0) + many + inside * 400})
    yield "a text without end", old.by_hand(rows=[(6, struct.pack("<HHH6xH6xH", 0, 1, 0, 0xFFFF, 0)), (0x207, b"\1\0\0a"), *[(0x3C, b"\0" + b"a" * 8000)] * 5])


@pytest.mark.parametrize("name", ["the same table", "folders in folders", "the same sheet", "sheets in sheets", "a text without end"])
def test_a_small_file_does_not_fill_the_memory(name):
    with pytest.raises(Unsupported, match="damaged"):
        xls_read.read_book(xls.Container(dict(small_files_that_ask_for_much())[name]))


def test_a_long_list_of_sheets_takes_no_time():
    data = old.by_hand(before_sheet=[(0x17, b"\0\0"), *[(0x3C, b"abcdef")] * 300_000])
    start = time.process_time()
    xls_read.read_book(xls.Container(data))
    assert time.process_time() - start < 20


@needs_libreoffice
def test_a_deleted_cell_and_another_file_in_one_formula(workbook):
    def edit(rows):
        code = next(data[22:] for kind, data in rows if kind == 6 and struct.unpack_from("<HH", data) == (1, 1))
        old.formula(rows, 1, 1, code + b"\x2a\0\0\0\0\x41\x03\0\x03", shown=4322)

    result = run(old.change(workbook([["A", 5100], ["B", "='[Other costs.xlsx]Costs'!B2"]]), edit), hide_details=False)
    assert cells(result)["B2"].value == 4322 and says(result, "is now a typed value")


@needs_libreoffice
def test_a_name_that_is_deleted_on_another_sheet_only(workbook):
    def more(book, sheet):
        book.add_worksheet("Later")
        book.define_name("Sheet1!Rate", "='[Other costs.xlsx]Costs'!$B$2")
        book.define_name("Later!Rate", "=Sheet1!$B$1")

    def edit(rows):
        at, data = next((n, data) for n, (kind, data) in enumerate(rows) if kind == 0x18 and b"Rate" in data and data[8] == 2)
        rows[at] = (0x18, data[:4] + b"\5\0" + data[6:19] + b"\x2a\0\0\0\0")
        old.formula(rows, 1, 1, shown=4321)

    result = run(old.change(workbook([["A", 5100], ["B", "=Rate*2"]], more=more), edit), hide_details=False)
    assert cells(result)["B2"].value == 4321 and says(result, "is now a typed value")


def with_a_longer_table(data):
    """A file of more than 7 MB has a second page that says where its table of sectors lies. Here all of it stands on that page."""
    data = bytearray(data)
    page = (len(data) - 512) // 512
    data += data[76 : 76 + 109 * 4].ljust(508, b"\xff") + struct.pack("<I", 0xFFFFFFFE)
    data[76 : 76 + 109 * 4] = b"\xff" * (109 * 4)
    struct.pack_into("<II", data, 68, page, 1)
    return data, page


def test_a_large_container_can_be_written():
    """Above 7 MB and again above 15 MB it needs more pages for its table."""
    for size in (6_900_000, 7_200_000, 16_000_000):
        tree = {"Workbook": bytes(range(251)) * (size // 251), "_SX_DB_CUR": {"0001": b"x"}}
        data = cfb.write(tree)
        assert cfb.read(data) == tree and xls.Container(data).read("workbook") == tree["Workbook"]


def test_the_container_of_a_large_file_is_read(tmp_path):
    data, page = with_a_longer_table(old.by_hand(5100))
    assert xls.Container(bytes(data)).read("Workbook") == xls.Container(old.by_hand(5100)).read("Workbook")
    struct.pack_into("<I", data, 512 * (page + 1) + 508, page)  # the page is followed by itself
    with pytest.raises(Unsupported, match="damaged"):
        xls.Container(bytes(data))


@pytest.mark.parametrize("at, value", [(30, 7), (44, 5), (48, 1 << 20)], ids=["the size of a sector", "the length of the table", "the place of the folder"])
def test_a_container_with_a_wrong_number_is_refused(at, value):
    data = bytearray(old.by_hand())
    struct.pack_into("<H" if at == 30 else "<I", data, at, value)
    with pytest.raises(Unsupported, match="damaged"):
        xls.Container(bytes(data))


def test_a_workbook_that_is_cut_is_refused(tmp_path):
    (tmp_path / "in.xls").write_bytes(old.by_hand())
    with pytest.raises(Unsupported, match="damaged"):
        run(old.change(tmp_path / "in.xls", lambda rows: rows.pop()))


def test_an_xlsx_with_the_wrong_name_is_read_as_one(tmp_path):
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    book.add_worksheet().write_column("A1", ["Client", SECRET])
    book.close()
    (tmp_path / "in.xlsx").rename(tmp_path / "in.xls")
    result = run(tmp_path / "in.xls", **KNOWN)
    assert cells(result)["A2"].value == "COMPANY_1" and any("it is an .xlsx file" in line for line in result.report.checked)


def test_a_long_list_of_texts_is_read_across_its_pieces():
    """Excel cuts the list of all texts anywhere, also inside one, and then goes on with one byte or two for each letter."""
    from anonymizit.engines.xls_read import _Texts

    first = struct.pack("<II", 4, 4) + struct.pack("<HB", 5, 0) + b"Quill" + struct.pack("<HBH", 4, 9, 1) + "Été".encode("utf-16-le")
    second = b"\0s" + bytes(4) + struct.pack("<HBI", 3, 4, 3) + b"abc" + b"\1"
    third = b"\2\3" + struct.pack("<HB", 0, 0)
    assert _Texts([first, second, third]).all() == ["Quill", "Étés", "abc", ""]
    sign = "\U0001f600".encode("utf-16-le")
    assert _Texts([struct.pack("<IIHB", 1, 1, 2, 1) + sign[:2], b"\1" + sign[2:]]).all() == ["\U0001f600"]
