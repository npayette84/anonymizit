"""Workbooks with macros: the code still works, and nothing in it says who wrote it, for whom or how much. All of it is invented.

Results are read with olefile and with the code in projects.py, not with the code that wrote them.
"""

import html
import io
import random
import re
import shutil
import struct
import subprocess
import time
import zipfile
from decimal import Decimal

import openpyxl
import pivot_files
import projects
import pytest

from anonymizit import Settings, Unsupported, anonymize
from anonymizit.cli import main
from anonymizit.engines import cfb, vba, vba_clean, vba_code, vba_order
from anonymizit.errors import LeakFound
from anonymizit.finders import Finder, names
from anonymizit.report import Report

OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
KNOWN = ["Quill Demo Ltd. | Quill Demo | Quill", "Boreal Freight Demo Inc. | Boreal Freight | Boreal", "person: Odile Vasseur"]
ROWS = [["Client", "Amount", "Rate"], ["Boreal Freight", 520000, 0.15], ["Quill Demo", 6200, 0.2], ["Zentrix Corp", 7300, 0.25]]
SUB = "Option Explicit\nSub Update()\n    {}\nEnd Sub\n"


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


def link(held, owner, name, data, kind, link_type):
    """One more part, and the pointer to it."""
    held[name] = data
    held["[Content_Types].xml"] = held["[Content_Types].xml"].replace(b"</Types>", f'<Override PartName="/{name}" ContentType="{kind}"/></Types>'.encode())
    folder, _, base = owner.rpartition("/")
    rels = f"{folder}/_rels/{base}.rels".lstrip("/")
    empty = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    held[rels] = held.get(rels, empty).replace(b"</Relationships>", f'<Relationship Id="rId990" Type="{link_type}" Target="/{name}"/></Relationships>'.encode())


class Out:
    def __init__(self, result):
        self.path, self.report = result.output, result.report.as_text()
        self.parts = parts(self.path)
        self.modules = projects.code(self.path) if "xl/vbaProject.bin" in self.parts else {}
        self.code = "\n".join(self.modules.values())
        self.xml = "\n".join(d.decode("utf-8", "ignore") for n, d in self.parts.items() if n.endswith((".xml", ".rels", ".vml")) and "theme" not in n)

    def cell(self, place, sheet=0):
        return openpyxl.load_workbook(self.path, keep_vba=False).worksheets[sheet][place].value


@pytest.fixture
def go(tmp_path):
    def run(code, rows=None, *, more=None, change=None, sheets=("Sheet1",), modules=None, built=None, out="out.xlsm", known=KNOWN, find_names=False, **options):
        """One module with this code. A single line is put into a macro of its own."""
        text = code if "\n" in code else SUB.format(code)
        held = {"ThisWorkbook": "", **{f"Sheet{i}": "" for i in range(1, len(sheets) + 1)}, "Module1": text, **(modules or {})}
        path = projects.workbook(tmp_path / "in.xlsm", rows or ROWS, projects.project(held, **(built or {})), more, sheets)
        if change:
            rebuilt(path, change)
        return Out(anonymize(path, tmp_path / out, known_names=known, find_names=find_names, ocr=False, **options))

    return run


def line(out, module="Module1"):
    """The one line that a short test is about."""
    return out.modules[module].split("\n")[3].strip()


# --- the file format ------------------------------------------------------------------------------------------------


@pytest.mark.parametrize("size", [0, 1, 2, 3, 63, 64, 65, 3600, 4095, 4096, 4097, 9000, 70000])
def test_compression_goes_both_ways(size):
    chance = random.Random(size)
    words = b"Sub Update()\r\n    Range(\"A1\").Value = 5\r\nEnd Sub\r\n" * 2000
    for data in (words[:size], bytes(size), bytes(chance.randrange(256) for _ in range(size))):
        packed = vba.compress(data)
        assert vba.decompress(packed).rstrip(b"\n") == data.rstrip(b"\n")  # a full piece that got longer is filled up
        assert projects.unpacked(packed).rstrip(b"\n") == data.rstrip(b"\n")
        assert vba.decompress(projects.packed(data)).rstrip(b"\n") == data.rstrip(b"\n")


@pytest.mark.parametrize("sizes", [[], [0], [1], [63, 64, 65], [4095], [4096], [4097], [10] * 7, [4095, 4096, 5, 0, 100_000], [600] * 60, [9000] * 40])
def test_compound_files_go_both_ways(sizes):
    import olefile

    data = {f"stream {i}": bytes([i % 251 + 1]) * size for i, size in enumerate(sizes)}
    tree = {**data, "folder": {**data, "inside": dict(data)}}
    written = cfb.write(tree)
    assert cfb.read(written) == tree
    ole = olefile.OleFileIO(io.BytesIO(written), raise_defects=olefile.DEFECT_INCORRECT)
    assert {name[0]: ole.openstream(name).read() for name in ole.listdir() if len(name) == 1} == data
    assert cfb.read(projects.compound(tree, b"left over")) == tree
    assert b"left over" not in cfb.write(cfb.read(projects.compound(tree, b"left over")))


def test_the_settings_of_the_project_say_that_nothing_is_protected():
    """The format scrambles them. This takes them apart the way its description says."""
    project = vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, "")])
    text = cfb.read(vba.write(project))["PROJECT"].decode()

    def opened(key):
        data = bytes.fromhex(re.search(rf'{key}="(\w+)"', text)[1])
        sign, plain = data[0], data[0] ^ data[2]
        assert data[0] ^ data[1] == 2 and plain == sum(re.search(r'ID="(.*)"', text)[1].encode()) % 256
        out, last, before = [], data[2], data[1]
        for byte in data[3:]:
            plain = byte ^ (before + plain) % 256
            out.append(plain)
            last, before = byte, last
        return bytes(out[(sign & 6) // 2 :])

    assert (opened("CMG"), opened("DPB"), opened("GC")) == (b"\4\0\0\0\0\0\0\0", b"\1\0\0\0\0", b"\1\0\0\0\xff")


# --- what stands behind the code ------------------------------------------------------------------------------------------


def test_nothing_of_the_old_project_is_in_the_new_one(go):
    """Compiled code, copies of it, protection, places of windows and deleted sectors."""
    planted = b"Odile Vasseur hunter2 648123 "
    out = go("MsgBox 1", built={"planted": planted})
    held = projects.streams(out.path)
    assert set(held) == {"PROJECT", "PROJECTwm", "VBA/dir", "VBA/_VBA_PROJECT", "VBA/ThisWorkbook", "VBA/Sheet1", "VBA/Module1"}
    assert held["VBA/_VBA_PROJECT"] == bytes.fromhex("cc61ffff000000")
    for data in [out.parts["xl/vbaProject.bin"], projects.unpacked(held["VBA/dir"]), *held.values()]:
        for value in (b"Odile", b"hunter2", b"648123", b"12345678-ABCD", b"FFFD0123", b"26, 26", b"Workspace"):
            assert value not in data and value.decode().encode("utf-16-le") not in data


@pytest.mark.parametrize("built", [
    {"description": "Tool of Quill Demo"}, {"help_file": "C:\\Users\\ovasseur\\help.chm"}, {"name": "QuillTools"}, {"constants": "QUILL_DEMO = 1"},
    {"references": ["*\\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\\Users\\ovasseur\\EXCEL.EXE#Quill"]},
    {"references": ["*\\G{12345678-0000-0000-C000-000000000046}#1.9#0#C:\\Quill\\quill.dll#Quill Library"]},
    {"others": ["*\\CC:\\Users\\ovasseur\\quill.xlam"]},
])
def test_descriptions_paths_and_libraries(go, built):
    out = go("MsgBox 1", built=built)
    held = projects.streams(out.path)
    everything = projects.unpacked(held["VBA/dir"]) + held["PROJECT"]
    for value in ("quill", "ovasseur"):
        assert value.encode() not in everything.lower() and value.encode("utf-16-le") not in everything.lower()


def test_libraries_of_everybody_stay_and_others_are_reported(go):
    excel, own = "{00020813-0000-0000-C000-000000000046}", "{12345678-0000-0000-C000-000000000046}"
    out = go("MsgBox 1", built={"references": [projects.VBA_LIBRARY, f"*\\G{excel}#1.9#0#D:\\x\\EXCEL.EXE#x", f"*\\G{own}#1.0#0#D:\\y.dll#y"], "others": ["*\\CD:\\z.xlam"]})
    listed = projects.unpacked(projects.streams(out.path)["VBA/dir"]).decode("latin-1")
    assert excel in listed and "D:\\" not in listed and own not in listed
    assert "2 references" in out.report


def test_comments_go(go):
    out = go("' Odile Vasseur made this\nSub A() ' for Quill\nx = 1: Rem pays 648123\nREM old\n' goes on _\n  Odile\nMsgBox \"it's\" ' hunter2\nEnd Sub\n")
    assert out.modules["Module1"].split("\n", 1)[1] == "\nSub A()\nx = 1:\n\n\n\nMsgBox \"it's\"\nEnd Sub\n"


@pytest.mark.parametrize("attribute", ['Attribute Update.VB_Description = "Macro of Odile Vasseur"', 'Attribute VB_Description = "for Quill"', 'Attribute x.VB_VarDescription = "648123"', 'Attribute VB_Ext_KEY = "Quill", "648123"'])
def test_descriptions_of_macros(go, attribute):
    out = go(f"Dim x\nSub Update()\n{attribute}\nAttribute Update.VB_ProcData.VB_Invoke_Func = \"k\\n14\"\nEnd Sub\n")
    assert not re.search("Odile|Quill|648123", out.code) and 'VB_Invoke_Func = "k\\n14"' in out.code


# --- names in the code --------------------------------------------------------------------------------------------------------


@pytest.mark.parametrize("text", [
    'MsgBox "Report for Boreal Freight"', 'MsgBox "BOREAL FREIGHT"', 'x = "Bor" & "eal"', 'x = "Bor" & vbNullString & "eal"', 'x = Chr(66) & Chr$(111) & ChrW(114) & "eal"', 'x = Array("Bor", "eal")', 'x = Array(66, 111, 114, 101, 97, 108)',
    'x = StrReverse("laeroB")', 'x = "Hello ""Boreal"""', 'x = "BorealImport failed"', 'x = "tbl_boreal"', 'x = "borealtotal"', 'x = "SELECT * FROM BorealClients"', "x = rs!Boreal", "x = rs![Boreal total]", "x = [Boreal]", 'Range("A1").Formula = "=IF(A2=""Boreal"",1,2)"', "Call BorealImport", "x = borealtotal", "Boreal: x = 1",
    '#If Boreal Then: x = 1', 'x = "Bor" & _\n        "eal"', 'Declare Sub Boreal Lib "C:\\Boreal\\b.dll" Alias "Boreal" ()', 'Application.Caption = "Tools (Boreal)"', "x = m_Boreal_2",
])
def test_a_listed_name(go, text):
    out = go(SUB.format(text))
    assert not re.search("boreal|laerob|eal\\b|111", out.code, re.I)


def test_a_name_is_the_same_in_the_code_and_in_the_cells(go):
    out = go('If Range("A2").Value = "Boreal Freight" And Worksheets("Quill Demo").Range("A2") Like "Bor*" Then MsgBox "x"', sheets=("Sheet1", "Quill Demo"))
    assert out.cell("A2") == "COMPANY_2" and line(out) == 'If Range("A2").Value = "COMPANY_2" And Worksheets("COMPANY_1").Range("A2") Like "COMPANY_2" Then MsgBox "x"'


def test_a_name_inside_a_word_goes_from_the_code_even_when_a_cell_has_it(go):
    assert "Boreal" not in go('x = "BorealImport"', [["Code"], ["BorealImport"]]).code


@pytest.mark.skipif(not names.available(), reason="needs anonymizit[names] and the language models")
def test_names_that_nobody_listed(go):
    """One stands in a comment, one in a text and one only in the name of a macro."""
    code = "Option Explicit\n' Written by Gurpreet Dhillon\nSub CopyDupuisSheet()\n    MsgBox \"The invoice from Brindleway is late.\"\n    x = \"Dhillon\"\n    LastRow = Rows.Count\nEnd Sub\n"
    out = go(code, known=[], find_names="auto")
    assert not re.search("Dhillon|Dupuis|Brindleway", out.code) and "LastRow = Rows.Count" in out.code and "The invoice from" in out.code


def test_named_cells_tables_and_columns(go):
    def more(book, sheet):
        book.define_name("BorealTotal", "=Sheet1!$B$2:$B$4")
        sheet.add_table(0, 0, 3, 2, {"name": "QuillSales", "columns": [{"header": h} for h in ("Client", "Amount", "Quill share")]})

    out = go('x = Range("BorealTotal").Value + Range("QuillSales[Quill share]") + [BorealTotal] + ActiveSheet.ListObjects("QuillSales").ListColumns("Quill share").Index', more=more)
    new = re.fullmatch(r'x = Range\("(\w+)"\)\.Value \+ Range\("(\w+)\[(.+?)\]"\) \+ \[(\w+)\] \+ ActiveSheet\.ListObjects\("(\w+)"\)\.ListColumns\("(.+?)"\)\.Index', line(out))
    assert new and new[1] == new[4] and new[2] == new[5] and new[3] == new[6] and "Quill" not in out.xml + out.code
    assert f'name="{new[1]}"' in out.xml and f'displayName="{new[2]}"' in out.xml and f'name="{new[3]}"' in out.xml


def test_a_macro_still_finds_its_pivot_table(tmp_path):
    """One that stays, by its new name, wherever the code says it. One that is gone leaves no name behind."""
    code = SUB.format('Const PT = "Boreal pivot": n = "Quill old": Set y = ActiveSheet.PivotTables.Item("Boreal pivot"): ActiveSheet.PivotTables(1).Name = "Boreal pivot": ' + 'Worksheets("Report").PivotTables("Boreal pivot").PivotCache.Refresh: Set x = Worksheets("Report").PivotTables("Quill old")')

    def more(book, data, front):
        (tmp_path / "macros.bin").write_bytes(projects.project({"ThisWorkbook": "", "Sheet1": "", "Sheet2": "", "Module1": code}))
        book.add_vba_project(str(tmp_path / "macros.bin"))
        book.set_vba_name("ThisWorkbook"), data.set_vba_name("Sheet1"), front.set_vba_name("Sheet2")

    def change(held):
        for number, name in ((1, "Boreal pivot"), (2, "Quill old")):
            part = f"xl/pivotTables/pivotTable{number}.xml"
            held[part] = re.sub(rb' name="[^"]*"', f' name="{name}"'.encode(), held[part], count=1)
        held["xl/pivotCache/pivotCacheDefinition2.xml"] = held["xl/pivotCache/pivotCacheDefinition2.xml"].replace(b' sheet="Data"', b' sheet="Elsewhere"')

    table = [["Client", "Sales"], *([("Boreal Freight", "Marlow Glass")[i % 2], 1000 + 137 * i] for i in range(8))]
    source = pivot_files.make(tmp_path / "in.xlsm", table, *(pivot_files.Pivot(["Client"], [("Sales", "sum")], at=(3, 5 * i)) for i in range(2)), more=more, change=change)
    out = Out(anonymize(source, tmp_path / "out.xlsm", known_names=KNOWN, find_names=False, ocr=False))
    assert line(out) == 'Const PT = "PivotTable1": n = "PivotTable0": Set y = ActiveSheet.PivotTables.Item("PivotTable1"): ActiveSheet.PivotTables(1).Name = "PivotTable1": Worksheets("Report").PivotTables("PivotTable1").PivotCache.Refresh: Set x = Worksheets("Report").PivotTables("PivotTable0")'
    assert [name for name in out.parts if "pivotTables/pivot" in name] == ["xl/pivotTables/pivotTable1.xml"] and 'name="PivotTable1"' in out.xml


def test_a_renamed_macro_has_its_new_name_everywhere(go):
    code = 'Option Explicit\nPublic Function BorealPrice(x)\n    BorealPrice = x\nEnd Function\nSub ImportQuill()\n    Application.OnTime Now, "ImportQuill"\n    Application.Run "\'in.xlsm\'!QuillModule.ImportQuill"\n    x.OnAction = "\'" & ThisWorkbook.Name & "\'!ImportQuill"\nEnd Sub\n'

    def more(book, sheet):
        sheet.write_formula("E1", "=BorealPrice(B2)", None, 520000)
        sheet.insert_button("G2", {"macro": "ImportQuill", "caption": "Import Quill"})

    out = go("x = 1", modules={"QuillModule": code}, more=more)
    module = next(name for name in out.modules if name.startswith("Name_"))
    text = out.modules[module]
    function, macro = re.search(r"Function (\w+)", text)[1], re.search(r"Sub (\w+)", text)[1]
    assert text.startswith(f'Attribute VB_Name = "{module}"') and f"{function} = x" in text
    assert f'OnTime Now, "{macro}"' in text and f'Run "{module}.{macro}"' in text and f"\"'!{macro}\"" in text
    assert out.cell("E1") == f"={function}(B2)"
    assert f'macro="[0]!{macro}"' in out.xml and "Import COMPANY_1" in out.xml
    assert not re.search("quill|boreal", out.code + out.xml, re.I)
    listed = projects.streams(out.path)
    assert f"Module={module}" in listed["PROJECT"].decode() and module.encode("utf-16-le") in listed["PROJECTwm"]


def test_a_sheet_module_with_a_name(go):
    out = go("x = 1", modules={"SheetQuill": "Private Sub Worksheet_Change(ByVal Target As Range)\nEnd Sub\n"}, change=lambda held: held.update({"xl/worksheets/sheet1.xml": held["xl/worksheets/sheet1.xml"].replace(b'codeName="Sheet1"', b'codeName="SheetQuill"')}))
    new = re.search(r'codeName="(Name_\d+)"', out.xml)[1]
    assert "Worksheet_Change" in out.modules[new] and f"Document={new}/" in projects.streams(out.path)["PROJECT"].decode()


def test_an_event_keeps_its_ending(go):
    out = go("Dim WithEvents QuillApp As Application\nPrivate Sub QuillApp_SheetChange(ByVal Sh As Object, ByVal Target As Range)\nEnd Sub\n")
    name = re.search(r"WithEvents (\w+)", out.code)[1]
    assert f"Sub {name}_SheetChange(" in out.code


def test_words_of_excel_are_never_renamed(go):
    """Somebody can be called Close, and a macro closes files."""
    out = go('ActiveWorkbook.Close: x = Target.Value: MsgBox "Ask Glenn Close"', known=["person: Glenn Close", "Target"])
    assert line(out) == 'ActiveWorkbook.Close: x = Target.Value: MsgBox "Ask PERSON_1"'


def test_shapes_get_their_new_names(go):
    out = go('ActiveSheet.Shapes("Quill logo").Visible = False', more=lambda book, sheet: sheet.insert_textbox("G2", "x", {"object_position": 1}), change=lambda held: held.update({"xl/drawings/drawing1.xml": re.sub(rb'name="[^"]*"', b'name="Quill logo"', held["xl/drawings/drawing1.xml"], count=1)}))
    new = re.search(r'Shapes\("(.+?)"\)', line(out))[1]
    assert new != "Quill logo" and f'name="{new}"' in out.xml


def test_one_shape_name_on_two_sheets(go):
    """Worksheets(i).Shapes("Total") has to find both."""
    def more(book, sheet):
        sheet.insert_textbox("D2", "a")
        sheet.insert_textbox("D9", "b")
        book.add_worksheet("Two").insert_textbox("D2", "c")

    def change(held):
        for name, pairs in {"1": ((b"TextBox 1", b"Box A"), (b"TextBox 2", b"Total")), "2": ((b"TextBox 1", b"Total"),)}.items():
            for old, new in pairs:
                held[f"xl/drawings/drawing{name}.xml"] = held[f"xl/drawings/drawing{name}.xml"].replace(b'name="' + old + b'"', b'name="' + new + b'"')

    out = go('Worksheets(i).Shapes("Total").Delete: ActiveSheet.Shapes("Box A").Delete', modules={"Sheet2": ""}, more=more, change=change)
    total, box = re.findall(r'Shapes\("(.+?)"\)', line(out))
    names = [re.findall(r'cNvPr id="\d+" name="([^"]*)"', out.parts[f"xl/drawings/drawing{n}.xml"].decode()) for n in (1, 2)]
    assert names == [[box, total], [total]] and total != box


def test_buttons_keep_their_macro_or_are_counted(go):
    def more(book, sheet):
        for row, macro in enumerate(["Update", "Sheet1.Go", "'Update \"Boreal\", 5123'", "'C:\\Quill\\other.xlsm'!Foo", "'Update \"Hi!\"'", "'in.xlsm'!'Update \"Boreal\", 5123'", "'Tools.xlsm'!Update", "[1]!Update", "[0]!Update"]):
            sheet.insert_button(row * 4, 6, {"macro": macro, "caption": "Go Boreal"})

    out = go("Sub Update(Optional a, Optional b)\nx = 5123\nEnd Sub\n", modules={"Sheet1": "Sub Go()\nEnd Sub\n"}, more=more)
    amount = re.search(r"x = (\d+)", out.code)[1]
    started = [html.unescape(text) for text in re.findall(r'macro="([^"]*)"', out.xml)]
    assert started == ["[0]!Update", "[0]!Sheet1.Go", f"[0]!'Update \"COMPANY_2\", {amount}'", "", "[0]!'Update \"Hi!\"'", f"[0]!'Update \"COMPANY_2\", {amount}'", "", "", "[0]!Update"] and amount != "5123"
    assert out.xml.count("Go COMPANY_2") == 9 and "3 buttons or shapes do nothing any more" in out.report


def test_a_macro_of_another_file_is_not_taken_for_one_of_this_file(go):
    code = "Sub Update()\nEnd Sub\nSub Go()\nApplication.Run \"'Tools.xlsm'!Update\"\nApplication.Run \"in.xlsm!Update\"\nApplication.Run \"'C:\\Files\\in.xlsm'!Module1.Update\"\nEnd Sub\n"
    runs = re.findall(r'Application\.Run "(.*)"', go(code).code)
    assert runs[1:] == ["Update", "Module1.Update"] and "Update" not in runs[0] and "Tools" not in runs[0]


def test_a_file_with_a_sign_in_its_name(tmp_path):
    macros = projects.project({"ThisWorkbook": "", "Sheet1": "", "Module1": "Sub Update()\nEnd Sub\nSub Go()\nApplication.Run \"'Budget!2026.xlsm'!Update\"\nEnd Sub\n"})
    source = projects.workbook(tmp_path / "Budget!2026.xlsm", ROWS, macros, lambda book, sheet: sheet.insert_button(0, 6, {"macro": "'Budget!2026.xlsm'!Update", "caption": "Go"}))
    out = Out(anonymize(source, tmp_path / "out.xlsm", find_names=False, ocr=False))
    assert 'macro="[0]!Update"' in out.xml and 'Application.Run "Update"' in out.code


def test_a_variable_with_the_name_of_the_project(go):
    """It hides the project from its own macro, its module or everybody, depending on where it is declared."""
    for held, other, kept in (("Dim MyProject As Object", "", (True, False, False)), ("", "Private MyProject As Object", (True, True, False)), ("", "Public MyProject As Object", (True, True, True))):
        code = f"{other}\nSub Update()\nEnd Sub\nSub Go()\n{held}\nMyProject.Update\nEnd Sub\nSub Too()\nMyProject.Update 2\nEnd Sub\n"
        out = go(code, built={"name": "MyProject"}, modules={"Module2": "Sub Three()\nMyProject.Module1.Update 3\nEnd Sub\n"}).code
        assert tuple(line in out for line in ("\nMyProject.Update\n", "\nMyProject.Update 2", "\nMyProject.Module1.Update 3")) == kept
        assert out.count("VBAProject.") == kept.count(False)


@pytest.mark.parametrize("name", ["MyProject", "BorealTools"])
def test_the_name_of_the_project_in_a_call(go, name):
    code = f'Sub Update()\nEnd Sub\nSub Go()\n{name}.Module1.Update\nCall {name}.Update\nApplication.Run "{name}.Module1.Update"\nx.{name}.Module1 = 1\nEnd Sub\n'
    out = go(code.replace("x.BorealTools.Module1 = 1\n", ""), built={"name": name}).code
    assert "\nVBAProject.Module1.Update\n" in out and "Call VBAProject.Update" in out and 'Application.Run "Module1.Update"' in out
    assert name == "BorealTools" or "x.MyProject.Module1 = 1" in out


@pytest.mark.parametrize("secret", ["!!!", "#$%", "@Mapl!e", "'a;b!'", "$"])
@pytest.mark.parametrize("text", ["Provider=SQLOLEDB;Data Source=x;Password={};User ID=sa", "DSN=x;PWD={}"])
def test_a_password_of_signs_in_a_connection(go, text, secret):
    out = line(go(f'cn.Open "{text.format(secret)}"'))
    assert "PASSWORD_1" in out and secret.strip("'") not in out and "b!" not in out


@pytest.mark.parametrize("text,secret", [('u = "https://x.example/?pwd=!!!&a=1"', "!!!"), ('t = "<password>#$%</password>"', "#$%"), ('u = "https://x.example/?password=@Mapl!e7"', "Mapl"), ('ActiveSheet.Unprotect "!!!"', "!!!"), ('ActiveSheet.Protect Password:="#$%"', "#$%"), ('pwd = "!!!"', "!!!"), ('s.Settings("token") = "!!!@@@"', "@@@"), ('x = "apikey=!!!@@@"', "@@@"), ('x = "token=####"', "##"), ('x = "sig=***"', "***"), ('x = "pwd=...."', "...."), ('cn.Open "DSN=x;PWD=...."', "....")])
def test_other_passwords_of_signs(go, text, secret):
    assert secret not in line(go(text))


@pytest.mark.parametrize("text", ['s = Split(p, ";")', 'MsgBox "Password:" & vbCrLf & "---"', 'sPass = Replace(sPass, "\'", "\'\'")', 'x = "SELECT * FROM t WHERE pwd=?"', 'x = "UPDATE t SET pwd=\'" & p & "\'"', 'If key = "*" Then x = 2'])
def test_signs_that_are_no_password_stay(go, text):
    assert line(go(text)) == text


def test_a_module_name_that_cannot_be_written_is_refused():
    tree = cfb.read(projects.project({"Module1": "x = 1\n"}))
    old, new = (projects.record(0x47, name.encode("utf-16-le")) for name in ("Module1", "Модуль1"))
    tree["VBA"]["dir"] = vba.compress(projects.unpacked(tree["VBA"]["dir"]).replace(old, new))
    with pytest.raises(Unsupported, match="letters"):
        vba.read(cfb.write(tree))


# --- secrets, paths and other ways to somebody -----------------------------------------------------------------------------------


@pytest.mark.parametrize("text,gone", [
    ('ActiveSheet.Unprotect "maple7"', "maple7"), ('ActiveSheet.Protect Password:="maple7", UserInterfaceOnly:=True', "maple7"), ('Const PWD As String = "maple7"', "maple7"), ('If InputBox("Password?") = "maple7" Then x = 1', "maple7"),
    ('Workbooks.Open "a", , , , "maple7"', "maple7"), ('strPassword = "ma" & "ple7"', "maple7|ple7"), ('Select Case InputBox("Password")\n    Case "maple7"\n    End Select', "maple7"), ('x = "https://x.example/a?key=maple7"', "maple7"), ('x = "https://srv07.example/a?password=maple7"', "srv07|maple7"), ('Range("A1").Formula = "=HYPERLINK(""C:\\Deal 7\\in.xlsx"",""648123"")"', "Deal|648123"),
    ('cn.Open "Provider=SQLOLEDB;Data Source=srv07;Initial Catalog=payroll;User ID=ovas;Password=maple7"', "srv07|payroll|ovas|maple7"), ('cn.Open "DSN=payroll", "ovas", "maple7"', "payroll|ovas|maple7"),
    ('If Environ("USERNAME") = "ovas" Then x = 1', "ovas"), ('Select Case Application.UserName\n    Case "ovas", "jd77"\n    End Select', "ovas|jd77"), ('x = "sk4f9a8b7c6d5e4f3a2b1c"', "sk4f"), ('x = "T2RpbGUgVmFzc2V1ciAxOTg1"', "T2Rp"),
    ('x = "C:\\Users\\ovas\\Clients\\Deal 7\\in.xlsx"', "ovas|Clients|Deal|\\\\in"), ('x = "\\\\srv07\\share\\"', "srv07|share"), ('x = p & "\\Deal 7\\" & y', "Deal"), ('Workbooks("Deal 7.xlsx").Activate', "Deal"), ('x = "/Users/ovas/in.csv"', "ovas"),
    ('Range("A1").Formula = "=\'C:\\ovas\\[Deal 7.xlsx]Sheet1\'!A1"', "ovas|Deal"), ('x = "mail to o.vasseur@quill-demo.example"', "vasseur|quill"), ('x = "514-555-0199"', "514|0199"), ('x = "10.20.30.41"', "10.20"), ('x = "12 Elm Street"', "Elm"),
    ('Shell "cmd.exe /c copy a.txt \\\\srv07\\x"', "srv07"), ('x = "HKEY_CURRENT_USER\\Software\\DealMaker\\Key7"', "DealMaker|Key7"),
])
def test_a_way_to_somebody(go, text, gone):
    out = go(SUB.format(text))
    assert not re.search(gone, out.code)
    assert not re.search(gone, out.report)


@pytest.mark.parametrize("text", [
    'Set x = CreateObject("Scripting.FileSystemObject")', 'Set x = CreateObject("ADODB.Connection")', 'Set x = CreateObject("MSXML2.XMLHTTP.6.0")', 'x = Environ("TEMP") & "\\" & y', 'x = Format(Now, "yyyy-mm-dd hh:mm") & Format(y, "#,##0.00")', 'Range("A1:B9").Select: Range("$C$" & x).Clear: Cells(2, 3).Clear',
    'Columns("A:C").NumberFormat = "#,##0.00 $"', 'Range("A1").FormulaR1C1 = "=SUM(R[-3]C:R[-1]C)"', 'Range("D2").Formula = "=IF(B2>0,B2*1.15,0)"', 'SendKeys "{TAB}{ENTER}"', 'x = Rows(1).Find("Client").Column', 'x = "Done" & vbCrLf', 'x = Dir("*.csv")',
    'Set x = GetObject("winmgmts:\\\\.\\root\\cimv2")', 'x = d("CustomerID")', "x = xlUp + vbYesNo", 'Declare Function GetTickCount Lib "kernel32" () As Long', "For Each x In ActiveWorkbook.Worksheets: Next x", 'x.Pattern = "^\\d{3}-\\w+$"', 'x.Charset = "utf-8"',
])
def test_the_rest_of_the_code_stays_as_it_is(go, text):
    assert line(go(text)) == text


# --- names in other writing, and in short names --------------------------------------------------------------------------


@pytest.mark.parametrize("text", [
    'x = "SELECT * FROM t WHERE Client=\'L\'\'Oreal Demo\' AND Note=\'\'"', 'x = "Client=\'L\'\'Oreal Demo\'"', 'x = "Pay A&&P Demo"', 'x = "<client>A&amp;P Demo</client>"', 'x = "<b>A&#38;P Demo</b>"', 'x = "Bor&eacute;al"', 'x = "Bor%C3%A9al"', 'x = "Bor%E9al"',
    'x = "Bor%25C3%25A9al"', 'x = "?c=L%27Oreal+Demo"', 'x = "Bor\\u00e9al"', "x = rs![L''Oreal Demo]", 'x = "Bor%C3" & "%A9al"',
])
def test_a_listed_name_in_other_writing(go, text):
    out = go(text, known=["L'Oreal Demo", "A&P Demo", "Boréal"])
    assert not re.search(r"oreal|p demo|bor|A9al", line(out), re.I)


def test_quotes_of_a_database_stay_doubled(go):
    out = go('x = "SELECT * FROM t WHERE Client=\'L\'\'Oreal Demo\' AND Note=\'it\'\'s\' AND City=\'\'"', known=["L'Oreal Demo"])
    assert line(out) == 'x = "SELECT * FROM t WHERE Client=\'COMPANY_1\' AND Note=\'it\'\'s\' AND City=\'\'"'


@pytest.mark.parametrize("text", ["L''Oreal Demo", "Pay A&&P Demo", "A&amp;P Demo", "Bor&eacute;al", "Bor%C3%A9al"])
def test_the_last_check_reads_other_writing(text):
    settings = Settings(known_names=["L'Oreal Demo", "A&P Demo", "Boréal"], find_names=False)
    data = vba.write(vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, f'x = "{text}"\n')]))
    with pytest.raises(LeakFound):
        vba_clean.check(data, Finder(settings))


@pytest.mark.parametrize("word,goes", [
    ("Import3M", True), ("Import_3M_Total", True), ("import3m", True), ("LOrealTotal", True), ("tblLOreal", True), ("TDReport", True), ("Import30M", False), ("StdRate", False), ("GlobalTotal", False), ("import3mtotal", False),
])
def test_short_names_and_first_words(go, word, goes):
    known = ["3M", "L'Oreal Demo", "TD", "Global Freight Demo"]
    assert (word not in go(f"x = {word}", known=known).code) == goes
    assert not goes or word not in go(f'x = "{word} is done"', known=known).code


# --- passwords and users ----------------------------------------------------------------------------------------------------


@pytest.mark.parametrize("text", [
    'If "maple!7" = pwd Then x = 1', 'If StrComp(pwd, "maple!7") = 0 Then x = 1', 'Call Unlock("maple!7")', 'Unlock "maple!7"', 'pwd = IIf(a, "maple!7", "maple!7b")', 'd.Add "password", "maple!7"', 'x = "x?user=jd&pwd=maple!7"', 'x = "{""password"": ""maple!7""}"',
    'x = "<password>maple!7</password>"', 'x = "Password: maple!7"', 'arrPwd = Array("maple!7", "b")', 'Passwords("jdoe") = "maple!7"', 'pwd = "password"', 'pwd = Chr(106) & Chr(100) & Chr(111) & Chr(101)', 'x.setRequestHeader "Authorization", "Bearer maple"',
    'If UCase(Environ("username")) Like "JDOE*" Then x = 1', 'If InStr("jdoe;mpell", Environ("username")) Then x = 1', 'strUser = LCase("jdoe")', 'AllowedUsers = Array("jdoe", "mpell")', 'If Application.UserName <> "jdoe" Then x = 1', 'isAdmin = (LCase(user) = "jdoe")', 'x = "a?uid=jdoe"',
    'Select Case LCase(pwd)\n    Case "maple!7"\n    End Select', 'Select Case UCase(strUser)\n    Case "jdoe", "mpell"\n    End Select', 'Select Case True\n    Case strUser = "jdoe"\n    End Select', 'strUser = "jdoe": x = "jdoe"', 'strUser = "jdoe (Boreal)"',
])
def test_a_password_or_a_user(go, text):
    out = go(text)
    assert not re.search(r'maple|jdoe|mpell|"password"$|106', out.code, re.I)
    assert re.search("Passwords and keys in macros|Names of users in macros", out.report)


def test_several_users_in_one_text_keep_their_signs(go):
    assert line(go('x = InStr("jdoe;mpell", user): x = user Like "JDOE*"')) == 'x = InStr("ACCOUNT_NAME_1;ACCOUNT_NAME_2", user): x = user Like "ACCOUNT_NAME_1*"'


@pytest.mark.parametrize("text", [
    'x = Environ("username")', 'x = InputBox("Enter your password")', 'Sheets("Data").Unprotect pwd', 'pwd = Sheets("Config").Range("B2").Value', 'Sheets("Log").Range("B" & r) = Environ("username")', 'x = "C:\\Users\\" & Environ("username") & "\\Desktop\\"',
    'MsgBox "Wrong password"', 'Range("A1:C1") = Array("User", "Client", "Amount")', 'Application.OnTime Now, "LoginCheck"', 'x = "user=" & strUser & "&pwd=" & pwd', 'If pwd = "" Then x = 1', 'x = Format(Now, "yyyy") & strUser',
])
def test_what_stands_beside_a_password_and_is_none(go, text):
    assert line(go(text)) == text


def test_messages_beside_a_password_are_in_the_report(go):
    for text in ('MsgBox "The password is maple!x"', 'MsgBox "Welcome " & strUser'):
        assert re.search(r"Texts that stand beside.*Module1 line 3\.", go(text).report)


# --- numbers ---------------------------------------------------------------------------------------------------------------------


def test_an_amount_of_a_cell_gets_the_number_of_that_cell(go):
    out = go('If Range("B2") = 520000 Or x = 520000# Or y = "520000" Then MsgBox "x"')
    new = out.cell("B2")
    assert new != 520000 and line(out) == f'If Range("B2") = {new} Or x = {new}# Or y = "{new}" Then MsgBox "x"'


@pytest.mark.parametrize("text", [
    "Const BUDGET = 648123", "x = 648123.5", "x = y + 648123@", "x = 6.48123E5", "Case Is > 648123", "salary = 2000", "raise = 6481", "EmployeeCount = 648", "x = 45.75", "x = 5145550199#", 'x = "648123"', 'x = "$648,123"', 'x = "648,123.50"', 'x = "US$6481"',
    'Range("C1").Formula = "=B2+648123"', 'Range("C1").Formula = "=B2*" & x & "+648123"', "d.Add 648123, 1", "x = Array(648123, 6481)", 'x.AutoFilter Field:=2, Criteria1:=">648123"', "MsgBox 648123", "Total = 648123", "HOURLY_RATE = 85", "x = d.Item(6481)",
])
def test_an_amount_that_is_only_in_the_code(go, text):
    out = go(text)
    old = re.search(r"\d[\d.,E]*\d", text.replace("C1", "").replace("B2", "").replace("Field:=2", ""))[0]
    assert not re.search(rf"(?<!\d){re.escape(old)}(?!\d)", line(out)) and "macros" in out.report.lower()
    assert old not in out.report


@pytest.mark.parametrize("text", [
    "x = Cells(1200, 3)", "For i = 1 To 5000", "Const MAX_ROWS = 5000", "Rows(1200).Delete", "x.Color = RGB(255, 200, 120)", "x.Interior.Color = 16711680", "x = 5 / 100", "x = 1024 * 4", "If Year(d) = 2024 Then x = 1", "x = 0.0725", "x = &HFF00", "Sleep 5000", "x.ColumnWidth = 120",
    "Err.Raise vbObjectError + 513", "x = -4108", "If http.Status = 200 Then x = 1", "x.Shapes.AddPicture p, 0, 1, 10, 10, 120, 40", "If Err.Number = 1004 Then x = 1", "x = 24 * 60 * 60",
])
def test_a_number_that_only_makes_the_macro_work(go, text):
    assert line(go(text)) == text


def test_numbers_that_stay_are_in_the_report(go):
    out = go("Option Explicit\nSub A()\n    Rows(1200).Delete\n    x = 5\n    Const MAX_ROWS = 5000\n    rate = 0.0725\nEnd Sub\n")
    assert re.search(r"stay in macros.*Module1 lines 3, 5, 6\.", out.report) and "1 numbers below 100 stay" in out.report


def test_an_amount_that_goes_into_a_cell(go):
    for text in ("Cells(2, 5) = 125000", "If Cells(2, 5) > 125000 Then x = 1", "ActiveCell.Offset(0, 1) = 125000", 'Range("A1").Resize(1, 1) = 125000', 'dict.Item("a") = 1500', "item(3) = 1500", 'rs.Fields("a") = 1500', "Rows(3) = 1500", "Columns(3) = 125000"):
        new = line(go(text))
        assert not re.search(r"125000|1500", new) and re.sub(r"(= |> )\d+&?", r"\1", new) == re.sub(r"(= |> )\d+", r"\1", text)


@pytest.mark.parametrize("limits", [(1000, 1100, 1200, 1300), (10000, 10500, 11000, 11500), (50000, 52500, 55000, 57500), (50, 120, 1024, 1100), (32765, 32766, 32767, 32768), (1000.5, 1000.6, 1001, 1002)])
def test_close_limits_stay_apart(go, limits):
    for turn in range(3):
        out = go(f"Sub A()\nz = {turn}\nSelect Case x\n" + "".join(f"Case Is < {n}: y = 1\n" for n in limits) + "End Select\nEnd Sub\n")
        new = [float(n) for n in re.findall(r"Is < ([\d.]+)", out.code)]
        assert len(new) == len(limits) and sorted(set(new)) == new


def test_new_numbers_are_strictly_in_the_old_order():
    chance = random.Random(3)
    for _ in range(3000):
        base, step = chance.choice((100, 1000, 20_000, 32_760, 10**6, 2 * 10**9)), chance.choice((1, 2, 100, 500, Decimal("0.01")))
        old = {Decimal(base + step * chance.randint(0, 30)) for _ in range(chance.randint(1, 14))}
        some = chance.sample(sorted(old), min(len(old), chance.randint(0, 3)))
        fixed = {n: Decimal(max(1, int(n * chance.randint(60, 150) / 100))) for n in some}
        kept = dict(vba_order.in_order(fixed))
        moved = vba_order.line_up(old, fixed, chance)
        new = [value for _, value in sorted({**moved, **kept}.items())]
        assert sorted(set(new)) == new and new[0] > 0 and set(moved) == old - set(fixed)
        if not fixed:
            assert not any(a == b or a <= 32767 < b or (a % 1 == 0 and b % 1 and step >= 1) for a, b in moved.items())


def test_cells_that_change_places_are_in_the_report():
    """Each cell has its own new number, and nobody else can choose it. The most of them that are in order hold the others."""
    settings = Settings(find_names=False)
    report = Report()
    macros = vba_clean.Macros(projects.project({"Module1": "x = 1000: x = 1100: x = 1200: x = 1300\n"}), Finder(settings), settings, report)
    macros.settle()
    macros.outside.number = {Decimal(1000): Decimal(900), Decimal(1200): Decimal(700), Decimal(1300): Decimal(1500)}.get
    macros.rename(macros.taken(), {})
    new = [int(n) for n in re.findall(r"= (\d+)", vba.read(macros.write()).modules[0].code)]
    assert (new[0], new[2], new[3]) in {(900, 700, 1500)} and new[1] < 1500
    assert any("do not come in the same order" in text and "Module1 line 1" in text for text in report.to_review)


@pytest.mark.parametrize("text,wanted", [("x = 40000 * 3", r"x = (\d+)(&?) \* 3"), ("x = 5.123E3", r"x = ([\d.]+)(#?)"), ("x = 5123.5", r"x = ([\d.]+)(#?)"), ("x = 3000000000", r"x = (\d+)(#?)"), ("x = 2000%", r"x = (\d+)%()")])
def test_a_number_keeps_its_type(go, text, wanted):
    """40000 is a Long, and 31000 an Integer that stops the macro as soon as something is multiplied with it."""
    for turn in range(8):
        new = re.fullmatch(wanted, line(go(text, [["a"], [turn]])))
        value = float(new[1])
        if "E" in text or "." in text:
            assert new[2] == "#" or "." in new[1]
        elif "%" not in text:
            assert bool(new[2]) == (value <= (32767 if "40000" in text else 2**31 - 1))


@pytest.mark.parametrize("text", [
    "Dim a(1 To 5000) As Double: For i = 1 To 5000: a(i) = i: Next", "ReDim Preserve a(1 To 5000, 3)", "x = Application.VLookup(a, r, 105, False)", 'Range("C1").Formula = "=VLOOKUP(A2,B:ZZ,105,0)"', 'Range("A" & 5000).Select', 'Range("A" & x & "5000").Select', 'Range("A1:B" & 5000).Clear',
    "i = i + 1: Do While i < 4500: Loop", 'x.Pattern = "\\d{3,120}"', 'strPattern = "^[A-Z]{2,300}-\\d{4,150}$"',
])
def test_a_number_that_must_not_move(go, text):
    out = go(text)
    assert line(out) == text and re.search(r"stay in macros.*Module1 line 3\.", out.report)


def test_numbers_for_functions_of_windows_stay(go):
    code = 'Private Declare PtrSafe Sub Nap Lib "kernel32" Alias "Sleep" (ByVal ms As Long)\nSub A()\nNap 5000: Call Nap(5000): x = 5000\nEnd Sub\n'
    assert re.search(r"Nap 5000: Call Nap\(5000\): x = (?!5000)\d+", go(code).code)


def test_names_in_a_pattern_go(go):
    assert line(go('x.Pattern = "^(Boreal|Quill Demo)-\\d{3,120}$"')) == 'x.Pattern = "^(COMPANY_2|COMPANY_1)-\\d{3,120}$"'


def test_a_loop_that_counts_money_is_no_counter(go):
    assert "125000" not in go("i = i + 1: Do While total < 125000: Loop").code


def test_limits_keep_their_order(go):
    out = go("Option Explicit\nSub A()\nSelect Case x\nCase Is < 45000: y = 1\nCase Is < 90000: y = 2\nCase Is < 260000: y = 3\nEnd Select\nEnd Sub\n")
    new = [int(n) for n in re.findall(r"Is < (\d+)", out.code)]
    assert new == sorted(new) and not {45000, 90000, 260000} & set(new)


def test_limits_keep_their_order_around_the_number_of_a_cell(go):
    """520000 is in a cell and gets its new number. The others find their place on both sides of it."""
    for amount in (520000, 530000, 540000, 550000):
        rows = [["Client", "Amount"], ["a", amount], ["b", 6200], ["c", 7300]]
        out = go(f"Option Explicit\nSub A()\nx = 6200\nx = 300100\nx = {amount}\nx = 910200\nEnd Sub\n", rows)
        new = [int(n) for n in re.findall(r"x = (\d+)", out.code)]
        assert new == sorted(new) and new[2] == out.cell("B2") and not {300100, 910200} & set(new)


def test_a_question_to_a_database(go):
    out = go('x = "SELECT ClientName, Total FROM dbo.QuillClients WHERE City = \'Boreal\' AND Total > 648123 ORDER BY ClientName"')
    new = re.fullmatch(r"x = \"SELECT ClientName, Total FROM dbo\.(\w+) WHERE City = 'COMPANY_2' AND Total > (\d+) ORDER BY ClientName\"", line(out))
    assert new and "Quill" not in new[1] and new[2] != "648123"


def test_a_formula_in_pieces(go):
    out = go('Range("A1").Formula = "=IF(BorealRate>648123,VLOOKUP(""Boreal"",A:B,2,0),""" & x & """)"')
    assert re.fullmatch(r'Range\("A1"\)\.Formula = "=IF\((?!Boreal)\w+>(?!648123)\d+,VLOOKUP\(""COMPANY_2"",A:B,2,0\),""" & x & """\)"', line(out))


def test_a_header_keeps_its_font(go):
    assert line(go('x.PageSetup.LeftHeader = "&""Arial,Bold""&12Quill Demo&D"')) == 'x.PageSetup.LeftHeader = "&""Arial,Bold""&12COMPANY_1&D"'


def test_a_greeting_is_no_user(go):
    assert line(go('If x Then y = "Hello " & strUser')) == 'If x Then y = "Hello " & strUser'


def test_small_numbers_do_not_outgrow_their_type(go):
    """30000 fits into an Integer, and 45000 stops the macro."""
    for number in (30000, 32000, 2_000_000_000):
        out = go(f"x = {number}")
        assert int(line(out).split()[-1]) <= (32767 if number < 32767 else 2**31 - 1)


def test_dates_of_birth_move_and_others_stay(go):
    out = go("Option Explicit\nSub A()\nbirthDate = #3/4/1985#\nIf d > #12/31/2024# Then x = 1\nEnd Sub\n")
    assert "1985" not in out.code and "#12/31/2024#" in out.code


def test_details_that_are_kept(go):
    out = go('x = 648123: MsgBox "Boreal pays 648123"', hide_details=False)
    assert line(out) == 'x = 648123: MsgBox "COMPANY_2 pays 648123"' and out.cell("B2") == 520000


# --- forms, controls, ribbons and signatures ---------------------------------------------------------------------------------------


def test_a_form_goes_and_the_macros_still_start(go):
    code = "Option Explicit\nSub Ask()\n    Dim f As New UserForm1\n    f.txtClient.Value = 1\n    With UserForm1\n        .Caption = 2\n        .Show\n    End With\n    Unload UserForm1\nEnd Sub\n"
    out = go("x = 1", modules={"Module2": code, "UserForm1": 'Private Sub OK_Click()\nMsgBox "Odile"\nEnd Sub\n'}, built={"forms": {"UserForm1": b"Odile Vasseur 648123"}})
    held = projects.streams(out.path)
    assert not [name for name in held if name.startswith("UserForm1")] and "Class=UserForm1" in held["PROJECT"].decode() and "BaseClass" not in held["PROJECT"].decode()
    assert "Public Caption As Variant\nPublic txtClient As Variant\nPublic Sub Show(" in out.modules["UserForm1"] and "Odile" not in out.code
    assert out.modules["Module2"].endswith(code) and re.search(r"use a form.*Module2 lines 3, 4, 5, 9\.", out.report) and "1 forms" in out.report


def test_controls_of_a_sheet(go):
    sheet = 'Attribute VB_Control = "cmdQuill, 1, 0, MSForms, CommandButton"\nOption Explicit\nPrivate Sub cmdQuill_Click()\n    Me.cmdQuill.Caption = "x"\nEnd Sub\n'

    def change(held):
        link(held, "xl/worksheets/sheet1.xml", "xl/activeX/activeX1.xml", b"<ax:ocx xmlns:ax='http://schemas.microsoft.com/office/2006/activeX'/>", "application/vnd.ms-office.activeX+xml", f"{OFFICE}/control")
        held["xl/activeX/activeX1.bin"] = b"Odile Vasseur"

    out = go("x = 1", modules={"Sheet1": sheet}, change=change)
    name = re.search(r"Private Sub (\w+)_Click", out.modules["Sheet1"])[1]
    assert f"Option Explicit\nPublic {name} As Variant\nPrivate Sub {name}_Click()" in out.modules["Sheet1"] and "VB_Control" not in out.code
    assert "ActiveX controls were taken out" in out.report and not [n for n in out.parts if "activeX" in n]


@pytest.mark.parametrize("name,kind,owner,link_type,said", [
    ("customUI/customUI14.xml", "application/xml", "", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility", "ribbon"),
    ("xl/vbaProjectSignature.bin", "application/vnd.ms-office.vbaProjectSignature", "xl/vbaProject.bin", "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature", "signature"),
    ("xl/vbaProjectSignatureAgile.bin", "application/vnd.ms-office.vbaProjectSignatureAgile", "xl/vbaProject.bin", "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile", "signature"),
    ("xl/vbaData.xml", "application/vnd.ms-office.vbaData+xml", "xl/vbaProject.bin", "http://schemas.microsoft.com/office/2006/relationships/wordVbaData", "signature"),
])
def test_other_parts_with_words(go, name, kind, owner, link_type, said):
    out = go("x = 1", change=lambda held: link(held, owner, name, b'<customUI label="Quill Demo"/>', kind, link_type))
    assert name not in out.parts and said in out.report and "Quill" not in out.xml


@pytest.mark.parametrize("name", ["xl/macrosheets/sheet1.xml", "xl/dialogsheets/sheet1.xml"])
@pytest.mark.parametrize("macros", ["clean", "remove"])
def test_macro_sheets_are_refused(go, name, macros):
    with pytest.raises(Unsupported, match="macro sheet"):
        go("x = 1", change=lambda held: held.update({name: b"<x/>"}), macros=macros, out="out.xlsm" if macros == "clean" else "out.xlsx")


def test_a_macro_sheet_with_another_name_is_refused(go):
    with pytest.raises(Unsupported, match="macro sheet"):
        go("x = 1", change=lambda held: link(held, "xl/workbook.xml", "xl/other/a.xml", b"<x/>", "application/vnd.ms-excel.macrosheet+xml", "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet"))


# --- the whole file ----------------------------------------------------------------------------------------------------------------


def test_macros_can_be_taken_out(go):
    def more(book, sheet):
        sheet.insert_button("G2", {"macro": "Update", "caption": "Go"})

    out = go("x = 1", more=more, macros="remove", out="out.xlsx")
    types = out.parts["[Content_Types].xml"].decode()
    assert not [n for n in out.parts if "vba" in n.lower()] and "macroEnabled" not in types and "sheet.main+xml" in types
    assert "The macros were taken out" in out.report and out.cell("A2") == "COMPANY_2" and "macro=" not in out.xml.replace('macro=""', "")


def test_the_type_of_the_file_is_right(go):
    types = go("x = 1").parts["[Content_Types].xml"].decode()
    assert 'PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"' in types
    assert 'PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"' in types


def test_an_xlsm_without_macros(go):
    out = go("x = 1", change=lambda held: held.pop("xl/vbaProject.bin"))
    assert "xl/vbaProject.bin" not in out.parts and "macroEnabled" in out.parts["[Content_Types].xml"].decode() and "macros" not in out.report.split("## Look at these")[-1].split("##")[0]


def test_two_runs_give_the_same_macros(go):
    code = "x = 648123: y = 7461: z = #1/2/1985#"
    assert go(code).parts == go(code).parts


def test_the_same_macros_in_other_alphabets(go):
    out = go('MsgBox "Привет " & "Boreal"', built={"page": 1251})
    text = projects.unpacked(projects.streams(out.path)["VBA/Module1"]).decode("cp1251")
    assert 'MsgBox "Привет COMPANY_2"' in text


def test_the_box_and_nothing_at_all(go):
    assert line(go('x = "Boreal"', text="box")) == 'x = "######"' and line(go('x = "for Boreal"', text="remove")) == 'x = "for "'


def test_a_line_that_gets_too_long_goes_on_below(go):
    out = go("x = " + " & y & ".join(['"Boreal"'] * 90))
    assert max(map(len, out.code.split("\n"))) < 1023 and out.code.count("COMPANY_2") == 90 and " _\n" in out.code


def test_the_command(tmp_path):
    source = projects.workbook(tmp_path / "in.xlsm", ROWS, projects.project({"ThisWorkbook": "", "Sheet1": "", "Module1": SUB.format('x = "Boreal"')}))
    assert main([str(source), "--name", "Boreal", "--no-models"]) == 0
    assert "Boreal" not in projects.code(tmp_path / "document-anonymized.xlsm")["Module1"]
    assert main([str(source), "--name", "Boreal", "--no-models", "--macros", "remove"]) == 0
    assert "xl/vbaProject.bin" not in parts(tmp_path / "document-anonymized.xlsx")
    assert main([str(source), "--name", "Boreal", "--no-models", "--macros", "remove"]) == 0  # its own result may be replaced


def test_a_project_without_a_workbook():
    """Old .xls files keep the same project, in a folder of the whole file."""
    settings = Settings(known_names=KNOWN, find_names=False)
    data = vba_clean.clean_project(projects.project({"Module1": SUB.format('x = "Boreal": y = 648123: Range("A1").Formula = "=IF(A2=""Quill"",1,2)"')}), Finder(settings), settings, Report())
    text = vba.read(data).modules[0].code
    assert '"COMPANY_2"' in text and '""COMPANY_1""' in text and "648123" not in text
    inside = cfb.write({"Workbook": b"x", "_VBA_PROJECT_CUR": cfb.read(data)})
    assert vba.read(inside).modules[0].code == text


@pytest.mark.parametrize("left", ['x = "Boreal"', "Boreal = 1", "x = BorealTotal", 'x = "Bor" & "eal"', "' Boreal"])
def test_the_last_look_finds_what_is_left(left):
    settings = Settings(known_names=KNOWN, find_names=False)
    with pytest.raises(LeakFound):
        vba_clean.check(projects.project({"Module1": SUB.format(left)}), Finder(settings))


def test_the_last_look_reads_the_bytes_too():
    settings = Settings(known_names=KNOWN, find_names=False)
    for planted in (b"Boreal Freight", "Boreal Freight".encode("utf-16-le")):
        with pytest.raises(LeakFound, match="bytes"):
            vba_clean.check(projects.project({"Module1": ""}, planted=planted), Finder(settings))


@pytest.mark.skipif(shutil.which("soffice") is None, reason="needs LibreOffice")
def test_libreoffice_reads_the_macros(go, tmp_path):
    """It loads the project and the sheets. Its profile is new and lets no macro run."""
    code = 'Option Explicit\nSub ImportQuill()\n    Worksheets("Quill Demo").Range("A2").Value = "Boreal Freight"\nEnd Sub\n'
    out = go(code, sheets=("Sheet1", "Quill Demo"), more=lambda book, sheet: sheet.insert_button("G2", {"macro": "ImportQuill", "caption": "Go"}), built={"planted": b"Odile"})
    profile = tmp_path / "profile" / "user"
    profile.mkdir(parents=True)
    (profile / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n<oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
        '<prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop></item></oor:items>', encoding="utf-8",
    )
    subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp_path}/profile", "--headless", "--convert-to", "ods", "--outdir", str(tmp_path / "ods"), str(out.path)], check=True, capture_output=True, timeout=200)
    held = parts(tmp_path / "ods" / "out.ods")
    macro = held["Basic/VBAProject/Module1.xml"].decode()
    assert "Worksheets(&quot;COMPANY_1&quot;).Range(&quot;A2&quot;).Value = &quot;COMPANY_2&quot;" in macro
    assert re.search(r"Sub (\w+)", macro)[1] in held["content.xml"].decode() and "COMPANY_1" in held["content.xml"].decode()


# --- files that want to do harm -------------------------------------------------------------------------------------------------------


def _hostile(change):
    data = bytearray(projects.project({"Module1": SUB.format("x = 1")}))
    change(data)
    return bytes(data)


def _loop(data):
    fat = struct.unpack_from("<I", data, 76)[0]
    for i in range(20):
        struct.pack_into("<I", data, (fat + 1) * 512 + 4 * i, i)


@pytest.mark.parametrize("data", [
    b"", b"x" * 5000, cfb.MAGIC, _hostile(_loop), _hostile(lambda d: struct.pack_into("<II", d, 44, 0x7FFFFFFF, 1)), _hostile(lambda d: struct.pack_into("<II", d, 68, 0, 0x7FFFFFFF)), _hostile(lambda d: struct.pack_into("<I", d, 48, 0xFFFF)),
    _hostile(lambda d: struct.pack_into("<H", d, 30, 31)), _hostile(lambda d: struct.pack_into("<H", d, 32, 0)), projects.project({"Module1": "x"}, cut=40), cfb.write({"VBA": {"dir": b"\1" + b"\0\x30\0" * 9}}), cfb.write({"VBA": {"dir": vba.compress(b"\x19\0\xff\xff\xff\x7f")}}),
    cfb.write({"VBA": {}}), projects.project({"Module1": "x"})[:-600], cfb.write({"VBA": {"dir": vba.compress(projects.record(3, b"\x0f\x27"))}}),
])
def test_a_damaged_project_is_refused(data):
    with pytest.raises(Unsupported):
        vba.read(data)


def test_folders_that_hold_each_other():
    data = bytearray(cfb.write({"a": {"b": {}}}))
    at = data.index("b".encode("utf-16-le") + bytes(60))
    struct.pack_into("<I", data, at + 76, 1)
    with pytest.raises(Unsupported):
        cfb.read(bytes(data))


def test_a_small_file_does_not_fill_the_memory():
    """Each piece of 4,096 letters is stored in a few bytes."""
    piece = vba.compress(b"a" * 4096)[1:]
    with pytest.raises(Unsupported, match="too much text"):
        vba.decompress(b"\1" + piece * 100_000)


@pytest.mark.parametrize("code", [
    '"' * 3000 + "\n", "x = " + "(" * 3900 + "\n", "x = " + '"a" & ' * 600 + "\n", ("x = " + "1," * 1900 + "\n") * 40, ("a_" * 120 + " ") * 15 + "\n", ('x = "' + ":," * 1900 + '"\n') * 40, ("' " + "a." * 1900 + "\n") * 40, ":" * 3900 + "\n", ('x = "' + "[" * 3800 + '"\n') * 40, ('x = "' + "a " * 1900 + '"\n') * 40,
    ('x = "' + "\\" * 3800 + '"\n') * 40, ('x = "' + "=" * 3800 + '"\n') * 40, ('x = "' + "a.b" * 1200 + '"\n') * 40, ("Attribute x = " + " " * 3800 + "x\n") * 40, "x _\n" * 150, "x = 1\n" * 20_000, "".join(f"v{i} = {i + 1000}\n" for i in range(3000)), ('x = "' + "/a" * 1900 + '"\n') * 40,
])
def test_no_code_stops_the_clock(code):
    settings = Settings(known_names=KNOWN, find_names=False)
    start = time.process_time()
    vba_clean.clean_project(vba.write(vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, code)])), Finder(settings), settings, Report())
    assert time.process_time() - start < 60


@pytest.mark.parametrize("above,modules", [("Public MyProject As Object", 1500), ("", 1500), ("", 1)])
def test_many_macros_with_a_variable_named_like_the_project(above, modules):
    settings = Settings(find_names=False)
    code = above + "\n" + "Sub S()\ny = MyProject\nEnd Sub\n" * (6000 // modules)
    start = time.process_time()
    vba_clean.clean_project(vba.write(vba.Project(1252, 1, "MyProject", "", [], [vba.Module(f"M{n}", vba.MODULE, code) for n in range(modules)])), Finder(settings), settings, Report())
    assert time.process_time() - start < 60


def test_lines_that_excel_does_not_allow():
    settings = Settings(find_names=False)
    for code in ("x = " + "1" * 5000, "x _\n" * 500, "a" * 300):
        with pytest.raises(Unsupported, match="Excel allows"):
            vba_clean.clean_project(projects.project({"Module1": code}), Finder(settings), settings, Report())


def test_reading_the_code_loses_nothing():
    chance = random.Random(1)
    signs = ['"', "'", " ", "_", "\n", "#", "&H", "1", ".", "a", "Rem", "(", ")", "[", "]", ":", "=", "é", "Attribute ", " _\n", "\t"]
    for _ in range(300):
        code = "".join(chance.choice(signs) for _ in range(60))
        assert "".join(token.text for statement in vba_code.read(code) for token in statement.tokens) == code
