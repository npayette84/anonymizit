"""Tests for streaming OOXML anonymization (--numbers scale|jitter, large workbooks, and ERP IDs)."""

from __future__ import annotations

import io
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
import pytest
import xlsxwriter
from PIL import Image

from anonymizit import anonymize
from anonymizit.cli import main as cli_main
from anonymizit.engines import sheet_stream
from anonymizit.errors import Unsupported
from anonymizit.pictures import picture_id

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _sample_png() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (16, 16), (20, 90, 200)).save(buf, format="PNG")
    return buf.getvalue()


def _build_accounting_xlsx(path: Path, *, with_macros: bool = False, with_model: bool = False) -> bytes:
    """Build an invented .xlsx/.xlsm with DR/CR entries, formulas, PivotCache, metadata, comments, externalLink, and an image."""
    img_bytes = _sample_png()
    wb_ct = (
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        if with_macros
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    )
    content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="{wb_ct}"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
  <Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>
  <Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>
  <Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"""

    wb_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac">
  <mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="https://corp.example/personal/jane_doe/secret/"/></mc:Choice></mc:AlternateContent>
  <sheets>
    <sheet name="Entries" sheetId="1" r:id="rId1"/>
  </sheets>
  <calcPr calcId="191029"/>
</workbook>"""

    wb_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cellXfs count="4">
    <xf numFmtId="0"/>
    <xf numFmtId="14"/>
    <xf numFmtId="44"/>
    <xf numFmtId="10"/>
  </cellXfs>
</styleSheet>"""

    ss_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="11" uniqueCount="11">
  <si><t>PersNo.</t></si>
  <si><t>Full Name</t></si>
  <si><t>Posting Date</t></si>
  <si><t>DR/CR</t></si>
  <si><t>Amount in USD</t></si>
  <si><t>Tax Rate</t></si>
  <si><t>Claire Tremblay</t></si>
  <si><t>DR</t></si>
  <si><t>CR</t></si>
  <si><t>Marc Gagnon</t></si>
  <si><t>Boreal Freight Inc. invoice</t></si>
</sst>"""

    sheet1_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
      <c r="C1" t="s"><v>2</v></c>
      <c r="D1" t="s"><v>3</v></c>
      <c r="E1" t="s"><v>4</v></c>
      <c r="F1" t="s"><v>5</v></c>
    </row>
    <row r="2">
      <c r="A2" s="0"><v>100056</v></c>
      <c r="B2" t="s"><v>6</v></c>
      <c r="C2" s="1"><v>46024</v></c>
      <c r="D2" t="s"><v>7</v></c>
      <c r="E2" s="2"><v>1500.5</v></c>
      <c r="F2" s="3"><v>0.05</v></c>
      <c r="G2" t="s"><v>10</v></c>
    </row>
    <row r="3">
      <c r="A3" s="0"><v>100057</v></c>
      <c r="B3" t="s"><v>9</v></c>
      <c r="C3" s="1"><v>46024</v></c>
      <c r="D3" t="s"><v>8</v></c>
      <c r="E3" s="2"><v>-1500.5</v></c>
      <c r="F3" s="3"><v>0.05</v></c>
    </row>
    <row r="4"><c r="E4" s="2"><f>SUM(E2:E3)</f><v>0</v></c></row>
    <row r="5"><c r="E5" s="2"><f>SUMIF(D2:D3,"=DR",E2:E3)</f><v>1500.5</v></c></row>
    <row r="6"><c r="E6" s="2"><f>SUMIF(B2:B3,"=Claire Tremblay",E2:E3)</f><v>1500.5</v></c></row>
    <row r="7"><c r="E7" s="2"><f>ROUND(E2,2)+50000</f><v>51500.5</v></c></row>
  </sheetData>
</worksheet>"""

    pivot_def = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" r:id="rId1" refreshOnLoad="1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <cacheFields count="2">
    <cacheField name="Full Name"><sharedItems><s v="Claire Tremblay" u="1"/><s v="Marc Gagnon"/></sharedItems></cacheField>
    <cacheField name="Amount in USD"><sharedItems containsNumber="1" minValue="-1500.5" maxValue="1500.5"><n v="1500.5" f="0"/><n v="-1500.5"/></sharedItems></cacheField>
  </cacheFields>
</pivotCacheDefinition>"""

    pivot_def_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/>
</Relationships>"""

    pivot_rec = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2">
  <r><s v="Claire Tremblay / North"/><n v="1500.5"/></r>
  <r><x v="1"/><n v="-1500.5"/></r>
</pivotCacheRecords>"""

    core_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:creator>Paul Bouchard</dc:creator>
  <cp:lastModifiedBy>Sophie Roy</cp:lastModifiedBy>
</cp:coreProperties>"""

    persons_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
  <person displayName="Sophie Roy" id="{1}" userId="S::sophie.roy@boreal.example::123" providerId="AD"/>
</personList>"""

    comments_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Paul Bouchard</author></authors>
  <commentList><comment ref="E2" authorId="0"><text><t>Check with Paul Bouchard</t></text></comment></commentList>
</comments>"""

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", ss_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/calcChain.xml", "<calcChain/>")
        zf.writestr("xl/pivotCache/pivotCacheDefinition1.xml", pivot_def)
        zf.writestr("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", pivot_def_rels)
        zf.writestr("xl/pivotCache/pivotCacheRecords1.xml", pivot_rec)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("xl/persons/person.xml", persons_xml)
        zf.writestr("xl/comments1.xml", comments_xml)
        zf.writestr("xl/externalLinks/externalLink1.xml", "<externalLink/>")
        zf.writestr("xl/media/image1.png", img_bytes)
        if with_macros:
            zf.writestr("xl/vbaProject.bin", b"FAKE_VBA_BINARY")
        if with_model:
            zf.writestr("xl/model/item.data", b"FAKE_DATA_MODEL")

    return img_bytes


def _build_gl_vlookup_xlsx(path: Path) -> None:
    ct = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>"""
    wb = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Data" sheetId="1" r:id="rId1"/>
    <sheet name="GL Table" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"""
    ss = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="10" uniqueCount="10">
  <si><t>Co Code</t></si>
  <si><t>G/L acct</t></si>
  <si><t>Hierarchy ID:</t></si>
  <si><t>Boreal</t></si>
  <si><t>Boreal Consolidated</t></si>
  <si><t>ID</t></si>
  <si><t>Description</t></si>
  <si><t>Acct</t></si>
  <si><t>Boreal - North Bank - Corporate</t></si>
  <si><t>CASH</t></si>
</sst>"""
    s1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"><c r="A2"><v>2355</v></c><c r="B2"><v>100000</v></c><c r="C2" t="str"><f>VLOOKUP(B2,'GL Table'!$D$7:$F$8,3,FALSE)</f><v>CASH</v></c></row>
  </sheetData>
</worksheet>"""
    s2 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c><c r="C2" t="s"><v>4</v></c></row>
    <row r="7"><c r="D7" t="s"><v>5</v></c><c r="E7" t="s"><v>6</v></c><c r="F7" t="s"><v>7</v></c></row>
    <row r="8"><c r="D8"><v>100000</v></c><c r="E8" t="s"><v>8</v></c><c r="F8" t="s"><v>9</v></c></row>
  </sheetData>
</worksheet>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", ct)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb)
        zf.writestr("xl/_rels/workbook.xml.rels", rels)
        zf.writestr("xl/sharedStrings.xml", ss)
        zf.writestr("xl/worksheets/sheet1.xml", s1)
        zf.writestr("xl/worksheets/sheet2.xml", s2)


def test_scale_mode_preserves_balance_formulas_and_security(tmp_path: Path) -> None:
    src = tmp_path / "ledger.xlsx"
    dst1 = tmp_path / "out1.xlsx"
    dst2 = tmp_path / "out2.xlsx"
    orig_img = _build_accounting_xlsx(src)

    res1 = anonymize(
        src, dst1,
        numbers="scale", known_names=["Boreal Freight Inc. | Boreal"],
        find_names=False, ocr=False,
    )
    anonymize(
        src, dst2,
        numbers="scale", known_names=["Boreal Freight Inc. | Boreal"],
        find_names=False, ocr=False,
    )
    # Deterministic output with zeroed ZIP timestamps.
    assert dst1.read_bytes() == dst2.read_bytes()
    assert res1.report.replaced["NUMBER_MOVED"] == 2
    assert res1.report.replaced["REFERENCE"] == 2
    assert any("Sheet1!E7" in line for line in res1.report.to_review)
    assert any("Comments" in line for line in res1.report.hidden_parts)
    assert any("Links to other files" in line for line in res1.report.hidden_parts)
    assert res1.report.pictures_covered

    with zipfile.ZipFile(dst1, "r") as zf:
        names = set(zf.namelist())
        assert "xl/calcChain.xml" not in names
        assert "xl/comments1.xml" not in names
        assert "xl/persons/person.xml" not in names
        assert "xl/externalLinks/externalLink1.xml" not in names
        assert "calcChain.xml" not in zf.read("[Content_Types].xml").decode()
        assert "externalLink1.xml" not in zf.read("xl/_rels/workbook.xml.rels").decode()

        wb_txt = zf.read("xl/workbook.xml").decode()
        assert 'fullCalcOnLoad="1"' in wb_txt
        assert "jane_doe" not in wb_txt
        assert "absPath" not in wb_txt

        assert "Paul Bouchard" not in zf.read("docProps/core.xml").decode()
        assert zf.read("xl/media/image1.png") != orig_img
        assert zf.read("xl/media/image1.png").startswith(b"\x89PNG")

        ss_txt = zf.read("xl/sharedStrings.xml").decode()
        assert "Claire Tremblay" not in ss_txt
        assert "Marc Gagnon" not in ss_txt
        assert "Boreal" not in ss_txt
        assert "COMPANY_1" in ss_txt
        assert "PERSON_1" in ss_txt

        root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        cells = {c.attrib["r"]: c for c in root.findall(f".//{{{NS_MAIN}}}c")}

        # PersNo. pseudonymized to distinct 6-digit integers; date & percent preserved.
        a2 = cells["A2"].find(f"{{{NS_MAIN}}}v").text
        a3 = cells["A3"].find(f"{{{NS_MAIN}}}v").text
        assert a2 != "100056" and a3 != "100057" and a2 != a3
        assert len(a2) == 6 and len(a3) == 6
        assert cells["C2"].find(f"{{{NS_MAIN}}}v").text == "46024"
        assert cells["F2"].find(f"{{{NS_MAIN}}}v").text == "0.05"

        # Uniform scale preserves DR + CR == 0.
        e2 = float(cells["E2"].find(f"{{{NS_MAIN}}}v").text)
        e3 = float(cells["E3"].find(f"{{{NS_MAIN}}}v").text)
        assert abs(e2 - 1500.5) > 10.0
        assert e2 + e3 == pytest.approx(0.0, abs=1e-5)

        # Formulas preserved, cached <v> stripped, SUMIF criteria synced to Finder label.
        for ref in ("E4", "E5", "E6", "E7"):
            assert cells[ref].find(f"{{{NS_MAIN}}}v") is None
            assert cells[ref].find(f"{{{NS_MAIN}}}f") is not None
        assert cells["E4"].find(f"{{{NS_MAIN}}}f").text == "SUM(E2:E3)"
        assert cells["E5"].find(f"{{{NS_MAIN}}}f").text == 'SUMIF(D2:D3,"=DR",E2:E3)'
        assert cells["E6"].find(f"{{{NS_MAIN}}}f").text == 'SUMIF(B2:B3,"=PERSON_1",E2:E3)'
        assert cells["E7"].find(f"{{{NS_MAIN}}}f").text == "ROUND(E2,2)+50000"

        # The pivot cache keeps no records and no numbers, and Excel fills it in again when it opens the file.
        pdef = zf.read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
        assert "xl/pivotCache/pivotCacheRecords1.xml" not in names
        assert 'refreshOnLoad="1"' in pdef and 'saveData="0"' in pdef
        assert "Claire Tremblay" not in pdef
        assert "1500.5" not in pdef


def test_jitter_mode_scales_cells_independently(tmp_path: Path) -> None:
    src = tmp_path / "ledger.xlsx"
    dst = tmp_path / "out.xlsx"
    _build_accounting_xlsx(src)

    anonymize(src, dst, numbers="jitter", find_names=False, ocr=False)
    with zipfile.ZipFile(dst, "r") as zf:
        root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        cells = {c.attrib["r"]: c for c in root.findall(f".//{{{NS_MAIN}}}c")}
        e2 = float(cells["E2"].find(f"{{{NS_MAIN}}}v").text)
        e3 = float(cells["E3"].find(f"{{{NS_MAIN}}}v").text)
        assert abs(abs(e2) - abs(e3)) > 1.0


@pytest.mark.parametrize("mode", ["scale", "shift"])
def test_erp_four_digit_co_code_and_gl_vlookup_consistency(tmp_path: Path, mode: str) -> None:
    src = tmp_path / "gl.xlsx"
    dst = tmp_path / f"gl_{mode}.xlsx"
    _build_gl_vlookup_xlsx(src)

    anonymize(src, dst, numbers=mode, find_names=False, ocr=False)
    with zipfile.ZipFile(dst, "r") as zf:
        c1 = {c.attrib["r"]: c for c in ET.fromstring(zf.read("xl/worksheets/sheet1.xml")).findall(f".//{{{NS_MAIN}}}c")}
        c2 = {c.attrib["r"]: c for c in ET.fromstring(zf.read("xl/worksheets/sheet2.xml")).findall(f".//{{{NS_MAIN}}}c")}
        gl_data = c1["B2"].find(f"{{{NS_MAIN}}}v").text
        gl_table = c2["D8"].find(f"{{{NS_MAIN}}}v").text
        co_code = c1["A2"].find(f"{{{NS_MAIN}}}v").text

        assert gl_data != "100000"
        assert gl_data == gl_table
        assert len(gl_data) == 6
        assert co_code != "2355"
        assert len(co_code) == 4


def test_streaming_keep_picture_and_review_folder(tmp_path: Path) -> None:
    src = tmp_path / "pic.xlsx"
    dst = tmp_path / "out.xlsx"
    review = tmp_path / "review"
    img_bytes = _build_accounting_xlsx(src)

    res = anonymize(
        src, dst,
        numbers="scale", keep_pictures={picture_id(img_bytes)},
        review_folder=review, find_names=False, ocr=False,
    )
    assert res.report.pictures_kept == ["xl/media/image1.png"]
    assert not res.report.pictures_covered


def test_streaming_macro_and_data_model_refusals(tmp_path: Path) -> None:
    macro_src = tmp_path / "with_macros.xlsm"
    _build_accounting_xlsx(macro_src, with_macros=True)

    with pytest.raises(Unsupported, match="macros"):
        anonymize(macro_src, tmp_path / "out.xlsm", numbers="scale", macros="clean", find_names=False, ocr=False)

    # With --macros remove, outputs clean .xlsx without vbaProject.bin.
    out_xlsx = tmp_path / "clean.xlsx"
    res = anonymize(macro_src, out_xlsx, numbers="scale", macros="remove", find_names=False, ocr=False)
    assert any("Macros removed" in line for line in res.report.hidden_parts)
    with zipfile.ZipFile(out_xlsx, "r") as zf:
        assert "xl/vbaProject.bin" not in zf.namelist()
        assert "macroEnabled" not in zf.read("[Content_Types].xml").decode()

    model_src = tmp_path / "with_model.xlsx"
    _build_accounting_xlsx(model_src, with_model=True)
    with pytest.raises(Unsupported, match="data model"):
        anonymize(model_src, tmp_path / "model_out.xlsx", numbers="scale", find_names=False, ocr=False)


def test_large_xml_auto_routes_to_streaming_mode(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    src = tmp_path / "big.xlsx"
    dst = tmp_path / "big_out.xlsx"
    _build_accounting_xlsx(src)

    monkeypatch.setattr(sheet_stream, "MAX_XML", 100)
    res = anonymize(src, dst, numbers="shift", find_names=False, ocr=False)
    assert any("streaming mode" in line for line in res.report.limits)
    with zipfile.ZipFile(dst, "r") as zf:
        cells = {c.attrib["r"]: c for c in ET.fromstring(zf.read("xl/worksheets/sheet1.xml")).findall(f".//{{{NS_MAIN}}}c")}
        e2 = float(cells["E2"].find(f"{{{NS_MAIN}}}v").text)
        e3 = float(cells["E3"].find(f"{{{NS_MAIN}}}v").text)
        assert e2 + e3 == pytest.approx(0.0, abs=1e-5)


def test_cli_numbers_flag(tmp_path: Path) -> None:
    src = tmp_path / "cli_src.xlsx"
    dst = tmp_path / "cli_out.xlsx"
    _build_accounting_xlsx(src)

    code = cli_main([str(src), "-o", str(dst), "--numbers", "scale", "--no-models"])
    assert code == 0
    assert dst.is_file()
    with zipfile.ZipFile(dst, "r") as zf:
        cells = {c.attrib["r"]: c for c in ET.fromstring(zf.read("xl/worksheets/sheet1.xml")).findall(f".//{{{NS_MAIN}}}c")}
        e2 = float(cells["E2"].find(f"{{{NS_MAIN}}}v").text)
        e3 = float(cells["E3"].find(f"{{{NS_MAIN}}}v").text)
        assert e2 + e3 == pytest.approx(0.0, abs=1e-5)


@pytest.mark.parametrize("heading,format_kind,value,moves", [
    ("Prior Year Revenue", "GENERAL", 1234.5, True),
    ("Current Period Cost", "GENERAL", 99.5, True),
    ("Month Sales", "GENERAL", 5100, True),
    ("Quarter Revenue", "GENERAL", 5100, True),
    ("Fiscal Year Budget", "GENERAL", 5100, True),
    ("Period 1", "FINANCIAL_FMT", 5100, True),
    ("Month 3", "FINANCIAL_FMT", 5100, True),
    ("Year 2023", "FINANCIAL_FMT", 5100, True),
    ("Year", "GENERAL", 2023, False),
    ("Fiscal Year", "GENERAL", 2024, False),
    ("Period", "GENERAL", 7, False),
    ("Posting Date", "DATE", 45300, False),
    ("Units", "FINANCIAL_FMT", 12, False),
    ("Sales count", "GENERAL", 12, False),
    ("Tax rate", "GENERAL", 0.15, False),
    ("Phone", "GENERAL", 5145550199, False),
])
def test_a_word_of_time_says_which_amount(heading: str, format_kind: str, value: float, moves: bool) -> None:
    """A year, a period or a month in a heading says which amount it is. Only alone does it head the years and periods themselves."""
    from anonymizit.engines.sheet_classify import HeaderClassifier, NumberFormatKind, should_scale_number

    assert should_scale_number(value, NumberFormatKind[format_kind], HeaderClassifier().classify_header(heading)) is moves


def test_header_classifier_word_boundaries() -> None:
    """Short tokens like 'sin' and 'pin' must not misclassify Closing Balance or Shipping Cost."""
    from anonymizit.engines.sheet_classify import ColumnRole, HeaderClassifier

    hc = HeaderClassifier()
    assert hc.classify_header("Closing Balance") == ColumnRole.FINANCIAL
    assert hc.classify_header("Leasing Amount") == ColumnRole.FINANCIAL
    assert hc.classify_header("Shipping Cost") == ColumnRole.FINANCIAL
    assert hc.classify_header("SIN") == ColumnRole.PII_TEXT
    assert hc.classify_header("Employee PIN") == ColumnRole.PSEUDONYM_ID



def _build_charted_xlsx(path: Path) -> None:
    """A sheet with a listed name in its own name, and every kind of place that points to it."""
    book = xlsxwriter.Workbook(path)
    sheet = book.add_worksheet("Zentrix Payroll")
    for row, values in enumerate([["Client", "Amount", "Widgets", "Count", "Posted"], ["Zentrix", 1234.5, 4321, 17, 46024], ["Marlow", 987.25, 8765, 23, 46025]]):
        sheet.write_row(row, 0, values)
    sheet.set_column("E:E", None, book.add_format({"num_format": "yyyy-mm-dd"}))
    sheet.write_formula("B4", "=SUM(B2:B3)", None, 2221.75)
    sheet.conditional_format("B2:B3", {"type": "formula", "criteria": "='Zentrix Payroll'!$B2>5", "format": book.add_format({"bold": True})})
    other = book.add_worksheet("Summary")
    other.write_formula("A1", "='Zentrix Payroll'!B2", None, 1234.5)
    other.write_formula("A2", "=INDIRECT(\"'Zentrix Payroll'!B3\")", None, 987.25)
    other.write_url("A3", "internal:'Zentrix Payroll'!A1")
    other.insert_textbox("D2", "1234.5", {"textlink": "='Zentrix Payroll'!$B$2"})
    book.define_name("Total_paid", "='Zentrix Payroll'!$B$4")
    chart = book.add_chart({"type": "column"})
    chart.add_series({
        "name": "='Zentrix Payroll'!$A$2", "categories": "='Zentrix Payroll'!$A$2:$A$3", "values": "='Zentrix Payroll'!$B$2:$B$3",
        "categories_data": ["Zentrix", "Marlow"], "values_data": [1234.5, 987.25],
    })
    chart.set_title({"name": "Paid to Zentrix"})
    chart.set_y_axis({"max": 1234.5})
    other.insert_chart("H2", chart)
    book.close()


@pytest.mark.parametrize("mode", ["scale", "jitter"])
def test_charts_and_sheet_names_are_cleaned(tmp_path: Path, mode: str) -> None:
    src, dst = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    _build_charted_xlsx(src)
    result = anonymize(src, dst, numbers=mode, known_names=["Zentrix", "Marlow"], find_names=False, ocr=False)
    assert any(line.startswith("Charts have no saved copy of their cells") for line in result.report.to_review)
    assert any(line.startswith("Uniform scaling multiplies") for line in result.report.limits) is (mode == "scale")

    with zipfile.ZipFile(dst) as zf:
        held = {name: zf.read(name).decode("utf-8", "replace") for name in zf.namelist()}
    for name, text in held.items():
        for secret in ("Zentrix", "Marlow", "1234.5", "987.25", "2221.75"):
            assert secret not in text, (secret, name)

    # Everything that pointed to the sheet still does.
    book = openpyxl.load_workbook(dst)
    new = book.sheetnames[0]
    assert new != "Zentrix Payroll" and new.endswith(" Payroll") and book.sheetnames[1] == "Summary"
    assert book["Summary"]["A1"].value == f"='{new}'!B2"
    assert book["Summary"]["A2"].value == f"=INDIRECT(\"'{new}'!B3\")"
    assert book["Summary"]["A3"].hyperlink.location == f"'{new}'!A1"
    assert book.defined_names["Total_paid"].attr_text == f"'{new}'!$B$4"
    chart = held["xl/charts/chart1.xml"]
    assert f"<c:f>'{new}'!$B$2:$B$3</c:f>" in chart and "Cache" not in chart
    assert f"'{new}'!$B$2" in held["xl/drawings/drawing1.xml"]
    assert f"'{new}'!$B2" in held["xl/worksheets/sheet1.xml"].replace("&gt;", ">")


def test_two_sheets_of_one_name_stay_apart(tmp_path: Path) -> None:
    src, dst = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    book = xlsxwriter.Workbook(src)
    for name in ("Zentrix", "Zentrix Corp", "Total"):
        book.add_worksheet(name).write("A1", 1)
    book.get_worksheet_by_name("Total").write_formula("A1", "=Zentrix!A1+'Zentrix Corp'!A1+SUM('Zentrix:Zentrix Corp'!A1)")
    book.close()
    anonymize(src, dst, numbers="scale", known_names=["Zentrix Corp | Zentrix"], find_names=False, ocr=False)
    book = openpyxl.load_workbook(dst)
    one, two, _ = book.sheetnames
    assert one != two and "Zentrix" not in one + two
    assert book["Total"]["A1"].value.startswith(f"='{one}'!A1+'{two}'!A1")


@pytest.mark.parametrize("mode", ["scale", "jitter"])
def test_sheets_that_keep_the_name_excel_gave_them(tmp_path: Path, mode: str) -> None:
    """"Sheet1" is no ID. Taken for one, it was found again in the name of the part, sheet1.xml, and nothing was written."""
    src, dst = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    book = xlsxwriter.Workbook(src)
    book.add_worksheet().write_row("A1", ["Client", "Amount", "Zentrix", 1234.5])
    book.add_worksheet().write_formula("A1", "=Sheet1!D1*2", None, 2469)
    book.close()
    anonymize(src, dst, numbers=mode, known_names=["Zentrix"], find_names=False, ocr=False)
    book = openpyxl.load_workbook(dst)
    assert book.sheetnames == ["Sheet1", "Sheet2"]
    assert book["Sheet2"]["A1"].value == "=Sheet1!D1*2"
    assert book["Sheet1"]["C1"].value != "Zentrix"


def test_whole_numbers_that_stay_are_reported(tmp_path: Path) -> None:
    src = tmp_path / "in.xlsx"
    _build_charted_xlsx(src)
    report = anonymize(src, tmp_path / "out.xlsx", numbers="scale", known_names=["Zentrix", "Marlow"], find_names=False, ocr=False).report
    [line] = [line for line in report.to_review if line.startswith("Numbers that are still the real ones")]
    assert "Sheet1!C (2)" in line
    assert not any(place in line for place in ("Sheet1!B", "Sheet1!D", "Sheet1!E"))  # scaled, said to be a count, a date
    assert "4321" not in line and "Widgets" not in line

    kept = anonymize(src, tmp_path / "kept.xlsx", numbers="scale", hide_details=False, known_names=["Zentrix", "Marlow"], find_names=False, ocr=False).report
    assert not any("still the real ones" in line for line in kept.to_review)


@pytest.mark.parametrize("hide_details", [True, False])
def test_names_in_page_headers_are_cleaned(tmp_path: Path, hide_details: bool) -> None:
    """Excel writes the code of a place right in front of the word: &CZentrix. A font can also change inside a name."""
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write("A1", "Total")
    sheet.set_header('&LPage &P of &N&C&"Arial,Bold"&12Zentrix report&RZen&Btrix&B')
    sheet.set_footer("&CMarlow && Sons")
    chart = book.add_chart({"type": "column"})
    chart.add_series({"values": "=Data!$A$1:$A$2"})
    page = book.add_chartsheet("Picture")
    page.set_chart(chart)
    page.set_header("&CZentrix")
    book.close()
    out = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", hide_details=hide_details, known_names=["Zentrix", "Marlow"], find_names=False, ocr=False).output
    book = openpyxl.load_workbook(out)
    head, foot = book["Data"].oddHeader, book["Data"].oddFooter
    assert head.left.text == "Page &P of &N"
    assert head.center.text == "COMPANY_1 report" and head.center.size == 12 and head.center.font == "Arial,Bold"
    assert head.right.text.startswith("COMPANY_1") and "trix" not in head.right.text
    assert foot.center.text.startswith("COMPANY_2")
    with zipfile.ZipFile(out) as zf:
        assert b"&amp;CCOMPANY_1" in zf.read("xl/chartsheets/sheet1.xml")


def test_a_name_behind_a_header_code_is_a_leak(tmp_path: Path) -> None:
    from anonymizit.errors import LeakFound
    from anonymizit.finders.engine import Finder
    from anonymizit.settings import Settings

    with zipfile.ZipFile(tmp_path / "out.xlsx", "w") as zf:
        zf.writestr("xl/worksheets/sheet1.xml", "<worksheet><headerFooter><oddHeader>&amp;CZentrix</oddHeader></headerFooter></worksheet>")
    with pytest.raises(LeakFound):
        sheet_stream._check_stream(tmp_path / "out.xlsx", Finder(Settings(known_names=["Zentrix"], find_names=False)))


def _build_ids_xlsx(path: Path) -> None:
    book = xlsxwriter.Workbook(path)
    sheet = book.add_worksheet("People")
    sheet.write_row(0, 0, ["SIN", "Social insurance number", "Phone", "Employee #", "Manager", "No", "Department budget", "Amount"])
    sheet.write_row(1, 0, [123456782, 234567897, 5145550199, 70112, 8812, 1, 45000, 100])
    sheet.write_row(2, 0, [123456790, 234567905, 5145550188, 70113, 8813, 2, 55000, 200])
    sheet.write("A2", 123456782, book.add_format({"num_format": "000-000-000"}))
    sheet.autofilter("A1:H3")
    sheet.filter_column_list("A", ["123456782"])
    sheet.data_validation("J1", {"validate": "list", "source": ["123456782", "9"]})
    other = book.add_worksheet("Form")
    other.write_row(0, 0, ["SIN:", 123456782])
    book.close()


@pytest.mark.parametrize("mode", ["scale", "jitter"])
def test_id_numbers_stored_as_numbers_are_replaced(tmp_path: Path, mode: str) -> None:
    _build_ids_xlsx(tmp_path / "in.xlsx")
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers=mode, find_names=False, ocr=False)
    with zipfile.ZipFile(result.output) as zf:
        for name in zf.namelist():
            for real in (b"123456782", b"123456790", b"234567897", b"5145550199", b"70112", b"8812"):
                assert real not in zf.read(name), name
        xml = zf.read("xl/worksheets/sheet1.xml").decode()
    book = openpyxl.load_workbook(result.output)
    sin, *_, number, budget, amount = [cell.value for cell in book["People"][2]][:8]
    assert len(str(sin)) == 9 and book["Form"]["B1"].value == sin  # one person keeps one number
    assert f'<filter val="{sin}"/>' in xml and f'"{sin},9"' in book["People"].data_validations.dataValidation[0].formula1
    assert number == 1  # the number of a line says nothing about anybody
    assert budget == 45000 and amount != 100  # an amount of a department is no ID, so it is reported like before
    kept = [line for line in result.report.to_review if line.startswith("Numbers that are still the real ones")]
    assert len(kept) == 1 and "Sheet1!G (2)" in kept[0] and "Sheet1!A" not in kept[0]


def test_social_insurance_numbers_go_also_when_details_stay(tmp_path: Path) -> None:
    _build_ids_xlsx(tmp_path / "in.xlsx")
    out = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", hide_details=False, find_names=False, ocr=False).output
    sin, social, phone, *_, amount = [cell.value for cell in openpyxl.load_workbook(out)["People"][2]][:8]
    assert sin != 123456782 and social != 234567897
    assert phone == 5145550199 and amount == 100


@pytest.mark.parametrize("title", ["Payroll 2024", "Phone list", "Company name list", "Invoice"])
def test_a_title_does_not_hide_the_heading_of_an_id_column(tmp_path: Path, title: str) -> None:
    book = xlsxwriter.Workbook(tmp_path / "in.xlsx")
    sheet = book.add_worksheet("Data")
    sheet.write("A1", title)
    for row, values in enumerate([["SIN", "Amount"], [123456782, 100], [123456790, 200]], 2):
        sheet.write_row(row, 0, values)
    book.close()
    out = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", numbers="scale", find_names=False, ocr=False).output
    rows = [[cell.value for cell in row] for row in openpyxl.load_workbook(out).worksheets[0].iter_rows(min_row=4)]
    assert 123456782 not in rows[0] and rows[1][1] == pytest.approx(2 * rows[0][1])
    factor = rows[0][1] / 100
    assert rows[0][0] != pytest.approx(123456782 * factor)  # it is no amount, so it does not move like one


def test_which_headings_stand_over_ids() -> None:
    from anonymizit.engines.sheet_classify import HeaderClassifier

    floor = HeaderClassifier().id_floor
    assert [floor(head) for head in ("SIN", "S.S.N. / SIN #", "Numéro d'assurance sociale", "NAS", "Manager", "Co Code")] == [1] * 6
    assert [floor(head) for head in ("Phone", "Employee #", "Passport number", "No", "Invoice number")] == [10_000] * 5
    assert [floor(head) for head in ("Social security", "Department budget", "Amount", "Contact count", "Units", "Year", "Widgets", "")] == [None] * 8


@pytest.mark.parametrize("ids", [range(1, 10), range(10, 100)])
def test_every_number_of_one_length_in_use(ids: range) -> None:
    """When every number of a length is an ID, the last one can find only itself free. It used to look for another forever."""
    from anonymizit.engines.sheet_classify import IDPseudonymizer

    for salt in range(60):
        pseudonymizer = IDPseudonymizer(str(salt))
        new = [pseudonymizer.pseudonymize_int(value) for value in ids]
        assert sorted(new) == list(ids)  # one to one, and of the same length
        assert all(n != old for n, old in zip(new[:-1], ids[:-1], strict=True))  # only the last can be left without another


@pytest.mark.parametrize("code,kind", [
    ("[$-409]m/d/yyyy", "DATE"),
    ("[$-409]mmm-yy", "DATE"),
    ("[$-F800]dddd, mmmm dd, yyyy", "DATE"),
    ("[$-409]h:mm:ss AM/PM", "DATE"),
    ("[$-409]mmmmm", "DATE"),
    ("[$-1009]mmmm d, yyyy", "DATE"),
    ('yyyy"$"', "DATE"),
    ("mmm", "DATE"),
    ("mmmm", "DATE"),
    ("d", "DATE"),
    ("[h]:mm", "DATE"),
    ("mm:ss.0", "DATE"),
    ("m/d/yyyy;@", "DATE"),
    ('[$-411]ggge"年"m"月"d"日"', "DATE"),
    ("[$-404]e/m/d", "DATE"),
    ("0.00E+00", "FINANCIAL_FMT"),
    ('#,##0.00" (100%)"', "FINANCIAL_FMT"),
    ("0.00%", "PERCENT"),
    ("0 [$kr-41D]", "FINANCIAL_FMT"),
    ("[$USD] 0", "FINANCIAL_FMT"),
    ("[$€-407] #,##0.00", "FINANCIAL_FMT"),
    ('#,##0.00 "$"', "FINANCIAL_FMT"),
    ("\\$#,##0", "FINANCIAL_FMT"),
    ("#,##0", "FINANCIAL_FMT"),
    ("0.00", "FINANCIAL_FMT"),
    ("_-* #,##0.00_-", "FINANCIAL_FMT"),
    ("[Red]-#,##0", "FINANCIAL_FMT"),
    ("$#,##0;($#,##0)", "FINANCIAL_FMT"),
    ("[$-409]#,##0", "FINANCIAL_FMT"),
    ('#,##0" days"', "FINANCIAL_FMT"),
    ('$#,##0" per day"', "FINANCIAL_FMT"),
    ('0.0"x"', "FINANCIAL_FMT"),
    ("General", "GENERAL"),
    ("0", "INTEGER_FMT"),
    ("00000", "INTEGER_FMT"),
])
def test_what_a_number_format_says(code: str, kind: str) -> None:
    """A language tag such as [$-409] made a date an amount, and a % in quotes made an amount a percent."""
    from anonymizit.engines.sheet_classify import NumberFormatKind, classify_format_code

    assert classify_format_code(164, code) == NumberFormatKind[kind]
