"""Leaks that were there once, each with a file made to show it. None may come back.

Every file is invented and built here, and no language model is needed.
"""

import io
import re
import unicodedata
import zipfile

import docx
import pptx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE
from pptx.util import Inches

from anonymizit import AnonymizitError, Unsupported, anonymize, cli, codes, ocr

OPTIONS = {"find_names": False, "ocr": False}
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SALARY = "Quill Demo Ltd. pays Jean Dupuis $187,500 on March 4, 2024. Write to a.b@demo.example."
SECRETS = ("Quill", "Dupuis", "187,500", "March 4", "a.b@demo", "514-555")


# --- helpers ---------------------------------------------------------------------------------------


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
    held["[Content_Types].xml"] = held["[Content_Types].xml"].replace(
        b"</Types>", f'<Override PartName="/{name}" ContentType="{content_type}"/></Types>'.encode()
    )
    folder, base = owner.rsplit("/", 1)
    rels = f"{folder}/_rels/{base}.rels"
    held[rels] = held[rels].replace(b"</Relationships>", f'<Relationship Id="rId990" Type="{kind}" Target="/{name}"/></Relationships>'.encode())


def survivors(source, secrets, refusal_is_fine=False, **options):
    """What a reader of the result can still pull out."""
    target = source.with_name("out" + source.suffix)
    try:
        result = anonymize(source, target, **{**OPTIONS, **options})
    except AnonymizitError:
        if refusal_is_fine:
            return []
        raise
    if source.suffix in {".docx", ".pptx"}:
        raw = [d.decode("utf-8", "ignore") for d in parts(result.output).values()]
        text = "\n".join(raw + [re.sub(r"<[^>]+>", "", r) for r in raw])
    else:
        text = result.output.read_bytes().replace(b"\0", b"").decode("utf-8", "ignore")
    return [s for s in secrets if s in text]


def word(tmp_path, *inner):
    d = docx.Document()
    for xml in inner:
        d.element.body.insert(len(d.element.body) - 1, parse_xml(f'<w:p {nsdecls("w", "r")}>{xml}</w:p>'))
    d.save(tmp_path / "in.docx")
    return tmp_path / "in.docx"


def run(text):
    return f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>'


def field(code, shown="x"):
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve">{code}</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run(shown) + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


@pytest.fixture
def slide(tmp_path):
    def make(build=lambda s: None):
        p = pptx.Presentation()
        s = p.slides.add_slide(p.slide_layouts[5])
        s.shapes.title.text = "Results"
        build(s)
        p.save(tmp_path / "in.pptx")
        return tmp_path / "in.pptx"

    return make


# --- whole files that pass through untouched ---------------------------------------------------------


def test_word_file_saved_as_strict_open_xml(tmp_path):
    """Word offers "Strict Open XML Document" when it saves a .docx. Its XML names are different."""

    def strict(held):
        for name in [n for n in held if n.endswith((".xml", ".rels"))]:
            for old, new in (
                (b"http://schemas.openxmlformats.org/wordprocessingml/2006/main", b"http://purl.oclc.org/ooxml/wordprocessingml/main"),
                (b"http://schemas.openxmlformats.org/officeDocument/2006/relationships", b"http://purl.oclc.org/ooxml/officeDocument/relationships"),
                (b"http://schemas.openxmlformats.org/drawingml/2006/main", b"http://purl.oclc.org/ooxml/drawingml/main"),
            ):
                held[name] = held[name].replace(old, new)

    assert survivors(rebuilt(word(tmp_path, run(SALARY)), strict), SECRETS) == []


@pytest.mark.parametrize("encoding", ["utf-16", "utf-16-le", "utf-32"])
def test_text_file_in_another_encoding(tmp_path, encoding):
    """Notepad and many exports write UTF-16. Even a listed name stays."""
    source = tmp_path / "in.txt"
    source.write_bytes(SALARY.encode(encoding))
    assert survivors(source, SECRETS, known_names=["person: Jean Dupuis"]) == []


# --- Office: places that are never searched -----------------------------------------------------------


def test_dropdown_list(tmp_path):
    source = word(tmp_path, f'<w:sdt><w:sdtPr><w:alias w:val="Jean Dupuis"/><w:dropDownList><w:listItem w:displayText="Quill Demo Ltd." w:value="514-555-0134"/></w:dropDownList></w:sdtPr><w:sdtContent>{run("Choose a client")}</w:sdtContent></w:sdt>')
    assert survivors(source, SECRETS) == []


def test_date_picker(tmp_path):
    source = word(tmp_path, f'<w:sdt><w:sdtPr><w:date w:fullDate="2024-03-04T00:00:00Z"/></w:sdtPr><w:sdtContent>{run("March 4, 2024")}</w:sdtContent></w:sdt>')
    assert survivors(source, ["2024-03-04", "March 4"]) == []


@pytest.mark.parametrize("code", [' XE "Dupuis, Jean: $187,500" ', ' TC "Quill Demo Ltd." ', ' IF "Jean Dupuis" = "x" "a" "b" '])
def test_field_codes(tmp_path, code):
    assert survivors(word(tmp_path, field(code)), SECRETS) == []


def test_simple_field_with_an_address(tmp_path):
    source = word(tmp_path, f'<w:fldSimple w:instr=" HYPERLINK &quot;mailto:a.b@demo.example&quot; ">{run("write to us")}</w:fldSimple>')
    assert survivors(source, SECRETS) == []


def test_legacy_form_field(tmp_path):
    source = word(tmp_path, '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:helpText w:type="text" w:val="Ask Jean Dupuis at 514-555-0134"/><w:ddList><w:listEntry w:val="Quill Demo Ltd."/></w:ddList></w:ffData></w:fldChar></w:r>')
    assert survivors(source, SECRETS) == []


def test_link_tooltip(tmp_path):
    source = word(tmp_path, f'<w:hyperlink w:anchor="x" w:tooltip="Jean Dupuis, 514-555-0134">{run("here")}</w:hyperlink>')
    assert survivors(source, SECRETS) == []


def test_table_description(tmp_path):
    d = docx.Document()
    t = d.add_table(1, 1)
    t._tbl.tblPr.append(parse_xml(f'<w:tblDescription {nsdecls("w")} w:val="Jean Dupuis earns $187,500"/>'))
    d.save(tmp_path / "in.docx")
    assert survivors(tmp_path / "in.docx", SECRETS) == []


def test_signature_line(tmp_path):
    source = word(tmp_path, '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><o:signatureline o:suggestedsigner="Jean Dupuis" o:suggestedsigneremail="a.b@demo.example"/></v:shape></w:pict></w:r>')
    assert survivors(source, SECRETS) == []


def test_picture_name(slide, picture):
    def build(s):
        s.shapes.add_picture(picture(), 0, 0).name = "Jean Dupuis 514-555-0134"

    assert survivors(slide(build), SECRETS) == []


@pytest.fixture
def picture():
    from PIL import Image

    def make():
        out = io.BytesIO()
        Image.new("RGB", (60, 60), "#c22").save(out, "PNG")
        out.seek(0)
        return out

    return make


def test_hidden_text_through_a_style(tmp_path):
    source = word(tmp_path, '<w:pPr><w:pStyle w:val="Hid"/></w:pPr>' + run("Hidden remark on the merger"))
    rebuilt(source, lambda held: held.update({"word/styles.xml": held["word/styles.xml"].replace(b"</w:styles>", b'<w:style w:type="paragraph" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr><w:vanish/></w:rPr></w:style></w:styles>')}))
    assert survivors(source, ["Hidden remark"]) == []


def test_comments_are_removed(tmp_path):
    """The README lists comments among what is "always removed"."""
    d = docx.Document()
    p = d.add_paragraph("Visible.")
    d.add_comment(p.runs[0], text="Do not tell them that the plant is closing", author="Jean Dupuis")
    d.save(tmp_path / "in.docx")
    assert survivors(tmp_path / "in.docx", ["plant is closing"]) == []


@pytest.mark.parametrize("between", [
    '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>',
    '<w:sym w:font="Wingdings" w:char="F028"/>',
    '<w:footnoteReference w:id="1"/>',
])
def test_two_values_with_a_mark_between_them(tmp_path, between):
    """The mark was read as nothing, so both values ran together and neither was found."""
    source = word(tmp_path, run("Jean Dupuis") + f"<w:r>{between}</w:r>" + run("514-555-0142"))
    assert survivors(source, ["Dupuis", "555-0142"], known_names=["person: Jean Dupuis"]) == []


@pytest.mark.parametrize("part, end, inside", [
    ("word/settings.xml", b"</w:settings>", b'<w:attachedSchema w:val="http://intranet.dupuis.example/hr"/>'),
    ("word/settings.xml", b"</w:settings>", b'<w:captions><w:caption w:name="Dupuis"/></w:captions>'),
    ("word/styles.xml", b"</w:styles>", b'<w:style w:type="paragraph" w:styleId="Dupuis"><w:name w:val="Dupuis Heading"/></w:style>'),
])
def test_names_in_settings_and_styles(tmp_path, part, end, inside):
    source = rebuilt(word(tmp_path, run("Hello")), lambda held: held.update({part: held[part].replace(end, inside + end)}))
    assert survivors(source, ["dupuis", "Dupuis"]) == []


@pytest.mark.parametrize("inside", [
    '<w:pPr><w:pStyle w:val="dupuis"/></w:pPr>',
    '<w:r xmlns:x="urn:x" x:schema="http://purl.org/dupuis/1" x:b="http://schemas.dupuis.example/1" x:c="urn:schemas-dupuis" x:e="http://www.w3.org/People/dupuis/" x:d="{dupuis}"><w:t>Hello</w:t></w:r>',
    '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" v:owner="dupuis"/></w:pict></w:r>',
    '<w:pPr><w:framePr w:wrap="around"/></w:pPr><w:r><w:rPr><w:rStyle w:val="dupuis"/></w:rPr><w:t>Hello</w:t></w:r>',
    '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="dupuis" v:owner="dupuis" style="dupuis" stroked="f"/></w:pict></w:r>',
])
def test_a_name_in_small_letters_in_an_attribute(tmp_path, inside):
    """It looked like a word of the file format, so it was neither cleaned nor noticed by the last check."""
    assert survivors(word(tmp_path, inside), ["dupuis"], known_names=["person: Jean Dupuis | Dupuis"]) == []


def test_a_name_in_front_of_a_list_item(tmp_path):
    level = b'<w:lvlText w:val="dupuis"/>'
    source = rebuilt(word(tmp_path, run("Hello")), lambda held: held.update({"word/numbering.xml": re.sub(rb"<w:lvlText [^>]*/>", level, held["word/numbering.xml"], count=1)}))
    assert level in parts(source)["word/numbering.xml"]
    assert survivors(source, ["dupuis"], known_names=["Dupuis"]) == []


def test_words_of_the_file_format_stay(tmp_path):
    """A company called Square is no reason to break wrap="square"."""
    source = word(tmp_path, '<w:pPr><w:pBdr><w:top w:val="single" w:sz="4"/></w:pBdr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:highlight w:val="darkGreen"/></w:rPr><w:t>Hello</w:t></w:r>')
    known = ["Single", "Center", "person: Joe Green | Green", "Space", "Creator", "Title", "Modified"]
    assert survivors(source, ['"single"', '"center"', '"darkGreen"'], known_names=known) == ['"single"', '"center"', '"darkGreen"']


def test_a_modern_text_box_stays_one(tmp_path):
    """Word asks for wps there. It is no company called WPS."""
    box = '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:t>Hello</w:t></mc:Choice></mc:AlternateContent></w:r>'
    assert survivors(word(tmp_path, box), ['Requires="wps"'], known_names=["WPS"]) == ['Requires="wps"']


@pytest.mark.parametrize("inside", [
    '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="dupuis"><w:t>Hello</w:t></mc:Choice></mc:AlternateContent></w:r>',
    '<w:r xmlns:dupuis="urn:x" dupuis:a="1"><w:t>Hello</w:t></w:r>',
    '<w:r xmlns:x="http://dupuis.example/x" x:a="1"><w:t>Hello</w:t></w:r>',
    '<w:r><dupuis xmlns="urn:x"/><w:t>Hello</w:t></w:r>',
    '<w:r><x:dupuis xmlns:x="http://www.w3.org/1999/xhtml"/><w:t>Hello</w:t></w:r>',
    '<w:r xmlns:x="http://www.w3.org/1999/xhtml" x:dupuis="1"><w:t>Hello</w:t></w:r>',
    '<w:r xmlns:x="http://purl.org/dupuis/1" x:a="1"><w:t>Hello</w:t></w:r>',
    '<w:r xmlns:x="http://schemas.dupuis.example/1" x:a="1"><w:t>Hello</w:t></w:r>',
])
def test_a_name_in_the_markup_itself(tmp_path, inside):
    """Such names cannot always be taken out, but the file may not be written with them."""
    assert survivors(word(tmp_path, inside), ["dupuis"], refusal_is_fine=True, known_names=["person: Jean Dupuis | Dupuis"]) == []


HIDING_PLACES = """
<w:p dupuis="1"/>
<w:p w:dupuis="1"/>
<w:dupuis/>
<x:a xmlns:x="http://schemas.openxmlformats.org/dupuis/2006/main"/>
<x:a xmlns:x="urn:schemas-microsoft-com:dupuis"/>
<x:a xmlns:x="http://www.w3.org/2001/dupuis"/>
<x:a xmlns:x="http://x.example/a'dupuis"/>
<x:a xmlns:x="urn:x" x:uri="http://schemas.microsoft.com/office/dupuis/2010"/>
<dupuis1:a xmlns:dupuis1="urn:x"/>
<x:a xmlns:x="urn:x"><!--dupuis--></x:a>
<x:a xmlns:x="urn:x"><?dupuis a?></x:a>
<x:a xmlns:x="urn:x"><?a dupuis?></x:a>
<x:a xmlns:x="urn:x"><![CDATA[dupuis]]></x:a>
<w:p><w:r><w:rPr><w:rFonts w:ascii="DUPUIS+Arial"/></w:rPr></w:r></w:p>
<w:p><w:r><w:rPr><w:rFonts w:ascii="DupuisSans+Bold"/></w:rPr></w:r></w:p>
"""


@pytest.mark.parametrize("part", ["word/document.xml", "word/styles.xml", "word/_rels/document.xml.rels"])
@pytest.mark.parametrize("inside", HIDING_PLACES.strip().splitlines())
def test_no_place_in_the_file_hides_a_name(tmp_path, part, inside):
    """Whatever cannot be cleaned has to stop the file. A name in the wrong place went through without a word."""

    def change(held):
        text = held[part].decode("utf-8").replace("<Relationships ", f'<Relationships xmlns:w="{W}" ')
        held[part] = re.sub(r"(</w:body>|</w:styles>|</Relationships>)", lambda m: inside + m[1], text).encode("utf-8")
        assert inside.encode("utf-8") in held[part]

    source = rebuilt(word(tmp_path, run("Hello")), change)
    assert survivors(source, ["dupuis", "Dupuis", "DUPUIS"], refusal_is_fine=True, known_names=["person: Jean Dupuis | Dupuis"]) == []


@pytest.mark.parametrize("address, stays", [
    ("http://www.w3.org/media", False),
    ("http://purl.org/dc/media", False),
    ("http://schemas.openxmlformats.org/media", False),
    ("urn:schemas-microsoft-com:media", False),
    ("http://schemas.openxmlformats.org/officeDocument/2006/media", False),
    ("http://www.w3.org/514-555-0134", False),
    ("http://schemas.microsoft.com/2014/514-555-0134", False),
    ("http://schemas.microsoft.com/office/2007/relationships/media", True),
])
def test_only_real_addresses_of_the_format_stay(tmp_path, address, stays):
    source = word(tmp_path, run("Call 514-555-0134."), f'<w:r xmlns:x="urn:x" x:schema="{address}"><w:t>Hello</w:t></w:r>')
    assert bool(survivors(source, [address], refusal_is_fine=True, known_names=["Media Ltd | Media"])) == stays


@pytest.mark.parametrize("name", ["HTML Dupuis", "Medium List Dupuis"])
def test_a_style_that_only_starts_like_one_of_word(tmp_path, name):
    style = f'<w:style w:type="paragraph" w:styleId="x"><w:name w:val="{name}"/></w:style></w:styles>'.encode()
    source = rebuilt(word(tmp_path, run("Hello")), lambda held: held.update({"word/styles.xml": held["word/styles.xml"].replace(b"</w:styles>", style)}))
    assert survivors(source, ["Dupuis"], known_names=["person: Jean Dupuis | Dupuis"]) == []


def test_a_part_that_is_listed_in_other_capitals(tmp_path):
    """Its type was lost, so the last check did not see the part, although it was in the result."""
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "Hello"
    d.save(tmp_path / "in.docx")

    def change(held):
        types = held["[Content_Types].xml"]
        assert b"/word/header1.xml" in types
        held["[Content_Types].xml"] = types.replace(b"/word/header1.xml", b"/word/HEADER1.xml")
        held["word/header1.xml"] = held["word/header1.xml"].replace(b"</w:hdr>", b"<dupuis/></w:hdr>")

    assert survivors(rebuilt(tmp_path / "in.docx", change), ["dupuis"], refusal_is_fine=True, known_names=["person: Jean Dupuis | Dupuis"]) == []


@pytest.mark.parametrize("name, inside", [("Lang", '<x:lang xmlns:x="urn:x"/>'), ("Title", '<w:r xmlns:x="urn:x" x:title="1"/>'), ("Space", '<space xmlns=""/>')])
def test_a_name_that_is_also_a_word_of_xml(tmp_path, name, inside):
    """xml:lang and dc:title are words of the format. The same words in a namespace of somebody's own are not."""
    from anonymizit.errors import LeakFound

    with pytest.raises(LeakFound):
        survivors(word(tmp_path, inside), [], known_names=[f"person: {name}"])


def test_the_kind_of_a_font_stays(tmp_path):
    """Word writes swiss for Arial and Calibri. With a customer called Swiss, the file would no longer open."""
    font = b'<w:font w:name="Arial"><w:family w:val="swiss"/><w:altName w:val="Swiss Sans"/></w:font></w:fonts>'
    source = rebuilt(word(tmp_path, run("Hello")), lambda held: held.update({"word/fontTable.xml": held["word/fontTable.xml"].replace(b"</w:fonts>", font)}))
    assert survivors(source, ['"swiss"', "Swiss Sans"], known_names=["Swiss Life | Swiss"]) == ['"swiss"']


def test_words_that_the_schemas_do_not_list_stay(slide, tmp_path):
    timing = b'<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:strVal val="visible"/><p:animEffect filter="dissolve"/></p:timing></p:sld>'
    source = rebuilt(slide(), lambda held: held.update({"ppt/slides/slide1.xml": held["ppt/slides/slide1.xml"].replace(b"</p:sld>", timing)}))
    assert survivors(source, ['"visible"', '"dissolve"'], known_names=["Visible", "Dissolve"]) == ['"visible"', '"dissolve"']
    assert survivors(word(tmp_path, run("Hello")), ['"header"'], known_names=["Header"]) == ['"header"']


def test_a_marker_in_a_chart_stays(slide):
    def build(s):
        data = CategoryChartData()
        data.categories = ["A", "B"]
        data.add_series("Sales", (1, 2))
        chart = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, 0, 0, Inches(4), Inches(3), data).chart
        chart.plots[0].series[0].marker.style = XL_MARKER_STYLE.STAR

    assert survivors(slide(build), ['val="star"'], known_names=["Star Inc."]) == ['val="star"']


def test_a_drawing_part_with_another_ending(tmp_path):
    drawing = b'<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape alt="Jean Dupuis"><v:textbox><div>Jean Dupuis, a.b@demo.example</div></v:textbox></v:shape></xml>'

    def change(held):
        kind = "application/vnd.openxmlformats-officedocument.vmlDrawing"
        add_part(held, "word/drawing.dat", drawing, kind, "word/document.xml", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing")

    source = rebuilt(word(tmp_path, run("Hello")), change)
    assert survivors(source, ["Dupuis", "a.b@demo"], known_names=["person: Jean Dupuis"]) == []
    assert "word/drawing.dat" in parts(tmp_path / "out.docx")


def test_a_font_with_the_name_of_the_company(tmp_path):
    source = word(tmp_path, '<w:r><w:rPr><w:rFonts w:ascii="BorealSans" w:hAnsi="boreal" w:cs="Borealsans" w:eastAsia="BOREALSans"/></w:rPr><w:t>Hello</w:t></w:r>')
    assert survivors(source, ["BorealSans", "boreal", "Borealsans", "BOREAL"], known_names=["Boreal"]) == []


@pytest.mark.parametrize("font", ["Dupuis+Fils", "DupuisSans+Bold", "DUPUIS+Arial", "+33 6 12 34 56 78"])
def test_a_font_name_with_a_plus_sign(tmp_path, font):
    source = word(tmp_path, run("Call +33 6 12 34 56 78."), f'<w:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="+mn-lt"/></w:rPr><w:t>Hello</w:t></w:r>')
    known = ["person: Jean Dupuis | Dupuis", "Dupuis+Fils"]
    assert survivors(source, [font, "+mn-lt"], known_names=known) == ["+mn-lt"]


def test_words_in_neighbouring_cells_are_no_name(tmp_path):
    """Each cell is harmless, and the file was refused because the two together read like a name."""
    d = docx.Document()
    row = d.add_table(1, 4).rows[0]
    for cell, text in zip(row.cells, ("Gold", "Silver", "Lake", "River")):
        cell.text = text
    d.save(tmp_path / "in.docx")
    assert survivors(tmp_path / "in.docx", ["Silver", "Lake"], known_names=["Silver Lake"]) == ["Silver", "Lake"]


def test_choice_in_an_old_form_stays_readable(tmp_path):
    """A field goes, but what the reader saw in it has to stay."""
    choices = '<w:ffData><w:ddList><w:result w:val="1"/><w:listEntry w:val="Approved"/><w:listEntry w:val="Refused"/></w:ddList></w:ffData>'
    source = word(tmp_path, run("Decision: ") + field(" FORMDROPDOWN ", "").replace('<w:fldChar w:fldCharType="begin"/>', f'<w:fldChar w:fldCharType="begin">{choices}</w:fldChar>'))
    assert survivors(source, ["Refused", "Approved"]) == ["Refused"]


# --- Office: parts that are kept without a look ---------------------------------------------------------


@pytest.mark.parametrize("ending", ["mkv", "3gp", "flac", "ogg", "aiff", "asf", "mts", "glb"])
def test_film_sound_or_model_inside_a_deck(slide, ending):
    source = rebuilt(slide(), lambda held: add_part(held, f"ppt/media/media1.{ending}", b"SECRETFILM" * 40, "application/octet-stream", "ppt/slides/slide1.xml", OFFICE + "/video"))
    assert survivors(source, ["SECRETFILM"], refusal_is_fine=True) == []


def test_ink_signature(tmp_path):
    ink = b'<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:trace>1391 2210, 7768 2214</inkml:trace></inkml:ink>'
    source = rebuilt(word(tmp_path, run("Signed")), lambda held: add_part(held, "word/ink/ink1.xml", ink, "application/inkml+xml", "word/document.xml", OFFICE + "/customXml"))
    assert survivors(source, ["1391 2210"]) == []


def test_sensitivity_label_names_the_organization(tmp_path):
    label = b'<clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"><clbl:label id="{1}" siteId="{0f0f0f0f-1111-2222-3333-444444444444}"/></clbl:labelList>'
    source = rebuilt(word(tmp_path, run("Hello")), lambda held: held.update({"docMetadata/LabelInfo.xml": label}))
    assert survivors(source, ["0f0f0f0f-1111"]) == []


# --- charts and slide comments -----------------------------------------------------------------------


def _chart(s, kind, data):
    s.shapes.add_chart(kind, 0, 0, Inches(4), Inches(3), data)


def test_scatter_chart(slide):
    data = XyChartData()
    data.add_series("S").add_data_point(187512, 10)
    assert survivors(slide(lambda s: _chart(s, XL_CHART_TYPE.XY_SCATTER, data)), ["187512"]) == []


def test_chart_with_numbers_as_categories(slide):
    data = CategoryChartData()
    data.categories = [7731942, 7731943]
    data.add_series("S", (1, 2))
    assert survivors(slide(lambda s: _chart(s, XL_CHART_TYPE.LINE, data)), ["7731942"]) == []


def test_chart_labels_taken_from_cells(slide):
    data = CategoryChartData()
    data.categories = ["a", "b"]
    data.add_series("S", (1, 2))
    more = (
        b'<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange>'
        b"<c15:f>Sheet1!$D$2</c15:f><c15:dlblRangeCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Jean Dupuis $187,500</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst></c:ser>"
    )

    def change(held):
        name = next(n for n in held if n.startswith("ppt/charts/chart"))
        held[name] = held[name].replace(b"</c:ser>", more, 1)

    assert survivors(rebuilt(slide(lambda s: _chart(s, XL_CHART_TYPE.LINE, data)), change), SECRETS) == []


def test_slide_comment_date(slide):
    note = b'<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cm authorId="0" dt="2024-03-04T09:00:00" idx="1"><p:pos x="1" y="1"/><p:text>Fine</p:text></p:cm></p:cmLst>'
    source = rebuilt(slide(), lambda held: add_part(held, "ppt/comments/comment1.xml", note, "application/vnd.openxmlformats-officedocument.presentationml.comments+xml", "ppt/slides/slide1.xml", OFFICE + "/comments"))
    assert survivors(source, ["2024-03-04"]) == []


# --- names on the list, written another way -----------------------------------------------------------


@pytest.mark.parametrize("text, secret", [
    ("HELENE COTE signs.", "HELENE"),
    ("Helene Cote signs.", "Helene"),
    (unicodedata.normalize("NFD", "Hélène Côté signs."), unicodedata.normalize("NFD", "Hélène")),
    ("Zentrix\u00adon signs.", "Zentrix"),
    ("Zen\u200btrixon signs.", "trixon"),
    ("The Gri\ufb03n plant.", "Gri\ufb03n"),
    ("The offer of Zentri-\nxon was kept.", "xon"),
    ("Z E N T R I X O N", "Z E N"),
    ("Ze nt ri xon signs.", "nt ri"),
    ("Zent rixon signs.", "Zent"),
    ("Zentrixo n's plan.", "Zentrixo"),
    ("The plant of Zentri\nxon closes.", "Zentri"),
    ("ZE NT RI XON signs.", "NT RI"),
    ("Boreal F reight signs.", "reight"),
    ("H.C.D. signs.", "H.C"),
    ("W E I ß M A N N signs.", "M A N N"),
    ("BorealFreight signs.", "Freight"),
    ("Griffin2 signs.", "Griffin"),
    ("Boreal - Freight signs.", "Freight"),
])
def test_listed_name_written_another_way(tmp_path, text, secret):
    source = tmp_path / "in.txt"
    source.write_text(text, encoding="utf-8")
    assert survivors(source, [secret], known_names=["person: Hélène Côté", "Zentrixon", "Griffin", "HCD", "Weißmann", "Boreal Freight"]) == []


PHONES = """
514-555-0142 | (514) 555-0142 | 514 \u00b7 555 \u00b7 0142 | 514\u2022555\u20220142 | (514)555-0142 | 1 (514) 555-0142 | +33 (0)1 42 68 53 00 | 0033142685300 | Tel. 555-0142 | 514 555-01-42
514-555-0142x12 | 514 - 555 - 0142 | +1 514 5550142 | 514 5550142 | Call 5145550142. | +41 44 668 18 00 | Phone 44 20 7946 0958 | 1-800-555-0142 | 514\u2013555\u20130142 | Fax514-555-0142
514/555-0142 | (514) 555 - 0142 | (514)-555-0142 | (514).555.0142 | (514) - 555-0142 | 01/42/68/53/00 | +1/514/555/0142 | 514-555-0142/0143 | 514 555-0142/Marie | Marie 5145550142
Phone (office): 5145550142 | (514) 555 01 42 | (418) 555-01-42, poste 4 | 514\u2013555\u201301\u201342 | 514\u00a0555\u00a001\u00a042 | 514.555.01.42 | 06 12 34 56 78/Marie | Fax/01 42 68 53 00 | bureau/0142685300
01 42 68 53 00/01 42 68 53 01 | bureau/514-555-0142 | 514-555-0142:24h/7 | 020 7946 0958 | 514 555 0142 | 06.12.34.56.78 | +44 20 7946 0958 | 514-555-0142/514-555-0143
Client: 5145550142 | Customer +15145550142 | Ticket +1 5145550142 | bureau 01.02.03.04.05 | +1 51 45 55 01 42 | 514555-0142 | 514-5550142 | Ticket (514) 5550142 | Account manager 514 5550142
"""


@pytest.mark.parametrize("text", [text.strip() for line in PHONES.strip().splitlines() for text in line.split(" | ")])
def test_ways_to_write_a_phone_number(tmp_path, text):
    """The README says that phone numbers always go, so --keep-details keeps none of these."""
    last = re.findall(r"\d\d?", re.split(r",|(?<=\d)x|:24", text)[0])[-1]
    source = tmp_path / "in.txt"
    source.write_text(f"Write to Marie, {text} today.", encoding="utf-8")
    assert survivors(source, ["555", "42 68", "4268", "12 34", "12.34", "7946", "668", last], hide_details=False) == []


ORDINARY = """
La structure du bois est solide. La marche \u00e0 suivre est simple. Si mon \u00e9quipe est pr\u00eate, on part. Entretien des jardins. Des jardins fleuris.
Every work day counts. The report is open. Text follows. The new man left. Our Sales force grew. Service now runs. Tel us what you need.
Andr\u00e9 a sign\u00e9. Paul a pay\u00e9. Daniel le confirme. Fabien ne peut pas. Mario n'a pas sign\u00e9.
Meeting on 05/12/2024 10:30. Du 05/12/2024 - 12/12/2024. Built 20241205 10:30. SMS 2024-12-05 10:30 sent. Call 05/12/2024 10:00.
Rows 200 / 300 / 1000 are empty. From +10 / 15 / 20 degrees. Tolerance +10/20/30. Ratio 01/02/03/04/05. Hours 08/09/10/11/12. Scores 120 130 14 15.
Part 2145550142 is in stock. UPC 2145550142. Total 2145550142 bytes. Part 123-456-78-90. Mobile 1 200 1 350 1 500. Mobile 2023 2024 2025.
Invoice 202412-0015. Order 123456-7890. Period 202401-2024. Du 05/12/24 06/12/24. Files docs/2024/123/456/7890. Rows 250 100 20 15. |100|200|3000|
Rows 250/100 2000 are empty. Tire 300/100-2000 is out.
SKU AB200-300-10-20 shipped. Sheet 210 - 297 - 10-20mm.
"""


@pytest.mark.parametrize("text", ORDINARY.strip().splitlines())
def test_ordinary_text_is_left_alone(tmp_path, text):
    """Fixes for the leaks above once took these for names and phone numbers."""
    (tmp_path / "in.txt").write_text(text, encoding="utf-8")
    people = ["Marc Dubois", "Simon Lamarche", "Anne Newman", "Andr\u00e9a Rossi", "Paula Roy", "Danielle Roy", "Fabienne Roy", "Marion Roy"]
    known = [*(f"person: {name}" for name in people), "Workday", "OpenText", "Desjardins", "Salesforce", "ServiceNow", "Telus"]
    out = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", known_names=known, hide_details=False, **OPTIONS).output
    assert out.read_text(encoding="utf-8") == text


# --- numbers and contact details ------------------------------------------------------------------------


@pytest.mark.parametrize("text, secret", [
    ("187\u00a0500", "187"),
    ("187 500", "187"),
    ("95\u202f000 par année", "95"),
    ("Appelez-moi au 01 42 68 53 00.", "42 68"),
    ("Visit borealfreight.tech today.", "borealfreight"),
    ("The house at 9 1/2 Mill Street.", "9 1/"),
    ("Une hausse de vingt-cinq pour cent.", "vingt-cinq"),
])
def test_values_in_other_formats(tmp_path, text, secret):
    source = tmp_path / "in.txt"
    source.write_text(text, encoding="utf-8")
    assert survivors(source, [secret]) == []


@pytest.mark.parametrize("text, secret", [
    ("NAM: TREM 5503 0412", "5503"),
    ("EIN 12-3456789", "3456789"),
    ("Passport GA302922", "GA302922"),
    ("Call 514–555–0142.", "0142"),
    ("Call (514) 555 - 0142.", "0142"),
    ("Call 514/555-0142.", "0142"),
    ("Call 5145550142.", "5145550142"),
    ("Tel. 555-0142.", "0142"),
    ("514 \u00b7 555 \u00b7 0142", "0142"),
    ("514 555-01-42", "01-42"),
    ("Phone 44 20 7946 0958", "0958"),
    ("(514)-555-0142", "0142"),
    ("(514) - 555-0142/cell", "0142"),
    ("514-555-0142/0143", "0142"),
    ("01/42/68/53/00", "68/53"),
    ("Marie 5145550142", "5145550142"),
    ("Phone (office): 5145550142", "5145550142"),
    ("Appelez le +33 (0)1 42 68 53 00.", "53 00"),
    ("Card 4111–1111–1111–1111", "1111"),
])
def test_ids_and_contacts_go_even_when_details_stay(tmp_path, text, secret):
    """The README puts them under "always replaced", whatever --keep-details says."""
    source = tmp_path / "in.txt"
    source.write_text(text, encoding="utf-8")
    assert survivors(source, [secret], hide_details=False) == []


# --- the report, and files that break the program ------------------------------------------------------


def test_report_does_not_fingerprint_a_picture(slide, picture):
    """The report travels with the result. Anyone who has the same logo file can match its code."""
    import hashlib

    source = slide(lambda s: s.shapes.add_picture(picture(), 0, 0))
    result = anonymize(source, source.with_name("out.pptx"), **OPTIONS)
    assert hashlib.sha256(picture().getvalue()).hexdigest()[:10] not in result.report.as_text()


def test_damaged_file_is_refused_cleanly(tmp_path):
    source = word(tmp_path, run(SALARY))
    raw = bytearray(source.read_bytes())
    at = raw.find(b"word/document.xml") + 60
    raw[at : at + 40] = bytes(40)
    source.write_bytes(raw)
    with pytest.raises(Unsupported):
        anonymize(source, tmp_path / "out.docx", **OPTIONS)


@pytest.mark.parametrize("raw", ["Hélène signe".encode("cp850"), b"Quill pays Jean Dupuis\0"])
def test_text_with_other_letters_is_refused(tmp_path, raw):
    """Read the wrong way, a name is not a name any more. It would stay, and anybody could turn it back."""
    (tmp_path / "in.txt").write_bytes(raw)
    with pytest.raises(Unsupported):
        anonymize(tmp_path / "in.txt", tmp_path / "out.txt", **OPTIONS)


def test_unreadable_text_is_refused_cleanly(tmp_path):
    (tmp_path / "in.txt").write_bytes(b"Caf\x81 Jean")
    with pytest.raises(Unsupported):
        anonymize(tmp_path / "in.txt", tmp_path / "out.txt", **OPTIONS)


def test_name_learned_from_a_later_file(tmp_path):
    """The README promises the same label "across files done in one command". The first file keeps the bare surname."""
    (tmp_path / "1.txt").write_text("Tremblay called about the plant.\n", encoding="utf-8")
    (tmp_path / "2.txt").write_text("Marie Tremblay signed.\n", encoding="utf-8")
    cli.main([str(tmp_path / "1.txt"), str(tmp_path / "2.txt"), "-o", str(tmp_path / "out"), "--no-models"])
    assert not [p.name for p in (tmp_path / "out").glob("*.txt") if "Tremblay" in p.read_text(encoding="utf-8")]


def test_one_damaged_file_does_not_stop_the_others(tmp_path):
    test_damaged = word(tmp_path, run(SALARY))
    raw = bytearray(test_damaged.read_bytes())
    at = raw.find(b"word/document.xml") + 60
    raw[at : at + 40] = bytes(40)
    test_damaged.write_bytes(raw)
    (tmp_path / "good.txt").write_text("Call 514-555-0134.\n", encoding="utf-8")
    cli.main([str(test_damaged), str(tmp_path / "good.txt"), "-o", str(tmp_path / "out"), "--no-models"])
    assert (tmp_path / "out" / "document-2-anonymized.txt").exists()


# --- PDF -------------------------------------------------------------------------------------------------


def _pdf(tmp_path, content, change=lambda pdf, page, font: None):
    import pikepdf

    pdf = pikepdf.new()
    pdf.add_blank_page(page_size=(400, 400))
    page = pdf.pages[0]

    def font():
        return pikepdf.Dictionary(F=pikepdf.Dictionary(Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1, BaseFont=pikepdf.Name.Helvetica))

    page.Resources = pikepdf.Dictionary(Font=font())
    page.Contents = pdf.make_stream(content)
    change(pdf, page, font)
    pdf.save(tmp_path / "in.pdf")
    return tmp_path / "in.pdf"


def _inside_pdf(source, secrets, **options):
    import pikepdf

    try:
        out = anonymize(source, source.with_name("out.pdf"), **{**OPTIONS, **options}).output
    except AnonymizitError:
        return []
    held = []
    with pikepdf.open(out) as pdf:
        for thing in pdf.objects:
            if isinstance(thing, pikepdf.Stream):
                held += [str(dict(thing.items())), thing.read_bytes().decode("latin-1")]
            else:
                held.append(str(thing))
    text = "\n".join(held)
    return [s for s in secrets if s in text]


def test_removed_letters_leave_no_widths(tmp_path):
    """Many programs store small spacing steps between letters. Each removed letter leaves its own width between them.

    From these numbers a list of 34,000 names came down to three: Maria, Marie and Mario Tremblay.
    """
    import pikepdf

    source = _pdf(tmp_path, b"BT /F 12 Tf 20 200 Td [(M) 5 (a) 3 (r) -2 (i) 1 (e) 4 ( ) 1 (T) 73 (r) -5 (e) 2 (m) 1 (b) 6 (l) 1 (a) 3 (y) 2 ( signs)] TJ ET")
    out = anonymize(source, tmp_path / "out.pdf", known_names=["person: Marie Tremblay"], **OPTIONS).output
    with pikepdf.open(out) as pdf:
        numbers = [x for i in pikepdf.parse_content_stream(pdf.pages[0]) if str(i.operator) == "TJ" for x in i.operands[0] if not isinstance(x, pikepdf.String)]
    assert len(numbers) <= 2, numbers


def test_names_of_about_the_same_length_give_the_same_pdf(tmp_path):
    """Nothing in the result may help to pick the right name from a list: no width, no font, no order of its letters."""
    from fonts import FONT
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas

    pdfmetrics.registerFont(TTFont("Page", FONT))
    results = set()
    for number, name in enumerate(("Marie Tremblay", "Nadia Tremblay", "Anna Bouchard", "Lucie Trembley")):
        source, target = tmp_path / f"{number}.pdf", tmp_path / f"{number}-out.pdf"
        page = canvas.Canvas(str(source), invariant=1)
        page.setFont("Page", 12)
        page.drawString(72, 700, f"Hi {name} \u2014 signs here today.")
        page.drawString(72, 680, f"With {name}")
        page.save()
        anonymize(source, target, known_names=[f"person: {name}"], **OPTIONS)
        results.add(target.read_bytes())
    assert len(results) == 1


def test_replacement_text_in_page_resources(tmp_path):
    import pikepdf

    def change(pdf, page, font):
        page.Resources.Properties = pikepdf.Dictionary(MC0=pikepdf.Dictionary(ActualText="Jean Dupuis, 514-555-0134"))

    assert _inside_pdf(_pdf(tmp_path, b"/Span /MC0 BDC BT /F 12 Tf 20 200 Td (Hello) Tj ET EMC", change), SECRETS) == []


def test_file_attached_to_an_object(tmp_path):
    import pikepdf

    def change(pdf, page, font):
        note = pdf.make_stream(b"Jean Dupuis, 514-555-0134")
        spec = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.Filespec, F="a.csv", EF=pikepdf.Dictionary(F=note)))
        form = pdf.make_stream(b"BT /F 12 Tf 20 150 Td (Wrapper) Tj ET")
        form.Type, form.Subtype, form.BBox = pikepdf.Name.XObject, pikepdf.Name.Form, pikepdf.Array([0, 0, 300, 200])
        form.Resources, form.AF = pikepdf.Dictionary(Font=font()), pikepdf.Array([spec])
        page.Resources.XObject = pikepdf.Dictionary(W=form)

    assert _inside_pdf(_pdf(tmp_path, b"BT /F 12 Tf 20 200 Td (Hello) Tj ET /W Do", change), SECRETS) == []


def test_text_in_a_repeating_pattern(tmp_path):
    import pikepdf

    def change(pdf, page, font):
        tile = pdf.make_stream(b"BT /F 12 Tf 5 5 Td (Quill Demo Ltd. $187,500) Tj ET")
        tile.Type, tile.PatternType, tile.PaintType, tile.TilingType = pikepdf.Name.Pattern, 1, 1, 1
        tile.BBox, tile.XStep, tile.YStep = pikepdf.Array([0, 0, 250, 30]), 250, 30
        tile.Resources = pikepdf.Dictionary(Font=font())
        page.Resources.Pattern = pikepdf.Dictionary(P1=tile)

    assert _inside_pdf(_pdf(tmp_path, b"BT /F 12 Tf 20 200 Td (Hello) Tj ET /Pattern cs /P1 scn 0 0 400 100 re f", change), SECRETS) == []


def test_lines_and_colours_do_not_show_how_long_a_name_was(tmp_path):
    """Underlined, highlighted, centred, right-aligned, and in a line that is stretched to the margin."""
    from fonts import FONT
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas

    pdfmetrics.registerFont(TTFont("Page", FONT))
    results = set()
    for number, name in enumerate(("Marie Tremblay", "Mario Tremblay", "Lucie Trembley")):
        source, target = tmp_path / f"{number}.pdf", tmp_path / f"{number}-out.pdf"
        page = canvas.Canvas(str(source), invariant=1)
        page.setFont("Page", 12)
        width = pdfmetrics.stringWidth(name, "Page", 12)
        page.setFillColorRGB(1, 1, 0)
        page.rect(72, 696, width, 14, stroke=0, fill=1)
        page.setFillColorRGB(0, 0, 0)
        page.drawString(72, 700, f"{name} signs here.")
        page.line(72, 678, 72 + width, 678)
        page.drawString(72, 680, f"{name} pays.")
        page.drawCentredString(300, 660, f"Contract with {name}")
        page.drawRightString(520, 640, f"With {name}")
        line = page.beginText(72, 620)
        text = f"This is what {name} said about it"
        line.setWordSpace((270 - pdfmetrics.stringWidth(text, "Page", 12)) / text.count(" "))
        line.textOut(text)
        page.drawText(line)
        page.save()
        anonymize(source, target, known_names=[f"person: {name}"], **OPTIONS)
        results.add(target.read_bytes())
    assert len(results) == 1


def _text_of(path):
    pdfium = pytest.importorskip("pypdfium2")
    return " ".join(pdfium.PdfDocument(path)[0].get_textpage().get_text_range().split())


def _drawn(tmp_path, draw):
    from reportlab.pdfgen import canvas

    page = canvas.Canvas(str(tmp_path / "in.pdf"), invariant=1)
    page.setFont("Helvetica", 11)
    draw(page)
    page.save()
    return anonymize(tmp_path / "in.pdf", tmp_path / "out.pdf", known_names=["Boreal"], hide_details=False, **OPTIONS).output


def test_columns_stay_where_they_are(tmp_path):
    """Cells that end in a space, as word processors write them. The cells behind a removed name slid into their neighbours."""
    from anonymizit.engines.pdf_read import read_pages

    def draw(page):
        for y, cells in ((700, ("Client ", "Contact ", "Note ")), (680, ("Boreal and Co ", "somebody ", "late ")), (660, ("Other ", "nobody ", "fine "))):
            for x, cell in zip((72, 150, 215), cells):
                page.drawString(x, y, cell)

    before, after = ({c.get_text() + str(round(c.y0)): round(c.x0) for c in read_pages(path.read_bytes())[0].chars if c.x0 > 145} for path in (_drawn(tmp_path, draw).with_name("in.pdf"), tmp_path / "out.pdf"))
    assert set(before.items()) <= set(after.items())


def test_what_is_drawn_does_not_look_like_a_phone_number(tmp_path):
    """The size of a rectangle, and a row of a table, were taken for one, and the file was refused."""
    def draw(page):
        page.rect(514, 555, 120, 2000, stroke=0, fill=0)
        for x, number in ((72, "220"), (150, "340"), (215, "1200")):
            page.drawString(x, 500, number)

    assert "220" in _text_of(_drawn(tmp_path, draw))


def test_a_name_across_the_page_covers_nothing_else(tmp_path):
    import pikepdf

    def draw(page):
        for n in range(20):
            page.drawString(72, 700 - 14 * n, "An ordinary sentence that stays")
        page.translate(100, 450)
        page.rotate(35)
        page.drawString(0, 0, "Boreal")

    out = _drawn(tmp_path, draw)
    assert _text_of(out).count("ordinary") == 20 and "Boreal" not in _text_of(out)
    with pikepdf.open(out) as pdf:
        assert not [i for i in pikepdf.parse_content_stream(pdf.pages[0]) if str(i.operator) == "re"]


def test_a_name_cut_by_a_line_with_wide_spaces(tmp_path):
    """The words of a stretched line were read one by one, so the second half of the name stayed."""
    def draw(page):
        page.drawString(72, 700, "The goods of Zentrixon and of Boreal")
        for x, piece in ((72, "Freight"), (150, "will"), (215, "deliver")):
            page.drawString(x, 686, piece)

    _drawn(tmp_path, draw)
    out = anonymize(tmp_path / "in.pdf", tmp_path / "again.pdf", known_names=["Boreal Freight"], **OPTIONS).output
    assert "Freight" not in _text_of(out) and "deliver" in _text_of(out)


def test_a_font_outside_the_file_with_the_name_of_the_company(tmp_path):
    import pikepdf

    def change(pdf, page, font):
        page.Resources.Font.F.BaseFont = pikepdf.Name("/BorealSans-Bold")

    assert _inside_pdf(_pdf(tmp_path, b"BT /F 12 Tf 20 200 Td (Hello) Tj ET", change), ["Boreal"], known_names=["Boreal"]) == []


def test_a_gradient_stays_inside_its_place(tmp_path):
    """The place of a side column was as wide as the name in it, and without it the colour filled the page."""
    pdfium = pytest.importorskip("pypdfium2")

    def draw(page):
        page.saveState()
        path = page.beginPath()
        path.rect(60, 100, 90, 650)
        page.clipPath(path, stroke=0)
        page.linearGradient(60, 100, 60, 750, ((1, 0, 0), (1, 0.5, 0)))
        page.drawString(72, 700, "Of Boreal")
        page.restoreState()

    page = pdfium.PdfDocument(_drawn(tmp_path, draw))[0].render(scale=1).to_pil().convert("RGB")
    assert page.getpixel((400, 400)) == (255, 255, 255) and page.getpixel((100, 600)) != (255, 255, 255)


@pytest.mark.parametrize("frame", [False, True])
def test_a_place_around_two_lines_does_not_show_the_width(tmp_path, frame):
    import pikepdf
    from reportlab.pdfbase.pdfmetrics import stringWidth

    width = stringWidth("Boreal", "Helvetica", 11)

    def draw(page):
        page.saveState()
        path = page.beginPath()
        path.rect(72, 680, width, 30)
        (page.drawPath if frame else page.clipPath)(path, stroke=1)
        page.drawString(72, 700, "Boreal")
        page.drawString(72, 686, "Laval")
        page.restoreState()

    with pikepdf.open(_drawn(tmp_path, draw)) as pdf:
        widths = [float(i.operands[2]) for i in pikepdf.parse_content_stream(pdf.pages[0]) if str(i.operator) == "re"]
    assert not [w for w in widths if abs(w - width) < 0.5], widths


def test_a_round_frame_around_lines_stays(tmp_path):
    import pikepdf

    def draw(page):
        page.roundRect(72, 680, 34, 30, 5)
        page.drawString(72, 700, "Boreal")
        page.drawString(72, 686, "Laval")

    with pikepdf.open(_drawn(tmp_path, draw)) as pdf:
        assert "c" in [str(i.operator) for i in pikepdf.parse_content_stream(pdf.pages[0])]


def test_a_name_far_apart_on_a_line_is_not_kept(tmp_path):
    """The two halves cannot be put together here, so nothing may be written with them in it."""
    from anonymizit.errors import LeakFound

    def draw(page):
        page.drawString(72, 700, "Bor")
        page.drawString(140, 700, "eal was kept")

    with pytest.raises(LeakFound):
        _drawn(tmp_path, draw)


def test_a_long_font_name_is_read_at_once():
    from anonymizit.spelling import in_words

    assert in_words("Arial" + "PSMT" * 1000 + "!")


def test_a_usual_font_stays(tmp_path):
    """Times-Roman has nothing to do with somebody called Roman."""
    import pikepdf

    def change(pdf, page, font):
        page.Resources.Font.F.BaseFont = pikepdf.Name("/Times-Roman")

    out = anonymize(_pdf(tmp_path, b"BT /F 12 Tf 20 200 Td (Hello) Tj ET", change), tmp_path / "out.pdf", known_names=["person: Luc Roman"], **OPTIONS).output
    with pikepdf.open(out) as pdf:
        assert pdf.pages[0].Resources.Font.F.BaseFont == "/Times-Roman"


def test_spaced_letters_keep_their_words(tmp_path):
    def draw(page):
        line = page.beginText(72, 700)
        line.setCharSpace(3)
        line.textOut("Spaced title for Boreal and others")
        page.drawText(line)

    assert "title for" in _text_of(_drawn(tmp_path, draw))


@pytest.mark.parametrize("notes", [2, 14])
def test_many_notes_on_a_page(tmp_path, notes):
    """Forms without a list of their own fonts and pictures. Fourteen of them took longer than a day, and their frames showed how long the name was."""
    import pikepdf

    def change(pdf, page, font):
        page.Resources.XObject = pikepdf.Dictionary()
        for n in range(notes):
            form = pdf.make_stream(b"0 0 77.13 1 re f")
            form.Type, form.Subtype, form.BBox = pikepdf.Name.XObject, pikepdf.Name.Form, pikepdf.Array([0, 0, 77.13, 1])
            page.Resources.XObject[f"/N{n}"] = form

    content = b" ".join(b"BT /F 12 Tf 20 %d Td (Marie Tremblay signs) Tj ET q 1 0 0 1 20 %d cm /N%d Do Q" % (20 * n + 20, 20 * n + 18, n) for n in range(notes))
    source = _pdf(tmp_path, content, change)
    out = anonymize(source, tmp_path / "out.pdf", known_names=["person: Marie Tremblay"], **OPTIONS).output
    assert "signs" in _text_of(out)
    assert _inside_pdf(source, ["77.13", "Marie"], known_names=["person: Marie Tremblay"]) == []


def _font_with_own_codes(pdf, page, font):
    """A program can number the letters in the order in which the text uses them."""
    import pikepdf

    names = [pikepdf.Name(f"/{letter}" if letter != " " else "/space") for letter in dict.fromkeys("Hi Marie Tremblay")]
    page.Resources.Font.F.Encoding = pikepdf.Dictionary(Type=pikepdf.Name.Encoding, Differences=pikepdf.Array([65, *names]))
    del page.Resources.Font.F.Type  # and some leave this out


def test_a_font_outside_the_file_keeps_no_list_of_letters(tmp_path):
    letters = list(dict.fromkeys("Hi Marie Tremblay"))
    text = "".join(chr(65 + letters.index(c)) for c in "Hi Marie Tremblay").encode()
    source = _pdf(tmp_path, b"BT /F 12 Tf 20 200 Td (" + text.replace(b"\\", b"\\\\") + b") Tj ET", _font_with_own_codes)
    out = anonymize(source, tmp_path / "out.pdf", known_names=["person: Marie Tremblay"], **OPTIONS).output
    assert b"/T" not in b"".join(_differences(out)) and b"/H" in b"".join(_differences(out))


def _differences(path):
    import pikepdf

    with pikepdf.open(path) as pdf:
        return [str(name).encode() + b" " for thing in pdf.objects if isinstance(thing, pikepdf.Dictionary) and "/Encoding" in thing and isinstance(thing.Encoding, pikepdf.Dictionary) for name in thing.Encoding.Differences]


def test_names_of_layers_colours_and_places(tmp_path):
    import pikepdf

    def change(pdf, page, font):
        tint = pdf.make_stream(b"{0 0 0 4 -1 roll}", FunctionType=4, Domain=pikepdf.Array([0, 1]), Range=pikepdf.Array([0, 1] * 4))
        page.Resources.ColorSpace = pikepdf.Dictionary(C=pikepdf.Array([pikepdf.Name.Separation, pikepdf.Name("/Dupuis Blue"), pikepdf.Name.DeviceCMYK, tint]))
        page.Resources.Properties = pikepdf.Dictionary(L=pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.OCG, Name="Offer of Dupuis")))
        entry = pdf.make_indirect(pikepdf.Dictionary(Title="Start", Dest="to-dupuis"))
        pdf.Root.Outlines = pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.Outlines, First=entry, Last=entry, Count=1))
        entry.Parent = pdf.Root.Outlines

    content = b"/C cs 1 scn /OC /L BDC BT /F 12 Tf 20 200 Td (Hello) Tj ET EMC"
    source = _pdf(tmp_path, content, change)
    anonymize(source, tmp_path / "x.pdf", **OPTIONS)  # it is not refused
    assert _inside_pdf(source, ["Dupuis", "dupuis"]) == []


@pytest.mark.parametrize("content, secret", [
    (b"BT /F 12 Tf 14 TL 20 200 Td (The offer signed by Zentri-) Tj T* (xon is kept for a long time.) Tj ET", "xon"),
    (b"BT /F 12 Tf 20 200 Td (HELENE COTE signs) Tj ET", "HELENE"),
    (b"BT /F 12 Tf 20 200 Td (Z E N T R I X O N) Tj ET", "Z E N"),
])
def test_listed_name_written_another_way_in_a_pdf(tmp_path, content, secret):
    assert _inside_pdf(_pdf(tmp_path, content), [secret], known_names=["person: Hélène Côté", "Zentrixon"]) == []


# --- pictures and videos ---------------------------------------------------------------------------------


@pytest.mark.skipif(not (ocr.available() and codes.available()), reason="needs anonymizit[ocr]")
def test_qr_code(tmp_path):
    import cv2
    import numpy as np

    code = cv2.resize(cv2.QRCodeEncoder_create().encode("Jean Dupuis 514-555-0134"), (240, 240), interpolation=cv2.INTER_NEAREST)
    page = np.full((500, 900), 255, np.uint8)
    page[130:370, 300:540] = code
    cv2.imwrite(str(tmp_path / "in.png"), page)
    out = anonymize(tmp_path / "in.png", tmp_path / "out.png", find_names=False).output
    assert cv2.QRCodeDetector().detectAndDecode(cv2.imread(str(out)))[0] == ""


def test_light_qr_code_on_a_dark_ground(tmp_path):
    cv2 = pytest.importorskip("cv2")
    import numpy as np

    code = cv2.resize(cv2.QRCodeEncoder_create().encode("Jean Dupuis 514-555-0134"), (240, 240), interpolation=cv2.INTER_NEAREST)
    page = np.full((500, 900), 255, np.uint8)
    page[130:370, 300:540] = code
    assert codes.find(np.repeat(255 - page[..., None], 3, axis=2))


@pytest.mark.skipif(not ocr.available(), reason="needs anonymizit[ocr,video]")
@pytest.mark.parametrize("behind", ["", " signs the contract"])
def test_name_typed_on_the_screen(tmp_path, behind):
    """Neither the whole name nor its first letters while somebody types it and takes it away again."""
    av = pytest.importorskip("av")
    import numpy as np
    from PIL import Image, ImageDraw, ImageFont

    letters = ImageFont.load_default(34)
    name = "Marie Tremblay"
    with av.open(str(tmp_path / "in.mp4"), "w") as film:
        stream = film.add_stream("libx264", rate=25, options={"crf": "18"})
        stream.width, stream.height, stream.pix_fmt = 960, 540, "yuv420p"
        steps = [*range(0, len(name) * 3 + 25), *range(len(name) * 3, -1, -3)]
        for n in steps:
            picture = Image.new("RGB", (960, 540), (245, 245, 245))
            draw = ImageDraw.Draw(picture)
            draw.text((80, 60), "Quarterly results", font=letters, fill=(20, 20, 20))
            draw.text((80, 200), name[: n // 3] + behind, font=letters, fill=(20, 20, 20))
            film.mux(stream.encode(av.VideoFrame.from_ndarray(np.asarray(picture), format="rgb24")))
        film.mux(stream.encode(None))
    out = anonymize(tmp_path / "in.mp4", tmp_path / "out.mp4", known_names=["person: Marie Tremblay"], find_names=False).output
    with av.open(str(out)) as film:
        frames = [f.to_ndarray(format="rgb24") for f in film.decode(video=0)]
    seen = {line.text for frame in frames[::6] for line in ocr.read(Image.fromarray(frame))}
    assert not [text for text in seen if re.search("Mar|Trem|embl|blay", text)], seen
    assert any("Quarterly" in text for text in seen)
