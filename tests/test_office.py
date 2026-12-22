import io
import re
import shutil
import subprocess
import zipfile

import docx
import pptx
import pytest
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

from anonymizit import Unsupported, anonymize

SECRETS = ("Boreal", "(\"BFD", ">BFD", "Tremblay", "Gagnon", "Zentrix", "187500", "187,500", "MSA-2024", "Financial Officer", "boreal-demo")


def everything(path):
    out = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            data = z.read(name)
            out.append(name)
            if name.endswith((".xml", ".rels")):
                raw = data.decode("utf-8")
                out += [raw, re.sub(r"<[^>]+>", "", raw)]
    return "\n".join(out)


def add(path, name, data):
    with zipfile.ZipFile(path, "a") as z:
        z.writestr(name, data)


@pytest.fixture
def word(tmp_path, picture):
    d = docx.Document()
    logo = picture()
    head = d.sections[0].header.paragraphs[0]
    head.add_run().add_picture(logo, width=Inches(1))
    head.add_run("Boreal Freight Demo Inc.")
    p = d.add_paragraph("Between ")
    p.add_run("Boreal Fre").bold = True
    p.add_run("ight Demo Inc.").italic = True
    p.add_run(' ("BFD") and Marie Tremblay, Chief Financial Officer.')
    d.add_paragraph("Base salary of $187,500, contract MSA-2024-0117.")
    t = d.add_table(2, 2)
    for (i, j), v in {(0, 0): "Item", (0, 1): "Salary", (1, 0): "Pay", (1, 1): "187500"}.items():
        t.cell(i, j).text = v
    p = d.add_paragraph("The fee is ")
    for tag, words in (("w:del", "due to Zentrix Corp"), ("w:ins", "fixed")):
        change, run, text = OxmlElement(tag), OxmlElement("w:r"), OxmlElement("w:delText" if tag == "w:del" else "w:t")
        change.set(qn("w:author"), "Paul Gagnon")
        text.text = words
        run.append(text)
        change.append(run)
        p._p.append(change)
    secret = d.add_paragraph("Visible. ").add_run("Hidden note")
    secret.font.hidden = True
    d.add_comment(p.runs[0], text="Ask Marie Tremblay", author="Paul Gagnon", initials="PG")
    shape = d.add_picture(picture("#2a2"), width=Inches(1))
    shape._inline.docPr.set("descr", "Photo of Marie Tremblay")
    rel = d.part.relate_to("https://www.boreal-demo.example/deal", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    link, run, text = OxmlElement("w:hyperlink"), OxmlElement("w:r"), OxmlElement("w:t")
    link.set(qn("r:id"), rel)
    text.text = "our site"
    run.append(text)
    link.append(run)
    d.add_paragraph()._p.append(link)
    d.core_properties.author = "Marie Tremblay"
    d.core_properties.keywords = "Zentrix Corp"
    path = tmp_path / "in.docx"
    d.save(path)
    return path


def test_word(word, tmp_path, options):
    result = anonymize(word, tmp_path / "out.docx", **options)
    text = everything(result.output)
    for secret in SECRETS + ("Hidden note",):
        assert secret not in text, secret
    d = docx.Document(result.output)
    body = [p.text for p in d.paragraphs]
    assert 'Between COMPANY_1 ("COMPANY_1") and PERSON_1, JOB_TITLE_1.' in body
    assert "Base salary of AMOUNT_1, contract REFERENCE_1." in body
    assert "The fee is fixed" in body
    assert d.tables[0].cell(1, 1).text == "AMOUNT_1"
    assert [r.bold for r in d.paragraphs[0].runs][1] is True
    assert not list(d.comments)
    assert result.needs_review


def test_word_pictures(word, tmp_path, options, picture):
    review = tmp_path / "review"
    first = anonymize(word, tmp_path / "out.docx", review_folder=review, **options)
    assert len(first.report.pictures_covered) == 2
    assert (review / "pictures.html").exists()
    colours = _colours(first.output)
    assert colours == {(217, 217, 217)}
    code = re.search(r"<code>(\w{10})</code><br>nobody", (review / "pictures.html").read_text(encoding="utf-8")).group(1)
    assert code not in first.report.as_text()
    second = anonymize(word, tmp_path / "out2.docx", keep_pictures={code}, **options)
    assert len(second.report.pictures_covered) == 1
    assert (34, 170, 34) in _colours(second.output)


def _colours(path):
    found = set()
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if "/media/" in name:
                with Image.open(io.BytesIO(z.read(name))) as image:
                    found.add(image.convert("RGB").getpixel((image.width - 5, image.height - 5)))
    return found


def test_word_custom_data_and_macros(word, tmp_path, options):
    add(word, "customXml/item1.xml", "<a>Zentrix Corp</a>")
    assert "Zentrix" not in everything(anonymize(word, tmp_path / "out.docx", **options).output)
    add(word, "word/vbaProject.bin", b"x")
    with pytest.raises(Unsupported, match="macros"):
        anonymize(word, tmp_path / "out2.docx", **options)
    assert not (tmp_path / "out2.docx").exists()


@pytest.fixture
def slides(tmp_path, picture):
    s = pptx.Presentation()
    s.slide_masters[0].shapes._spTree  # noqa: B018
    one = s.slides.add_slide(s.slide_layouts[5])
    one.shapes.title.text = "Boreal Freight Demo results"
    one.shapes.add_picture(picture(), 0, 0).name = "Zentrix Corp logo"
    chart = CategoryChartData()
    chart.categories = ["Zentrix Corp", "Other"]
    chart.add_series("BFD", (1_250_000, 625_000))
    one.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, 0, 0, Inches(4), Inches(3), chart)
    one.notes_slide.notes_text_frame.text = "Paul Gagnon presents. Call 514-555-0134."
    two = s.slides.add_slide(s.slide_layouts[5])
    two.shapes.title.text = "Marie Tremblay, Chief Financial Officer"
    two._element.set("show", "0")
    s.core_properties.author = "Paul Gagnon"
    path = tmp_path / "in.pptx"
    s.save(path)
    return path


def test_powerpoint(slides, tmp_path, options):
    result = anonymize(slides, tmp_path / "out.pptx", **options)
    text = everything(result.output)
    for secret in SECRETS + ("1250000", "625000", "514-555", "embeddings"):
        assert secret not in text, secret
    s = pptx.Presentation(result.output)
    assert s.slides[0].shapes.title.text == "COMPANY_1 results"
    assert s.slides[0].notes_slide.notes_text_frame.text == "PERSON_2 presents. Call PHONE_1."
    assert s.slides[1].shapes.title.text == "PERSON_1, JOB_TITLE_1"
    chart = next(x for x in s.slides[0].shapes if x.has_chart).chart
    assert list(chart.plots[0].series[0].values) == [100, 50]


@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice is not installed")
@pytest.mark.parametrize("kind", ["word", "slides"])
def test_results_open(kind, request, tmp_path, options):
    source = request.getfixturevalue(kind)
    out = anonymize(source, tmp_path / f"out{source.suffix}", **options).output
    subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp_path}/profile", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(out)], check=True, capture_output=True, timeout=100)
    assert (tmp_path / "out.pdf").stat().st_size > 1000
