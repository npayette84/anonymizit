
import pikepdf
import pypdfium2 as pdfium
import pytest
from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from fonts import FONT

from anonymizit import Unsupported, anonymize, ocr

SECRETS = ("Boreal", "Tremblay", "Gagnon", "Zentrix", "187,500", "MSA-2024")


def words(path):
    return "\n".join(p.get_textpage().get_text_range() for p in pdfium.PdfDocument(path))


def raw(path):
    with pikepdf.open(path) as pdf:
        out = []
        for thing in pdf.objects:
            if isinstance(thing, pikepdf.Stream):
                try:
                    out.append(thing.read_bytes().decode("latin-1"))
                except pikepdf.PdfError:
                    pass
            out.append(str(thing) if not isinstance(thing, pikepdf.Stream) else str(dict(thing.items())))
        return "\n".join(out)


def check(path):
    for secret in SECRETS:
        assert secret not in words(path), secret
        assert secret not in raw(path), secret


@pytest.fixture
def paper(tmp_path, picture):
    path = tmp_path / "in.pdf"
    pdfmetrics.registerFont(TTFont("Demo", FONT))
    c = canvas.Canvas(str(path))
    c.setAuthor("Marie Tremblay")
    c.setTitle("Zentrix Corp deal")
    c.bookmarkPage("a")
    c.addOutlineEntry("Boreal Freight Demo Inc.", "a")
    c.beginForm("footer")
    c.setFont("Helvetica", 9)
    c.drawString(72, 60, "Zentrix Corp, confidential")
    c.endForm()
    for number in range(2):
        c.setFont("Helvetica", 12)
        c.drawString(72, 700, "Prepared for Boreal Freight Demo Inc. by the team")
        c.setFont("Demo", 12)
        c.drawString(72, 670, "Marie Tremblay will be paid $187,500 under MSA-2024-0117.")
        c.drawString(72, 640, "This line must stay exactly where it is.")
        c.drawImage(ImageReader(picture()), 72, 780, 60, 24)
        c.doForm("footer")
        c.linkURL("https://zentrix.example", (72, 600, 200, 620))
        c.showPage()
    c.save()
    with pikepdf.open(path, allow_overwriting_input=True) as pdf:
        pdf.attachments["Paul Gagnon.txt"] = b"Zentrix Corp"
        pdf.pages[0].Annots.append(
            pdf.make_indirect(pikepdf.Dictionary(Type=pikepdf.Name.Annot, Subtype=pikepdf.Name.Text, Rect=[10, 10, 30, 30], Contents="Ask Paul Gagnon"))
        )
        pdf.save(path)
    return path


def test_pdf(paper, tmp_path, options):
    result = anonymize(paper, tmp_path / "out.pdf", **options)
    check(result.output)
    text = words(result.output)
    assert text.count("This line must stay exactly where it is.") == 2
    assert text.count("Prepared for") == 2 and text.count("by the team") == 2
    assert text.count("confidential") == 2
    assert "COMPANY_1" in text and "AMOUNT_1" in text
    with pikepdf.open(result.output) as pdf:
        assert "/Info" not in pdf.trailer and "/Names" not in pdf.Root and "/Annots" not in pdf.pages[0]
    assert not result.report.limits[1:], result.report.limits
    assert any("margin" in r for r in result.report.pictures_covered)


def test_rest_of_the_page_does_not_move(paper, tmp_path, options):
    out = anonymize(paper, tmp_path / "out.pdf", **options).output

    def place(path, words):
        page = pdfium.PdfDocument(path)[0].get_textpage()
        return page.get_charbox(page.get_text_range().index(words))

    assert place(paper, "This line must") == pytest.approx(place(out, "This line must"), abs=0.3)
    assert place(paper, "Prepared for") == pytest.approx(place(out, "Prepared for"), abs=0.3)
    # Behind a gap the line moves by up to a quarter of the letter size, so that nobody can measure the name.
    old, new = place(paper, "by the team"), place(out, "by the team")
    assert abs(old[0] - new[0]) <= 3 and old[1] == pytest.approx(new[1], abs=0.3)


def test_turned_page_and_old_version(paper, tmp_path, options):
    with pikepdf.open(paper, allow_overwriting_input=True) as pdf:
        pdf.pages[0].Rotate = 90
        pdf.pages[1].MediaBox = [-20, -20, 600, 830]
        pdf.save(paper)
    # An older version kept at the front of the file, as an incremental save does.
    paper.write_bytes(paper.read_bytes() + b"\n%% Zentrix Corp was here\n")
    out = anonymize(paper, tmp_path / "out.pdf", **options).output
    check(out)
    assert b"Zentrix" not in out.read_bytes()


def test_form_fields(tmp_path, options):
    path = tmp_path / "in.pdf"
    c = canvas.Canvas(str(path))
    c.drawString(72, 700, "Name:")
    c.acroForm.textfield(name="Zentrix Corp field", value="Marie Tremblay", x=120, y=690, width=200, height=20)
    c.save()
    out = anonymize(path, tmp_path / "out.pdf", **options).output
    check(out)
    assert "Name:" in words(out)


def test_inline_picture_and_actual_text(tmp_path, options):
    path = tmp_path / "in.pdf"
    pdf = pikepdf.new()
    pdf.add_blank_page(page_size=(300, 300))
    page = pdf.pages[0]
    page.Resources = pikepdf.Dictionary(Font=pikepdf.Dictionary(F=pikepdf.Dictionary(Type=pikepdf.Name.Font, Subtype=pikepdf.Name.Type1, BaseFont=pikepdf.Name.Helvetica)))
    page.Contents = pdf.make_stream(
        b"/Span <</ActualText (Marie Tremblay)>> BDC BT /F 12 Tf 14 TL 20 200 Td [(Zen) 40 (trix Co) -20 (rp pays)] TJ (Boreal Freight Demo Inc. too) ' 2 1 (Marie Tremblay left) \" ET EMC\n"
        b"q 30 0 0 30 20 100 cm BI /W 1 /H 1 /CS /G /BPC 8 ID \x00 EI Q"
    )
    pdf.save(path)
    out = anonymize(path, tmp_path / "out.pdf", **options).output
    check(out)
    text = words(out)
    assert "pays" in text and "too" in text and "left" in text
    assert "BI" not in raw(out)


def test_password_is_refused(paper, tmp_path, options):
    locked = tmp_path / "locked.pdf"
    with pikepdf.open(paper) as pdf:
        pdf.save(locked, encryption=pikepdf.Encryption(owner="a", user="b"))
    with pytest.raises(Unsupported, match="password"):
        anonymize(locked, tmp_path / "out.pdf", **options)


def _scan(tmp_path):
    image = Image.new("RGB", (1240, 900), "white")
    draw, font = ImageDraw.Draw(image), ImageFont.truetype(FONT, 28)
    draw.ellipse((80, 20, 180, 110), fill="#c22")
    draw.polygon([(190, 20), (260, 110), (150, 110)], fill="#22c")
    for i, line in enumerate(["Invoice for Boreal Freight Demo Inc.", "Total due: $187,500", "Contact: Marie Tremblay", "Thank you for your order", "Payment terms are on the back"]):
        draw.text((100, 220 + i * 70), line, font=font, fill="black")
    return image


@pytest.mark.skipif(not ocr.available(), reason="OCR is not installed")
@pytest.mark.parametrize("suffix", ["pdf", "jpg"])
def test_scan(tmp_path, options, suffix):
    image, path = _scan(tmp_path), tmp_path / f"in.{suffix}"
    if suffix == "pdf":
        c = canvas.Canvas(str(path), pagesize=(620, 450))
        c.drawImage(ImageReader(image), 0, 0, 620, 450)
        c.save()
    else:
        exif = Image.Exif()
        exif[0x010F] = "Camera of Paul Gagnon"
        exif.get_ifd(0x8825)[1] = "N"
        image.save(path, exif=exif)
    result = anonymize(path, tmp_path / f"out.{suffix}", **{**options, "ocr": True})
    if suffix == "pdf":
        check(result.output)
        shown = pdfium.PdfDocument(result.output)[0].render(scale=2).to_pil().convert("RGB")
    else:
        assert b"Gagnon" not in result.output.read_bytes()
        shown = Image.open(result.output)
        assert not shown.getexif()
    read = "\n".join(line.text for line in ocr.read(shown))
    assert "Thank you for your order" in read
    for secret in SECRETS:
        assert secret not in read
    # The two shapes of the logo are gone.
    w, h = shown.size
    for x, y in ((130, 65), (200, 90)):
        r, g, b = shown.getpixel((int(x * w / 1240), int(y * h / 900)))
        assert abs(r - g) < 25 and abs(g - b) < 25


def test_scan_without_ocr_is_refused(tmp_path, options):
    path = tmp_path / "in.pdf"
    c = canvas.Canvas(str(path), pagesize=(620, 450))
    c.drawImage(ImageReader(_scan(tmp_path)), 0, 0, 620, 450)
    c.save()
    with pytest.raises(Unsupported, match="OCR"):
        anonymize(path, tmp_path / "out.pdf", **options)




def test_text_that_runs_sideways(tmp_path, options):
    path = tmp_path / "in.pdf"
    c = canvas.Canvas(str(path))
    c.drawString(72, 700, "A level line that stays, for Zentrix Corp")
    for angle, x, y in ((90, 40, 200), (270, 500, 600), (180, 400, 300)):
        c.saveState()
        c.translate(x, y)
        c.rotate(angle)
        c.drawString(0, 0, f"Turned {angle} by Marie Tremblay under MSA-2024-0117 today")
        c.restoreState()
    c.save()
    result = anonymize(path, tmp_path / "out.pdf", **options)
    check(result.output)
    assert not [x for x in result.report.limits if "picture" in x]
    assert "A level line that stays, for" in words(result.output)
