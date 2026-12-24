"""What needs the language models or OCR. Skipped when they are not installed."""

import re
from pathlib import Path

import pytest
from PIL import Image, ImageDraw, ImageFont
from fonts import FONT

from anonymizit import Settings, anonymize, ocr
from anonymizit.finders import Block, Finder, names

models = pytest.mark.skipif(not names.available(), reason="needs anonymizit[names] and the language models")


def clean(text, **settings):
    finder = Finder(Settings(**settings))
    finder.learn([Block(text)])
    return finder.clean(text)


@models
@pytest.mark.parametrize("text, name", [
    ("Send a copy to Gurpreet Dhillon today.", "Dhillon"),
    ("The invoice from Brindleway is late.", "Brindleway"),
    ("L'offre de Tesselade a été retenue.", "Tesselade"),
    ("Traiteur Mille-Feuilles a obtenu le contrat.", "Feuilles"),
])
def test_names_nobody_listed(text, name):
    assert name not in clean(text)


@models
@pytest.mark.parametrize("text, name", [
    ("The file goes to Dr R. White before Friday.", "White"),
    ("Le client P. Marchand a signé hier.", "Marchand"),
    ("Witness J. Brown was not there.", "Brown"),
    ("The rate is set out in Schedule A. Baker will present it.", "Baker"),
])
def test_a_surname_that_is_also_a_word(text, name):
    assert name not in clean(text)


@models
@pytest.mark.parametrize("text", [
    "This Agreement binds the Tenant, the Landlord and their heirs.",
    "Intellectual Property, Force Majeure and Change Orders are set out below.",
    "Veuillez lire le Manuel de sécurité avant d'entrer dans l'usine.",
    "Conservez cette lettre dans vos dossiers.",
    "Le Locataire répare les dommages qu'il cause.",
    "Quarterly Business Review",
])
def test_ordinary_capitals_stay(text):
    assert clean(text) == text


@models
@pytest.mark.parametrize("text", [
    "Le cours DRT1234 traite du droit des obligations.",
    "Le cours IFT1015 est offert. Les étudiants inscrits à IFT1015 doivent remettre le travail.",
    "Préalables : DRT 1234 et DRT2100",
    "The course INF-1120 is required in the first year.",
    "Le cours DRT 1234 est offert. J'ai réussi DRT 1234 en hiver.",
])
def test_course_numbers_are_no_names(text):
    """The models take them for companies, places and job titles."""
    assert clean(text, hide_details=False) == text
    assert set(re.findall(r"([A-Z_]+)_\d+", clean(text))) == {"REFERENCE"}


@models
def test_a_course_number_that_nothing_explains_gets_the_right_label():
    finder = Finder(Settings())
    blocks = [Block("DRT1234 : Introduction au droit"), Block("Les étudiants remettent le travail en mars.")]
    finder.learn(blocks)
    assert finder.clean(blocks[0].text) == "REFERENCE_1 : Introduction au droit"


@models
def test_the_short_name_of_a_company_like_nkrt360_goes_too():
    finder = Finder(Settings())
    blocks = [Block("Le bail est signé par NKRT360 (« Sommet »)."), Block("Sommet paie le loyer. Les étudiants aussi.")]
    finder.learn(blocks)
    assert finder.clean(blocks[1].text) == "COMPANY_1 paie le loyer. Les étudiants aussi."


@models
@pytest.mark.parametrize("text", [
    "Le cours NKRT 2024 est offert.",
    "The course of NKRT 1000 shares fell.",
    "NKRT360 signed the lease with us.",
    "Cours NKRT 130,50 $ à la clôture.\nLa banque NKRT 1000 a signé.",
    "En cours\u00a0NKRT 1234 au dossier.\nNKRT 1234 a signé.",
    "Le cours NKRT-2024 est offert.\nNKRT 500 a signé avec NKRT 2024.",
    "Golf course NKRT 1234.\nNKRT 1234 paid us.",
    "Le cours NKRT 1234 est offert.\nvoir NKRT_contrat.pdf",
    "Prerequisites: NKRT 100, NKRT 200\nNKRT 500 signed the lease. So did NKRT.",
    "In due course NKRT 1234 signed the lease.",
    "NKRT 1234 a signé le bail avec nous.\nÀ payer : NKRT",
    "En-cours : NKRT 1500, BZK 2200\nNKRT 1500 a payé sa facture hier.",
    "Sous le sigle NKRT360, la firme offre des services.\nNKRT360 a signé le bail.",
    "Frais de cours DRT 1234, NKRT 4242\nRemboursement sur NKRT 4242.",
    "Le cours NKRT 1500 points a baissé.",
])
@pytest.mark.parametrize("details", [True, False])
def test_a_company_before_a_number_still_goes(text, details):
    finder = Finder(Settings(hide_details=details))
    blocks = [Block(line) for line in text.split("\n")]
    finder.learn(blocks)
    assert not any("NKRT" in finder.clean(block.text) for block in blocks)


@models
def test_a_real_contract_text_stays_readable():
    text = (Path(__file__).parent.parent / "LICENSE").read_text(encoding="utf-8").split("APPENDIX")[0]
    blocks = [Block(re.sub(r"\s+", " ", part)) for part in text.split("\n\n")]
    finder = Finder(Settings())
    finder.learn(blocks)
    touched = sum(len(s.value.split()) for b in blocks for s in finder.spans(b.text))
    assert touched < 0.03 * len(text.split())


@pytest.mark.skipif(not ocr.available() or not Path(FONT).exists(), reason="needs anonymizit[ocr]")
def test_scan(tmp_path):
    image = Image.new("RGB", (1240, 500), "white")
    draw = ImageDraw.Draw(image)
    draw.text((80, 200), "Zentrix Corp pays $187,500 to the supplier today.", fill="black", font=ImageFont.truetype(FONT, 30))
    source = tmp_path / "in.png"
    image.save(source)
    out = anonymize(source, tmp_path / "out.png", known_names=["Zentrix Corp"], find_names=False).output
    text = " ".join(line.text for line in ocr.read(Image.open(out)))
    assert "Zentrix" not in text and "187" not in text
    assert "pays" in text and "supplier" in text
