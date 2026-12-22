"""What needs the language models or OCR. Skipped when they are not installed."""

import re
from pathlib import Path

import pytest
from PIL import Image, ImageDraw, ImageFont

from anonymizit import Settings, anonymize, ocr
from anonymizit.finders import Block, Finder, names

FONT = "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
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
