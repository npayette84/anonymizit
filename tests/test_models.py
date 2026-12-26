"""What needs the language models or OCR. Skipped when they are not installed."""

import re
import time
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


REPORTED = "In a document, a university course number (DRT1234) was flagged as a Company name."


@models
@pytest.mark.parametrize("text, expected", [
    (REPORTED, REPORTED.replace("DRT1234", "REFERENCE_1")),
    # No word about teaching anywhere: the models go by the sentence, and called these companies, people, places and job titles.
    ("DRT 1234", "REFERENCE_1"),
    ("DRT1234 was a hard one.", "REFERENCE_1 was a hard one."),
    ("I am taking DRT1234 this winter.", "I am taking REFERENCE_1 this winter."),
    ("Je suis inscrit à DRT1234 cet hiver.", "Je suis inscrit à REFERENCE_1 cet hiver."),
    ("CS 101 starts on Monday at nine.", "REFERENCE_1 starts on Monday at nine."),
    ("We paid for ACC 510 out of the training budget.", "We paid for REFERENCE_1 out of the training budget."),
    ("Crédits transférés : ECN 1000, STT 1700.", "Crédits transférés : REFERENCE_1, REFERENCE_2."),
    ("CSC108H1 meets twice a week.", "REFERENCE_1 meets twice a week."),
    ("LINFO1101 commence lundi.", "REFERENCE_1 commence lundi."),
    ("Notes pour 420-KB1-LG et 201-NYA-05.", "Notes pour REFERENCE_1 et REFERENCE_2."),
    ("MATH-101(a) is full.", "REFERENCE_1 is full."),
    ("BIOL 101L lab report", "REFERENCE_1 lab report"),
    ("HIST 2020 and HIST 3001 are full.", "REFERENCE_1 and REFERENCE_2 are full."),
    ("PSYC2011_quiz.xlsx", "REFERENCE_1.xlsx"),
    ("The DRT program offers DRT1234.", "The COMPANY_1 program offers REFERENCE_1."),
    ("Thank you for the slides from LAW 6022.", "Thank you for the slides from REFERENCE_1."),
])
def test_a_course_number_is_a_reference_in_any_sentence(text, expected):
    assert clean(text) == expected


@models
@pytest.mark.parametrize("text, name", [
    ("RBC 1500 signed the lease.", "RBC"),
    ("MTL514 Inc. a payé.", "MTL514"),
    ("NKRT360 signed the contract.", "NKRT360"),
    ("Studio KVB 101 hired two people.", "KVB"),
])
@pytest.mark.parametrize("details", [True, False])
def test_a_company_that_looks_like_a_course_goes(text, name, details):
    assert name not in clean(text, hide_details=details)


@models
def test_a_course_number_that_was_found_is_not_a_company_with_courses_kept():
    assert clean(REPORTED, hide_details=False) == REPORTED
    assert clean("CS 101 starts on Monday at nine.", hide_details=False) == "REFERENCE_1 starts on Monday at nine."


@models
@pytest.mark.parametrize("text, expected", [
    ("Health Assessment (NURS 2090)", "REFERENCE_1 (REFERENCE_2)"),
    ("She teaches Organic Chemistry II and Linear Algebra.", "She teaches Organic Chemistry II and REFERENCE_1."),
])
def test_the_title_of_a_course_is_no_company(text, expected):
    assert clean(text) == expected


@models
@pytest.mark.parametrize("text", ["The students met Sarah Miller.", "The professor hired a manager.", "Our students rent rooms from Silver Lake Partners."])
def test_names_and_jobs_beside_students_keep_their_label(text):
    assert "REFERENCE" not in clean(text)
    assert clean(text) != text


def lines(*texts, **settings):
    finder = Finder(Settings(**settings))
    blocks = [Block(text) for text in texts]
    finder.learn(blocks)
    return [finder.clean(text) for text in texts]


@models
@pytest.mark.parametrize("details", [True, False])
def test_the_short_name_of_a_company_goes_in_a_text_about_teaching(details):
    now = lines("Our clients are colleges and universities.", "Green Leaf (“Leaf”) will supply the students.", "Leaf was late with the invoice.", hide_details=details)
    assert "Leaf" not in " ".join(now)
    now = lines("The university is near.", "Our students had lunch at First Light yesterday.", "Light was full.", hide_details=details)
    assert "Light" not in " ".join(now)


@models
@pytest.mark.parametrize("details", [True, False])
@pytest.mark.parametrize("first, then, names", [
    ("The students met Aurore Marchand.", "see Aurore and Marchand", ["Aurore", "Marchand"]),
    ("The professor invited Summer Rivers.", "file Rivers, page 3", ["Rivers"]),
    ("The contract with PIONEER 200 ends in June.", "the PIONEER budget", ["PIONEER"]),
    ("Les étudiants ont visité la Société Bonne Table.", "dossier Bonne Table", ["Bonne", "Table"]),
])
def test_only_the_label_changes_so_every_short_name_is_still_found(first, then, names, details):
    now = " ".join(lines(first, then, hide_details=details))
    assert not [name for name in names if name in now]


@models
@pytest.mark.parametrize("first, then", [("She works at the Department of History.", "The student passed HISTORY 3001."), ("Bio Lab Inc. sponsored the course.", "BIO 1153")])
def test_a_subject_in_the_name_of_a_company_is_still_a_course(first, then):
    now = lines(first, then)[1]
    assert "REFERENCE_1" in now and "COMPANY" not in now and "NUMBER" not in now


@models
def test_a_known_name_in_capitals_before_a_number_keeps_its_label():
    texts = ["Acme Inc. signed the lease.", "ACME 2500", "ACME 3100"]
    assert lines(*texts)[1:] == ["COMPANY_1 NUMBER_1", "COMPANY_1 NUMBER_2"]
    assert lines(*texts, hide_details=False)[1:] == ["COMPANY_1 2500", "COMPANY_1 3100"]
    assert lines("ACME 2500", known_names=["Acme Inc"], hide_details=False) == ["COMPANY_1 2500"]


@models
def test_a_company_in_one_file_that_looked_like_a_course_goes_in_the_next():
    finder = Finder(Settings())
    finder.learn([Block("NKRT 1000 was sold.")])
    finder.learn([Block("NKRT called.")])
    assert "NKRT" not in finder.clean("NKRT called.")


@models
@pytest.mark.parametrize("text", ["The board passed RESOLUTION APPROVING ACQUISITION: Harvest Moon joins in June.", "Students failed ENVIRONMENTAL SUSTAINABILITY REQUIREMENTS: Green Valley, Blue Mountain."])
def test_a_heading_in_capitals_is_read_quickly(text):
    clean("Warm up.")
    started = time.monotonic()
    clean(text)
    assert time.monotonic() - started < 10


@models
@pytest.mark.parametrize("text, stays", [("COGS 3000", "COGS"), ("KPI 100", "KPI"), ("AT 1500 HRS", "AT"), ("TOTAL 1500", "TOTAL")])
def test_an_everyday_abbreviation_before_a_number_stays(text, stays):
    assert stays in clean(text)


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
