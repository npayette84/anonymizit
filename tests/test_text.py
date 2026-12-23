import pytest

from anonymizit import LeakFound, NotBuiltYet, Settings, Unsupported, AnonymizitError, anonymize
from anonymizit.finders import Block, Finder

NO_MODELS = {"find_names": False, "ocr": False}


def clean(source, **settings):
    finder = Finder(Settings(**{**NO_MODELS, **settings}))
    lines = source.split("\n")
    finder.learn(Block(line) for line in lines)
    return "\n".join(finder.clean(line) for line in lines)


@pytest.mark.parametrize(
    "text, expected",
    [
        ("Paid $187,500 per year.", "Paid AMOUNT_1 per year."),
        ("Salaire de 187\u00a0500 $ par an.", "Salaire de AMOUNT_1 par an."),
        ("between $40k and $55k", "between AMOUNT_1"),
        ("a 15% bonus, 7,5 % de prime", "a PERCENT_1 bonus, PERCENT_2 de prime"),
        ("Signed March 4, 2024.", "Signed DATE_1."),
        ("le 1er juin 2025", "le DATE_1"),
        ("Contract MSA-2024-0117 applies.", "Contract REFERENCE_1 applies."),
        ("facture no 88213", "facture no REFERENCE_1"),
        ("the Chief Financial Officer signs", "the JOB_TITLE_1 signs"),
        ("la directrice des finances signe", "la JOB_TITLE_1 signe"),
        ("write to a.b@demo.example", "write to EMAIL_1"),
        ("call 514-555-0134 now", "call PHONE_1 now"),
        ("SIN: 046 454 286", "SIN: ID_NUMBER_1"),
        ("at 4120 Example Street, Suite 200, Toronto, ON M5V 2T6.", "at ADDRESS_1."),
        ("au 4120, rue Fictive, Laval (Québec) H7N 1A1.", "au ADDRESS_1."),
        ("We hired Quill Demo Ltd. today", "We hired COMPANY_1 today"),
        ("We have 42 employees.", "We have NUMBER_1."),
    ],
)
def test_finds(text, expected):
    assert clean(text) == expected


@pytest.mark.parametrize("text", ["4.1 The supplier delivers the work.", "See section 12 and page 3 of 9.", "Next steps are listed below.", "Chaque partie garde l'information confidentielle."])
def test_leaves_ordinary_text(text):
    assert clean(text) == text


def test_details_can_stay():
    text = "Marie Tremblay, Chief Financial Officer, earns $187,500 since March 4, 2024."
    assert clean(text, hide_details=False) == "PERSON_1, Chief Financial Officer, earns $187,500 since March 4, 2024."


def test_same_value_same_label():
    out = clean('Boreal Freight Demo Inc. ("BFD") signed.\nBFD paid $187,500.\nBoreal Freight Demo paid 187 500 $ on March 4, 2024, le 4 mars 2024.')
    assert out == 'COMPANY_1 ("COMPANY_1") signed.\nCOMPANY_1 paid AMOUNT_1.\nCOMPANY_1 paid AMOUNT_1 on DATE_1, le DATE_1.'


def test_a_name_found_late_goes_everywhere():
    assert clean("Tremblay called.\nThis is Marie Tremblay.") == "PERSON_1 called.\nThis is PERSON_1."


def test_modes():
    assert clean("Call 514-555-0134 now", text="remove") == "Call  now"
    assert "█" in clean("Call 514-555-0134 now", text="box")


def test_file_and_shared_labels(tmp_path):
    (tmp_path / "a.txt").write_text("Zentrix Corp wrote to Boreal Freight Demo Inc.", encoding="utf-8")
    (tmp_path / "b.txt").write_text("Boreal Freight Demo answered.", encoding="utf-8")
    finder = Finder(Settings(**NO_MODELS))
    one = anonymize(tmp_path / "a.txt", tmp_path / "a-out.txt", finder=finder)
    two = anonymize(tmp_path / "b.txt", tmp_path / "b-out.txt", finder=finder)
    assert one.output.read_text() == "COMPANY_1 wrote to COMPANY_2"
    assert two.output.read_text() == "COMPANY_2 answered."


def test_report_holds_no_original(tmp_path):
    source = tmp_path / "a.txt"
    source.write_text("Marie Tremblay earns $187,500 at Zentrix Corp. Ask Quorvane Belmister about 7731.", encoding="utf-8")
    result = anonymize(source, tmp_path / "out.txt", review_folder=tmp_path / "review", **NO_MODELS)
    report = result.report.as_text() + str(result.report.as_dict())
    for word in ("Tremblay", "187", "Zentrix", "Quorvane", "7731"):
        assert word not in report
    assert result.needs_review
    assert "Quorvane Belmister" in (tmp_path / "review" / "possible-names.txt").read_text()


def test_a_leak_stops_the_file(tmp_path, monkeypatch):
    source, target = tmp_path / "a.txt", tmp_path / "out.txt"
    source.write_text("Call 514-555-0134", encoding="utf-8")
    monkeypatch.setattr(Finder, "clean", lambda self, text, context="": (self.spans(text), text)[1])
    monkeypatch.setattr(Finder, "sweep", lambda self, text: text)  # the last sweep would repair it
    with pytest.raises(LeakFound):
        anonymize(source, target, **NO_MODELS)
    assert not target.exists()
    assert sorted(p.name for p in tmp_path.iterdir()) == ["a.txt"]


def test_refusals(tmp_path):
    source = tmp_path / "a.txt"
    source.write_text("x")
    with pytest.raises(NotBuiltYet):
        Settings(hide_industry=True)
    with pytest.raises(AnonymizitError):
        anonymize(source, source)
    with pytest.raises(AnonymizitError):
        anonymize(source, hide_everything=True)
    (tmp_path / "a.xlsx").write_text("x")
    with pytest.raises(Unsupported):
        anonymize(tmp_path / "a.xlsx")


@pytest.mark.parametrize("text, gone", [
    ("Tender PRJ_2024_019 closed.", "2024"),
    ("See Case 3:24-cv-01187 for more.", "01187"),
    ("Signed 21-Aug-2024 and amended 8/21/24.", "24"),
    ("Some 900 tenants and 58 nurses took part.", "900"),
    ("Net debt fell in Q3 2025.", "2025"),
    ("Up 150 points de base.", "150"),
])
def test_unexplained_numbers_go(text, gone):
    assert gone not in clean(text)


@pytest.mark.parametrize("text", [
    "Pay within 30 days, in 3 copies, at 10:30 am.",
    "See section 4.2, page 12 of 40, and Phase 2.",
    "The plant follows ISO 9001 and runs 24/7.",
])
def test_harmless_numbers_stay(text):
    assert clean(text) == text


def test_two_companies_stay_two():
    text = clean("Between Harcourt Partners LLP and Atelier Corbeau-Bleu s.e.n.c., the parties agree.")
    assert "COMPANY_1 and COMPANY_2" in text


def test_amount_and_date_side_by_side():
    assert clean("$121,000.00 May 4, 2020") == "AMOUNT_1 DATE_1"
