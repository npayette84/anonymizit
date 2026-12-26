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


@pytest.mark.parametrize("text", ["Sa filiale est nommée."])
def test_a_verb_without_a_role_is_no_trouble(text):
    """The whole file was refused."""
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


@pytest.mark.parametrize(
    "text, expected",
    [
        ("Aux étudiants : dans DRT1234, sa première partie porte sur les contrats.", "Aux étudiants : dans REFERENCE_1, sa première partie porte sur les contrats."),
        ("Le cours DRT1234 co-enseigné par la faculté.", "Le cours REFERENCE_1 co-enseigné par la faculté."),
        ("Le Locataire remet au Bailleur sa clé.", "Le Locataire remet au Bailleur sa clé."),
        ("The Tenant co-signs the lease.", "The Tenant co-signs the lease."),
        # The name in front still goes.
        ("Marie sa voisine est venue.", "PERSON_1 sa voisine est venue."),
        ("Selon Zentrix, sa filiale a signé.", "Selon COMPANY_1, sa filiale a signé."),
        ("Quill Demo Inc. co-signs the lease.", "COMPANY_1 co-signs the lease."),
        # And these are legal forms.
        ("Zentrix SA a signé.", "COMPANY_1 a signé."),
        ("Zentrix sa a signé.", "COMPANY_1 a signé."),
        ("Zentrix, SA, à Laval", "COMPANY_1, à PLACE_1"),
        ("Quill Demo co paid.", "COMPANY_1 paid."),
    ],
)
def test_sa_and_co_are_words_too(text, expected):
    assert clean(text) == expected


@pytest.mark.parametrize(
    "text, expected",
    [
        ("Le cours DRT 1234 est offert.\nJ'ai réussi DRT 1234.", "Le cours REFERENCE_1 est offert.\nJ'ai réussi REFERENCE_1."),
        ("Préalables : DRT 1234, DRT 2345 et IFT1015", "Préalables : REFERENCE_1, REFERENCE_2 et REFERENCE_3"),
        ("Prerequisites: ACCT 301, MATH-140; BIOL2010", "Prerequisites: REFERENCE_1, REFERENCE_2; REFERENCE_3"),
        ("The standard is ISO 27001.", "The standard is ISO 27001."),
        ("Le cours NKRT 2024 est offert.", "Le cours NKRT DATE_1 est offert."),
    ],
)
def test_course_numbers_are_references(text, expected):
    assert clean(text) == expected


def test_a_course_number_before_sa_stays_with_keep_details():
    text = "Le cours DRT1234 est offert.\nDans DRT1234, sa première partie porte sur les contrats."
    assert clean(text, hide_details=False) == text


@pytest.mark.parametrize(
    "text, name",
    [
        ("Property Management Ltd co-signs the lease.", "Property"),
        ("We heard that Safety First Inc co-signs the lease.", "Safety"),
        ("Selon First Aid Training SA, sa voisine est venue.", "Training"),
        ("Hier, Marchand ltée co-signe le bail.", "Marchand"),
        ("Silver Lake co-signs the lease.", "Silver"),
        ("MARIE sa voisine est venue.", "MARIE"),
        ("Rose co-signs the lease.", "Rose"),
        ("Price co-signs the lease.", "Price"),
        ("Boucher sa voisine est venue.", "Boucher"),
        ("An Tran co-owns the house.", "An "),
        ("Dans NKRT360, sa filiale est nommée.", "NKRT360"),
        ("MTL514 Inc. signed the lease.", "MTL514"),
        ("Le cours MTL514 Inc. est offert.", "MTL514"),
        ("Entreprises BZK360 a signé.", "BZK360"),
    ],
)
@pytest.mark.parametrize("details", [True, False])
def test_a_name_before_sa_or_co_or_with_a_number_goes(text, name, details):
    assert name not in clean(text, hide_details=details)


def test_two_who_sign_together_do_not_become_one_person():
    text = "Marie Tremblay et le Locataire co-signent le bail.\nLe Locataire paie le loyer chaque mois."
    assert clean(text) == "COMPANY_1 co-signent le bail.\nLe Locataire paie le loyer chaque mois."


@pytest.mark.parametrize("hyphen", ["\u2011", "\u2010", "-\u200b", "\u00ad-"])
def test_a_course_number_with_an_odd_hyphen(hyphen):
    text = f"Le cours DRT{hyphen}1234 est offert.\nDans DRT{hyphen}1234, sa première partie porte sur les contrats."
    assert clean(text, hide_details=False) == text


def test_a_name_from_an_earlier_file_does_not_become_a_course():
    """Hidden once too often is better than a name that shows."""
    finder = Finder(Settings(find_names=False, hide_details=False, known_names=["NKRT360 Inc."]))
    texts = ["Dans DRT1234, sa première partie porte sur les contrats.", "Le cours NKRT360 et le cours DRT1234 sont offerts."]
    for text in texts:
        finder.learn([Block(text)])
    assert finder.clean(texts[1]) == "Le cours COMPANY_1 et le cours REFERENCE_1 sont offerts."


def test_a_group_number_does_not_hide_the_course():
    text = "Le cours DRT1234 est offert.\nGroupes : DRT1234-01, DRT1234-02"
    assert clean(text, hide_details=False) == text


def test_a_teacher_beside_a_course_number_is_known_elsewhere():
    text = "Le cours DRT 1234 est offert.\nMme Tremblay DRT 1234 lundi.\nHier Tremblay est venue."
    assert clean(text) == "Le cours REFERENCE_1 est offert.\nMme PERSON_1 REFERENCE_1 lundi.\nHier PERSON_1 est venue."


@pytest.mark.parametrize("text", ["A co-signer is required.", "I co-own the house.", "Any co-tenant may sign.", "Malgré sa demande, rien.", "Le Bailleur, sa conjointe et le Locataire signent."])
def test_everyday_words_before_sa_and_co_stay(text):
    assert clean(text) == text


def test_a_listed_name_wins_over_a_course_number():
    text = "Le cours DRT 1234 est offert. Le cours IFT1015 aussi."
    assert clean(text, known_names=["DRT", "IFT1015"], hide_details=False) == "Le cours COMPANY_1 1234 est offert. Le cours COMPANY_2 aussi."
