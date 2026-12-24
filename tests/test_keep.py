"""What somebody chose to keep stays readable, and nothing else does."""

import datetime
import json
import re
import time

import docx
import openpyxl
import pptx
import pypdfium2 as pdfium
import pytest
from reportlab.pdfgen import canvas

from anonymizit import AnonymizitError, Settings, anonymize
from anonymizit.cli import main
from anonymizit.engines import vba, vba_clean
from anonymizit.engines.text import _lines
from anonymizit.errors import LeakFound
from anonymizit.finders import Block, Finder
from anonymizit.report import Report
from anonymizit.settings import KEEP

TEXT = (
    "Paul Roy, directeur des ventes chez Quill Demo Inc., a payé 187 500 $ le 4 mars 2024, soit 12,5 %.\n"
    "Au T3 2024, le contrat C-2024-311 couvre 240 employés. Le cours DRT 1234 est offert. Écrire à paul@quill.example ou 514 555-0199."
)
# One value of each kind in TEXT.
VALUES = {
    "job-titles": "directeur des ventes",
    "amounts": "187 500 $",
    "percentages": "12,5 %",
    "dates": "4 mars 2024",
    "periods": "T3 2024",
    "references": "C-2024-311",
    "courses": "DRT 1234",
    "counts": "240 employés",
}
ALWAYS = ["Paul", "Roy", "Quill", "paul@quill.example", "555-0199"]


def clean(text, **settings):
    finder = Finder(Settings(**{"find_names": False, **settings}))
    lines = text.split("\n")
    finder.learn(Block(line) for line in lines)
    return "\n".join(finder.clean(line) for line in lines)


def left(text):
    return {kind for kind, value in VALUES.items() if value in text}


@pytest.mark.parametrize("kind", VALUES)
def test_one_kind_stays_alone(kind):
    out = clean(TEXT, keep={kind})
    assert left(out) == {kind}
    assert not any(value in out for value in ALWAYS)


@pytest.mark.parametrize("kind", VALUES)
def test_one_kind_goes_alone(kind):
    assert left(clean(TEXT, keep=set(KEEP) - {kind})) == set(VALUES) - {kind}


def test_every_kind_is_what_keep_details_does():
    assert clean(TEXT, keep=set(KEEP)) == clean(TEXT, hide_details=False)
    assert left(clean(TEXT, keep=set(KEEP))) == set(VALUES)


@pytest.mark.parametrize(
    "text, keep, expected",
    [
        ("Paid on March 4, 2024 and in March 2024.", "periods", "Paid on DATE_1 and in March 2024."),
        ("Paid on March 4, 2024 and in March 2024.", "dates", "Paid on March 4, 2024 and in DATE_1."),
        ("Paid on 2024-03-04, 03/04/2024 and Q3 2024.", "periods", "Paid on DATE_1, DATE_2 and Q3 2024."),
        # A name inside a kept value still goes.
        ("Contract: BFD-2024-17", "references", "Contract: COMPANY_1-2024-17"),
        ("Call 514 555-0199 about contract 2024-311.", "references", "Call PHONE_1 about contract 2024-311."),
        ("SIN 046 454 286 for 5,000 people", "numbers", "SIN ID_NUMBER_1 for NUMBER_1"),
    ],
)
def test_what_lies_inside(text, keep, expected):
    assert clean(text, keep={keep}, known_names=["BFD"]) == expected


@pytest.mark.parametrize(
    "text, keep, value",
    [
        # Next to an amount, or in a sentence about money.
        ("Invoice 88412 $5,000.00 due", "amounts", "88412"),
        ("Account 1234567 USD 5,000", "amounts", "1234567"),
        ("Paid $500 and 88412 is the file.", "amounts", "88412"),
        ("Payment for badge 88412 was late. Salary of 48213 is high.", "amounts", "8"),
        # Somebody's own numbers.
        ("Employee number 48213 left.", "references", "48213"),
        ("Compte 815-30-123456-7 fermé.", "references", "123456"),
        ("Permis T123456789", "references", "T123456789"),
        ("Bearer of AB123456.", "references", "AB123456"),
        ("Employee jsmith42 left.", "references", "jsmith42"),
        ("Projet Tremblay-2024 et client Tremblay2024.", "references", "Tremblay"),
        ("Badge no. 48213 is lost.", "numbers", "48213"),
        ("My number is 1234567.", "numbers", "1234567"),
        ("Employee 48213 and 48214 left.", "numbers", "48214"),
        ("Card ending in 4242.", "numbers", "4242"),
        ("Badge of Paul is 48213", "numbers", "48213"),
        ("Password: 482134", "numbers", "482134"),
        ("CVV 482", "numbers", "482"),
        ("Badge 48213 was lost. The guard saw 48213.", "numbers", "48213"),
        ("PIN 4821 for staff. Badge 48213 for employees.", "counts", "4821"),
        ("MRN-482134 and ACC-1234567 closed.", "references", "1234567"),
        ("Order: wire to 815-30-123456-7", "references", "123456"),
        ("Invoice for jd4821, in order to reach T1234567.", "references", "4"),
        ("Account 1234567 CAD opened.", "amounts", "1234567"),
        ("Badge 48213 CAD $5,000", "amounts", "48213"),
        ("Fee $500 - 48213 is his badge.", "amounts", "48213"),
        ("Employee no.:\t48213", "numbers", "48213"),
        ("PIN:\t1987", "periods", "1987"),
        ("Account:\tCAD 1234567", "amounts", "1234567"),
        ("PIN:\t4821 staff", "counts", "4821"),
        ("employee_id=48213", "numbers", "48213"),
        ("Contract 2024-17, EMP-48213 signed.", "references", "48213"),
        ("Invoice 88412, 555-0199", "references", "555-0199"),
        ("Employee file 48213", "references", "48213"),
        ("Tax file number 482134", "references", "482134"),
        ("Virement au 1234 5678 9012.", "numbers", "5678"),
        ("Employees: Paul (48213), Marie (48214), Eva (48215)", "numbers", "48215"),
        ("Employee 48213 was replaced by 48214.", "numbers", "48214"),
        ("Account of Mr. Paul Roy: 482134", "numbers", "482134"),
        ("Username 48213", "numbers", "48213"),
        ("Paul Roy, born March 4, 1980, lives here.", "dates", "1980"),
        ("Né le 4 mars 1980 à Laval.", "dates", "1980"),
        ("Né à Trois-Rivières, au Québec, le 4 mars 1980", "dates", "1980"),
        ("D.O.B.: 1980-03-04", "dates", "1980"),
        ("DDN : 1980-03-04", "dates", "1980"),
        ("Your personnel number is 66124", "numbers", "66124"),
        ("Dossier médical no 66124", "references", "66124"),
        ("HR file 55123", "references", "55123"),
        # The shape of a date, and no date.
        ("Sort code 20-45-67.", "dates", "45"),
        ("Dossier fermé 4512-88-99.", "dates", "4512"),
        ("Room S214, poste 2041. Badge 1955.", "periods", "2"),
        # A day that stands a little apart from its month.
        ("Le 4  mars 2024 et le 5, avril 2024.", "periods", "2024"),
    ],
)
def test_what_only_looks_like_it_goes(text, keep, value):
    assert value not in re.sub(r"_\d\b", "", clean(text, keep={keep}))


@pytest.mark.parametrize(
    "keep, text",
    [
        ("references", "PO 123456 and P.O. 123457. Contract ID: C-2024-311. Invoice ID 88416. Contract no. 2024-17. Invoices 88412, 88413 and 88414. INV88415. PROJ-2024-17."),
        ("references", "Contract C-2024-311 is signed.\nC-2024-311 ends soon."),
        ("periods", "Project 2024. Since 2019. Founded in 1987. In 2023-2024, Q3-2024 and mid-2024."),
        ("counts", "A team of 12. Headcount: 240. We have 1,200 employees. Employees: 240. Headcount of 240. The tool has 240 users."),
        ("amounts", "From $500 to 600, $2-3 million, 5 000 $, 200 euros and 5,000 CAD."),
        ("dates", "March 4, 2024, le 4 mars 2024, 2024-03-04 and 03/04/2024. Client since March 4, 2024."),
        ("numbers", "We wrote 45,000 letters. The client bought 12 chairs."),
    ],
)
def test_plain_cases_stay(keep, text):
    assert clean(text, keep={keep}) == text


def test_the_amount_beside_a_number_stays():
    assert clean("Invoice 88412 $5,000.00 due", keep={"amounts"}) == "Invoice REFERENCE_1 $5,000.00 due"
    assert clean("Total 5 000 $ 3 articles", keep={"amounts"}).count("5 000") == 0  # not sure, so it goes


@pytest.mark.parametrize("head, value", [("SIN", "046454286"), ("Bank account", "1234567"), ("Employee no.", "48213"), ("Passport", "AB123456")])
def test_the_head_of_a_column_says_whose_number_it_is(head, value):
    finder = Finder(Settings(find_names=False, keep={"numbers", "references"}))
    finder.learn([Block(value, head)])
    assert value not in finder.clean(value, head)


@pytest.mark.parametrize(
    "keep, lines",
    [
        ("dates", ["Signé le 4 mars 2024.", "Budget de mars 2024 approuvé."]),
        ("counts", ["The budget is 1,200.", "We have 1,200 employees."]),
        ("numbers", ["The project cost 45,000.", "The plant makes 45,000 a day."]),
        ("references", ["Invoice 88412 is open.", "88412: payment received."]),
        ("references", ["File PV-2024-03-04 is attached.", "Meeting held on 2024-03-04."]),
        ("dates", ["Notes from the call with clients\n4 March 2024", "The March 2024 budget is ready."]),
    ],
)
def test_a_part_of_what_stays_does_not_stop_the_file(tmp_path, keep, lines):
    """March 2024 goes, 4 March 2024 stays: that is what was asked."""
    (tmp_path / "in.txt").write_text("\n".join(lines), encoding="utf-8")
    out = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", find_names=False, keep={keep}).output.read_text(encoding="utf-8")
    assert [line in out for line in lines] in ([True, False], [False, True])


def test_other_ways_to_write_a_kept_name_still_go():
    text = 'Quill Demo Inc. (the "QDI") signed.\nQuill Demo pays QDI.'
    assert clean(text, keep_values=["Quill Demo Inc."]) == 'Quill Demo Inc. (the "COMPANY_1") signed.\nCOMPANY_1 pays COMPANY_1.'


@pytest.mark.parametrize(
    "text, value, expected",
    [
        ("Quill Demo Inc. paid.", "Quill Demo Inc.", "Quill Demo Inc. paid."),
        ("Mr. Paul Roy paid. Roy left.", "Roy", "Mr. PERSON_1 paid. Roy left."),
        ("Write to paul@quill.example or eva@quill.example.", "paul@quill.example", "Write to paul@quill.example or EMAIL_1."),
        ("Write to paul@quill.example.", "quill.example", "Write to EMAIL_1."),
        ("The bill is 187,500 $ or 500 $.", "500 $", "The bill is AMOUNT_1 or 500 $."),
        ("Call 514 555-0199.", "514 555-0199", "Call 514 555-0199."),
        ("Paul Roy, directeur des ventes chez Quill Demo Inc., a payé.", "Quill Demo Inc.", "PERSON_1, JOB_TITLE_1 Quill Demo Inc., a payé."),
        ("O'Brien Demo Inc. paid.", "Brien Demo Inc.", "COMPANY_1 paid."),
    ],
)
def test_one_exact_value_stays(text, value, expected):
    assert clean(text, keep_values=[value]) == expected


def test_a_value_cannot_go_and_stay():
    with pytest.raises(AnonymizitError, match="cannot be"):
        Finder(Settings(known_names=["Boreal Demo Inc. | Boreal"], keep_values=["Boreal"]))


def test_a_kind_that_does_not_exist_is_refused():
    with pytest.raises(AnonymizitError, match="companies"):
        Settings(keep={"companies"})


def test_the_report_counts_what_stayed_and_never_shows_it(tmp_path):
    source = tmp_path / "letter.txt"
    source.write_text(TEXT, encoding="utf-8")
    result = anonymize(source, tmp_path / "out.txt", find_names=False, keep={"amounts", "percentages", "numbers"}, keep_values=["paul@quill.example"])
    assert "paul@quill.example" in result.output.read_text(encoding="utf-8")
    kept = result.report.as_dict()["kept_on_purpose"]
    assert kept == {KEEP["amounts"]: 1, KEEP["percentages"]: 1, KEEP["numbers"]: 0, "exact values you chose": 1}
    text = result.report.as_text() + json.dumps(result.report.as_dict())
    assert "you chose to keep it" in text and not re.search(r"187|12,5|quill", text)


# --- every type of file ----------------------------------------------------------------------------------------

LINES = ["Paul Roy, director of sales at Boreal Demo Inc., paid $187,500 on March 4, 2024.", "Contract C-2024-311 covers 240 employees. Write to paul@boreal.example."]
CHOICE = {"find_names": False, "ocr": False, "known_names": ["Boreal Demo Inc. | Boreal", "person: Paul Roy"], "keep": {"amounts"}, "keep_values": ["paul@boreal.example", "C-2024-311"]}


def reading(path):
    if path.suffix == ".txt":
        return path.read_text()
    if path.suffix == ".docx":
        return "\n".join(p.text for p in docx.Document(path).paragraphs)
    if path.suffix == ".pptx":
        return "\n".join(shape.text_frame.text for slide in pptx.Presentation(path).slides for shape in slide.shapes)
    if path.suffix == ".pdf":
        return "\n".join(page.get_textpage().get_text_range() for page in pdfium.PdfDocument(path))
    return "\n".join(str(cell) for row in openpyxl.load_workbook(path).active.iter_rows(values_only=True) for cell in row)


def written(path):
    if path.suffix == ".docx":
        document = docx.Document()
        for line in LINES:
            document.add_paragraph(line)
        document.save(path)
    elif path.suffix == ".pptx":
        show = pptx.Presentation()
        slide = show.slides.add_slide(show.slide_layouts[6])
        slide.shapes.add_textbox(0, 0, 9_000_000, 900_000).text_frame.text = "\n".join(LINES)
        show.save(path)
    elif path.suffix == ".pdf":
        page = canvas.Canvas(str(path))
        for i, line in enumerate(LINES):
            page.drawString(40, 700 - 30 * i, line)
        page.save()
    else:
        book = openpyxl.Workbook()
        for line in LINES:
            book.active.append([line])
        book.save(path)
    return path


@pytest.mark.parametrize("suffix", [".docx", ".pptx", ".pdf", ".xlsx"])
def test_in_every_type_of_file(tmp_path, suffix):
    result = anonymize(written(tmp_path / f"in{suffix}"), tmp_path / f"out{suffix}", **CHOICE)
    text = reading(result.output)
    assert all(value in text for value in ("$187,500", "paul@boreal.example", "C-2024-311"))
    assert not any(value in text for value in ("Paul Roy", "director", "Boreal Demo", "March", "240"))
    assert result.report.kept[KEEP["amounts"]] == 1 and result.report.kept["exact values you chose"] == 2


@pytest.mark.parametrize(
    "choice, lines",
    [
        ({"keep_values": ["Paul Roy"]}, ["Paul Roy signed the plan today. Mr. Roy will call the other side next week."]),
        ({"keep": {"amounts"}}, ["The price rose to 45,000 last year. The client paid 45,000 CAD in May."]),
        ({"keep": {"amounts"}}, ["The fee is 45,000 this year, so $45,000 is due."]),
        ({"keep": {"references"}}, ["A fee is due for file 88412. The payment of 88412 is late."]),
        ({"keep": {"counts"}}, ["Sales grew by 1,200 this year. We have 1,200 employees."]),
    ],
)
def test_a_pdf_that_shows_and_hides_the_same_value(tmp_path, choice, lines):
    page = canvas.Canvas(str(tmp_path / "in.pdf"))
    for i, line in enumerate(lines):
        page.drawString(72, 700 - 16 * i, line)
    page.save()
    text = reading(anonymize(tmp_path / "in.pdf", tmp_path / "out.pdf", find_names=False, **choice).output)
    assert any(value in text for value in ("Paul Roy", "45,000 CAD", "$45,000", "88412", "1,200 employees"))


TABLE = [["Name", "SIN", "Badge"], ["Paul Roy", "046454286", "48213"], ["Eva Roy", "130692544", "48214"], ["Ann Roy", "193456787", "48215"]]
SECRET = [value for row in TABLE[1:] for value in row[1:]]


@pytest.mark.parametrize("keep", ["cell-numbers", "numbers", "references", "amounts"])
def test_a_column_of_personal_numbers_in_a_workbook(tmp_path, keep):
    """Typed as texts, so the nearest text above the third row is a number and not the heading."""
    book = openpyxl.Workbook()
    for row in TABLE:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    text = reading(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={keep}).output)
    assert not any(value in text for value in SECRET)


def test_a_column_of_personal_numbers_in_a_pdf(tmp_path):
    page = canvas.Canvas(str(tmp_path / "in.pdf"))
    for i, row in enumerate(TABLE):
        for j, value in enumerate(row):
            page.drawString(72 + 150 * j, 700 - 20 * i, value)
    page.save()
    text = reading(anonymize(tmp_path / "in.pdf", tmp_path / "out.pdf", find_names=False, keep={"numbers"}).output)
    assert not any(value in text for value in SECRET)


def test_the_report_says_that_days_of_birth_stay(tmp_path):
    book = openpyxl.Workbook()
    for row in [["Name", "Date of birth"], ["Paul Roy", datetime.date(1980, 3, 4)]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    assert "Days of birth" in anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"dates"}).report.as_text()


def test_a_kept_name_can_go_on_in_the_next_line(tmp_path):
    page = canvas.Canvas(str(tmp_path / "in.pdf"))
    for i, line in enumerate(["We wrote to Quill Demo", "Inc. about it. Quill Demo Inc. agreed. So did Boreal", "Demo Inc. in the end."]):
        page.drawString(72, 700 - 16 * i, line)
    page.save()
    text = reading(anonymize(tmp_path / "in.pdf", tmp_path / "out.pdf", find_names=False, keep_values=["Quill Demo Inc."]).output)
    assert "Quill Demo Inc. agreed" in text and "Boreal" not in text


def budget(tmp_path):
    book = openpyxl.Workbook()
    for row in [["Client", "Amount", "Note"], ["Boreal Demo", 520000, "Paid 520,000 $ by Zentrix Corp"], ["Quill Demo", 6200, "Phase 2"], ["Total", "=SUM(B2:B3)", "Rate 12.5%"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    return tmp_path / "in.xlsx"


def cells(path):
    return [list(row) for row in openpyxl.load_workbook(path).active.iter_rows(values_only=True)]


def test_numbers_in_cells_are_a_choice_of_their_own(tmp_path):
    rows = cells(anonymize(budget(tmp_path), tmp_path / "out.xlsx", find_names=False, keep={"cell-numbers"}).output)
    assert [row[1] for row in rows[1:]] == [520000, 6200, "=SUM(B2:B3)"]
    assert not any(value in str(rows) for value in ("Boreal", "Quill", "Zentrix", "520,000", "12.5"))


def test_a_number_typed_as_a_text_is_a_number_of_a_cell(tmp_path):
    book = openpyxl.Workbook()
    for row in [["Item", "Price"], ["Work", "12500"], ["Rest", "13,700.50"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    rows = cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"cell-numbers"}).output)
    assert [row[1] for row in rows] == ["Price", "12500", "13,700.50"]


def test_numbers_in_texts_leave_a_number_typed_as_a_text_alone(tmp_path):
    book = openpyxl.Workbook()
    for row in [["Item", "Price", "Note"], ["Work", "12500", "See line 48213 of the list"], ["Rest", "$13,700.50", "Since 2019"], ["Same", "15200", "x"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    result = anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"numbers", "amounts", "periods"}, keep_values=["15200"])
    rows = cells(result.output)
    assert not {"12500", "$13,700.50"} & {row[1] for row in rows} and [row[2] for row in rows[1:3]] == ["See line 48213 of the list", "Since 2019"]
    assert rows[1][1].isdigit() and rows[3][1] == "15200" and result.report.kept["amounts of money in texts"] == 0


def test_every_code_under_a_heading_over_contracts_stays(tmp_path):
    book = openpyxl.Workbook()
    for row in [["Name", "Contract no."], ["North", "C-2024-311"], ["South", "C-2024-312"], ["West", "C-2024-313"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    rows = cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output)
    assert [row[1] for row in rows[1:]] == ["C-2024-311", "C-2024-312", "C-2024-313"]


@pytest.mark.parametrize("column", [
    ["Medical record", "File no.", "A-2024-311", "A-2024-312"],
    ["Medical record", "(confidential)", "File no.", "48213", "48214"],
    ["Student", "File #", "48213", "48214"],
    ["Contract no.", "C1", None, "Candidate no.", "EB-2024-31", "EB-2024-32"],
    ["Contract no.", "C1", None, "EB-2024-31", "EB-2024-32"],
    ["Contract no.", "C1", "Nurse", "48213", "48214"],
    ["Contract no.", "C1", "Nurses 2024", "EB-2024-31", "EB-2024-32"],
    ["Contract no.", "C1", 2024, "EB-2024-31", "EB-2024-32"],
    ["Contract no.", "C1", "Employee identification number (as of January 1, 2024)", "EB-2024-31", "EB-2024-32"],
    ["Files", "Volunteer", "AB-2024-13", "48214"],
    ["Contract no.", "C1", None, "EB-2024-31 (permit)", "48213 (badge)", "48214 - employee"],
    ["Contract no.", "C1", "EB-2024-31, born 1980"],
    ["Contract no.", "C1", "Nurse-2024", "EB-2024-31", "EB-2024-32"],
    ["Contract no.", "1", "Ward3", "EB-2024-31", "EB-2024-32"],
    ["Employee ID", "48213", "Contract no.", "C1", "Date of birth", "4 March 1980", "Employee ID", "48216", "48217"],
    ["Employee ID", "48213", "Contract no.", "C1", "Nurse", "48216", "48217"],
])
def test_a_heading_over_contracts_ends_with_its_codes(tmp_path, column):
    book = openpyxl.Workbook()
    for value in column:
        book.active.append(["x", value])
    book.save(tmp_path / "in.xlsx")
    rows = cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output)
    assert not [value for value in column if (code := re.match(r"(?:E?[AB]-2024-|48)\d+", str(value))) and code[0] in str(rows)]


@pytest.mark.parametrize("beside, heads", [("Patient", ["File no."]), ("Patients", ["Case number"]), ("x", ["Employee identification number (as of January 1, 2024)", "File no."])])
def test_a_file_of_somebody_is_no_contract(tmp_path, beside, heads):
    book = openpyxl.Workbook()
    for row in [*([beside, head] for head in heads), ["Eva", "A-2024-311"], ["Al", "A-2024-312"], ["Bo", "A-2024-313"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    rows = cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output)
    assert "A-2024" not in str(rows)


@pytest.mark.parametrize("heads", [
    ["Patient name", "File no."], ["Employee name", "Visit", "File no."], ["File no.", "Patient"], ["Employé", "Dossier no"], ["Name", "Case number"], ["No de dossier", "Montant", "Prénom"], ["Client name", "Reference"],
])
def test_a_file_in_a_table_about_people(tmp_path, heads):
    book = openpyxl.Workbook()
    book.active.append(heads)
    for n in range(3):
        book.active.append([f"A-2024-31{n}" if re.match("File|Dossier|Case|No de|Ref", head) else "x" for head in heads])
    book.save(tmp_path / "in.xlsx")
    rows = cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output)
    assert "A-2024" not in str(rows)


def test_files_and_contracts_that_are_nobodys(tmp_path):
    book = openpyxl.Workbook()
    for row in [["Name", "Contract no.", "Project", "Year"], ["x", "C-2024-311", "y", 2024], [], ["Project", "File no."], ["y", "F-2024-311"], ["z", "F-2024-312"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    rows = str(cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output))
    assert all(code in rows for code in ["C-2024-311", "F-2024-311", "F-2024-312"])


@pytest.mark.parametrize("column", [["Contract no.", 88412, 88413, "E-48213", "E-48214"], ["Contract no.", None, None, "E-48213"]])
def test_the_first_code_after_the_end_of_a_heading(tmp_path, column):
    book = openpyxl.Workbook()
    for value in column:
        book.active.append(["x", value])
    book.save(tmp_path / "in.xlsx")
    rows = str(cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output))
    assert "E-4821" not in rows


@pytest.mark.parametrize("keep, column", [
    ({"numbers"}, ["Contract no.", None, "48213 ok"]), (KEEP.keys() - {"references"}, ["File no.", "48213 ok"]), ({"periods"}, ["Contract no.", None, "2023-2024"]),
    (KEEP.keys() - {"amounts"}, ["Numéro de dossier médical à la clinique de Kapuskasing", "48213"]),
])
def test_a_heading_that_ended_still_hides(tmp_path, keep, column):
    book = openpyxl.Workbook()
    for value in column:
        book.active.append(["x", value])
    book.save(tmp_path / "in.xlsx")
    rows = str(cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep=set(keep)).output))
    assert "48213" not in rows and "2023" not in rows


@pytest.mark.parametrize("head", ["Purchase order no.", "Work order #", "Original contract number", "Bon de commande no"])
def test_a_longer_heading_over_orders(tmp_path, head):
    book = openpyxl.Workbook()
    for row in [["Item", head], ["x", "A-2024-311"], ["y", "A-2024-312"]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    rows = str(cells(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"references"}).output))
    assert "A-2024-311" in rows and "A-2024-312" in rows


def test_a_kept_name_does_not_reach_over_an_empty_line(tmp_path):
    (tmp_path / "in.txt").write_text("Present:\nAnna\n\nRoy\nPaul\n")
    out = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", find_names=False, known_names=["person: Anna Tremblay", "person: Roy Martin"], keep_values=["Anna Roy"]).output.read_text()
    assert "Anna" not in out and "Roy" not in out


@pytest.mark.parametrize("line", ["On 4 March 2024 we met Quill Demo\nInc. Badge number:", "The people who came to the meeting yesterday work at Quill Demo\nInc. Employee number:"])
def test_a_label_after_a_name_from_the_line_before(tmp_path, line):
    (tmp_path / "in.txt").write_text(f"{line}\n48213\n")
    out = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", find_names=False, keep={"numbers", "references"}, keep_values=["Quill Demo Inc."]).output.read_text()
    assert "Quill Demo\nInc." in out and "48213" not in out


def test_a_kept_amount_in_a_macro():
    settings = Settings(find_names=False, keep_values=["$5,000"])
    code = 'Sub Update()\n    MsgBox "$5,000"\n    MsgBox "$5,100"\nEnd Sub\n'
    data = vba_clean.clean_project(vba.write(vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, code)])), Finder(settings), settings, Report())
    text = vba.read(data).modules[0].code
    assert '"$5,000"' in text and "5,100" not in text


@pytest.mark.parametrize("keep, stays, goes", [
    ({"amounts"}, ["$5,000 / $6,100"], ["$7,000", "7,250 / 8,250", "514 555 0142"]), ({"amounts", "cell-numbers"}, ["$5,000 / $6,100", "$7,000"], ["7,250 / 8,250", "514 555 0142"]),
    ({"references"}, [], ["$5,000 / $6,100", "$7,000", "514 555 0142"]),
])
def test_amounts_kept_in_a_macro(keep, stays, goes):
    settings = Settings(find_names=False, keep=keep)
    code = "Sub Update()\n" + "".join(f'    MsgBox "{text}"\n' for text in stays + goes) + "End Sub\n"
    data = vba_clean.clean_project(vba.write(vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, code)])), Finder(settings), settings, Report())
    text = vba.read(data).modules[0].code
    assert all(f'"{value}"' in text for value in stays) and not any(f'"{value}"' in text for value in goes)


def test_a_kept_value_right_after_its_label(tmp_path):
    (tmp_path / "in.txt").write_text("Email:paul@quill.example\nAt 10:4500 and Email:anna@quill.example\n")
    out = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", find_names=False, keep_values=["paul@quill.example", "4500"]).output.read_text()
    assert "Email:paul@quill.example" in out and "anna" not in out and "4500" not in out


def test_a_part_of_a_kept_name_inside_a_word_of_a_macro():
    settings = Settings(find_names=False, keep_values=["Boreal Inc."])
    code = 'Sub Update()\n    MsgBox "Boreal Inc. paid"\n    x = "xborealx"\n    x = "myborealtotal"\n    myborealtotal = 2\nEnd Sub\n'
    with pytest.raises(LeakFound):
        vba_clean.clean_project(vba.write(vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, code)])), Finder(settings), settings, Report())


@pytest.mark.parametrize("before", range(9))
def test_a_kept_name_in_a_macro(before):
    """Its core, "Boreal", is known as a name and goes. The packed bytes of the macro hold it wherever the whole name stands."""
    settings = Settings(find_names=False, keep_values=["Boreal Inc."])
    code = f'Sub Update()\n    {"x" * before} = 1\n    MsgBox "Boreal Inc. paid"\n    MsgBox "Quill Inc. paid"\nEnd Sub\n'.replace("\n     = 1", "")
    data = vba_clean.clean_project(vba.write(vba.Project(1252, 1, "VBAProject", "", [], [vba.Module("Module1", vba.MODULE, code)])), Finder(settings), settings, Report())
    text = vba.read(data).modules[0].code
    assert "Boreal Inc." in text and "Quill" not in text


def test_a_kept_name_goes_on_in_the_next_line_of_a_plain_text(tmp_path):
    lines = "We met Quill Demo Inc. today.\nThe offer of Quill Demo\nInc. was good.\nQuill Demo called Boreal Inc. again.\n"
    (tmp_path / "in.txt").write_text(lines)
    out = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", find_names=False, keep_values=["Quill Demo Inc."]).output.read_text()
    assert out == "We met Quill Demo Inc. today.\nThe offer of Quill Demo\nInc. was good.\nCOMPANY_1 called COMPANY_2 again.\n"


def test_amounts_in_texts_leave_the_cells_alone(tmp_path):
    rows = cells(anonymize(budget(tmp_path), tmp_path / "out.xlsx", find_names=False, keep={"amounts"}).output)
    assert "520,000 $" in rows[1][2] and rows[1][1] != 520000 and rows[2][1] != 6200


def test_one_customer_of_a_list_can_stay(tmp_path):
    rows = cells(anonymize(budget(tmp_path), tmp_path / "out.xlsx", find_names=False, keep_values=["Quill Demo", "Phase 2"]).output)
    assert rows[2][0] == "Quill Demo" and rows[2][2] == "Phase 2"
    assert "Boreal" not in str(rows) and "Zentrix" not in str(rows)


def test_on_the_command_line(tmp_path, capsys):
    (tmp_path / "in.txt").write_text(TEXT, encoding="utf-8")
    assert main([str(tmp_path / "in.txt"), "-o", str(tmp_path / "out.txt"), "--no-models", "--keep", "counts", "--keep", "periods", "--keep-value", "Quill Demo Inc."]) == 0
    out = (tmp_path / "out.txt").read_text(encoding="utf-8")
    assert left(out) == {"counts", "periods"} and "Quill Demo Inc." in out and "Paul" not in out
    with pytest.raises(SystemExit):
        main([str(tmp_path / "in.txt"), "--keep", "names"])
    assert "invalid choice" in capsys.readouterr().err


@pytest.mark.parametrize(
    "lines",
    [
        ["Employee number:", "48213", "PIN", "4821"],
        ["Badges returned this week:", "48213", "4821"],
        ["| Name | Badge | Code |", "|---|---|---|", "| Paul | 48213 | 4821 |"],
        ["Name;SIN_NUMBER;PatientID", "Paul;48213;4821"],
    ],
)
def test_the_label_stands_in_the_line_before(tmp_path, lines):
    (tmp_path / "in.txt").write_text("\n".join(lines))
    d = docx.Document()
    for line in lines:
        d.add_paragraph(line)
    d.save(tmp_path / "in.docx")
    for kind in ("txt", "docx"):
        text = reading(anonymize(tmp_path / f"in.{kind}", tmp_path / f"out.{kind}", find_names=False, keep={"numbers", "references"}).output)
        assert "48213" not in text and "4821" not in text


def test_ordinary_lines_after_a_label_stay():
    text = "Clients\nWe wrote 4,500 letters to old and new ones.\nThe office\n12000"
    assert clean(text, keep={"numbers"}) == text


def test_a_day_of_birth_under_its_heading(tmp_path):
    d = docx.Document()
    table = d.add_table(2, 3)
    for i, row in enumerate([["Name", "Date of birth", "Signed"], ["Paul Roy", "1980-03-04", "2024-03-05"]]):
        for j, value in enumerate(row):
            table.cell(i, j).text = value
    d.save(tmp_path / "in.docx")
    done = docx.Document(anonymize(tmp_path / "in.docx", tmp_path / "out.docx", find_names=False, keep={"dates"}).output)
    assert [cell.text for cell in done.tables[0].rows[1].cells][1:] == ["DATE_1", "2024-03-05"]


BIRTHS = [["Name", "Date de naissance", "Signed"], ["Paul Roy", "1980-03-04", "2024-03-05"], ["Eva Roy", "5 juin 1981", "2024-03-06"]]


def test_a_column_of_days_of_birth(tmp_path):
    book = openpyxl.Workbook()
    page = canvas.Canvas(str(tmp_path / "in.pdf"))
    for i, row in enumerate(BIRTHS):
        book.active.append(row)
        for j, value in enumerate(row):
            page.drawString(72 + 150 * j, 700 - 20 * i, value)
    page.save()
    book.save(tmp_path / "in.xlsx")
    (tmp_path / "in.txt").write_text("\n".join("\t".join(row) for row in BIRTHS))
    for kind in ("txt", "pdf", "xlsx"):
        text = reading(anonymize(tmp_path / f"in.{kind}", tmp_path / f"out.{kind}", find_names=False, keep={"dates"}).output)
        assert "1980" not in text and "1981" not in text
        assert "2024-03-05" in text and "2024-03-06" in text


def test_a_form_with_a_day_of_birth(tmp_path):
    page = canvas.Canvas(str(tmp_path / "in.pdf"))
    for i, (label, value) in enumerate([("Born", "March 4, 1980"), ("Signed", "March 5, 2024")]):
        page.drawString(72, 700 - 20 * i, label)
        page.drawString(250, 700 - 20 * i, value)
    page.save()
    text = reading(anonymize(tmp_path / "in.pdf", tmp_path / "out.pdf", find_names=False, keep={"dates"}).output)
    assert "1980" not in text and "March 5, 2024" in text
    assert "1980" not in clean("Date of birth\nMarch 4, 1980", keep={"dates"})


@pytest.mark.parametrize("head", ["Numéro d'assurance sociale", "Social insurance number", "SIN_NUMBER", "Employee_ID", "AccountNumber", "Bank acct"])
@pytest.mark.parametrize("typed", [str, int])
def test_a_column_that_identifies_somebody(tmp_path, head, typed):
    book = openpyxl.Workbook()
    for row in [["Name", head, "Payroll"], ["Paul Roy", typed(130692544), 72000], ["Eva Roy", typed(48213), 73000]]:
        book.active.append(row)
    book.save(tmp_path / "in.xlsx")
    text = reading(anonymize(tmp_path / "in.xlsx", tmp_path / "out.xlsx", find_names=False, keep={"cell-numbers"}).output)
    assert "130692544" not in text and "48213" not in text
    assert "72000" in text and "73000" in text


def test_two_heads_over_a_price_in_a_pdf(tmp_path):
    """"per unit" is no reason to forget "Price"."""
    page = canvas.Canvas(str(tmp_path / "in.pdf"))
    for i, row in enumerate([["Item", "Price"], ["", "per unit"], ["Boxes", "85"], ["Tins", "12.75"]]):
        for j, value in enumerate(row):
            page.drawString(72 + 150 * j, 700 - 18 * i, value)
    page.save()
    text = reading(anonymize(tmp_path / "in.pdf", tmp_path / "out.pdf", find_names=False).output)
    assert "85" not in text and "12.75" not in text


def test_a_code_under_its_heading_stays(tmp_path):
    d = docx.Document()
    table = d.add_table(2, 2)
    for i, row in enumerate([["Contract no.", "Badge"], ["C-2024-311", "B-2024-311"]]):
        for j, value in enumerate(row):
            table.cell(i, j).text = value
    d.save(tmp_path / "in.docx")
    done = docx.Document(anonymize(tmp_path / "in.docx", tmp_path / "out.docx", find_names=False, keep={"references"}).output)
    text = " ".join(cell.text for row in done.tables[0].rows for cell in row.cells)
    assert "C-2024-311" in text and "B-2024-311" not in text


def test_the_report_counts_courses_that_stay(tmp_path):
    (tmp_path / "in.txt").write_text("Le cours DRT 1234 est offert.")
    report = anonymize(tmp_path / "in.txt", tmp_path / "out.txt", find_names=False, keep={"courses"}).report.as_text()
    assert "none found" not in report


def test_many_lines_with_a_kept_value_are_quick():
    finder = Finder(Settings(find_names=False, keep_values=["Phase 2"]))
    text = "Phase 2 is ready.\nPhase\n2 is next.\n" * 20_000
    start = time.perf_counter()
    assert len(_lines(text, finder)) == 40_000
    assert time.perf_counter() - start < 5


def test_one_very_long_line_is_quick():
    text = "We wrote 45,000 letters in 2024 and 12 of 300 came back. " * 700
    start = time.perf_counter()
    clean(text, keep={"numbers"})
    assert time.perf_counter() - start < 20
