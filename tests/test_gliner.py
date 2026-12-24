"""The GLiNER model: what it adds to the rules, what it must leave alone, and how it is fetched."""

import hashlib

import pytest

from anonymizit import Settings, anonymize, download
from anonymizit.errors import AnonymizitError
from anonymizit.finders import Block, Finder, gliner

model = pytest.mark.skipif(not gliner.available(), reason="needs anonymizit[titles] and python -m anonymizit.download")


def clean(text, **settings):
    finder = Finder(Settings(**settings))
    finder.learn([Block(text)])
    return finder.clean(text)


@model
@pytest.mark.parametrize("text, value", [
    ("Ask the customer success manager for the signed copy.", "success manager"),
    ("Only the document controller can open the archive.", "document controller"),
    ("Demandez la copie signée à l'experte en sinistres.", "experte en sinistres"),
    ("I spoke with Clear Path Legal yesterday and they accept.", "Clear Path"),
    ("La facture de La Bonne Table est arrivée hier.", "Bonne Table"),
])
def test_what_the_rules_miss(text, value):
    assert value not in clean(text)


@model
@pytest.mark.parametrize("text", [
    "Visitors sign in at the front desk and wear a badge.",
    "You may keep a copy of this letter.",
    "We hired nobody last spring.",
    "Quality control rejected two batches.",
    "Sales training is offered twice a year.",
    "The Supplier keeps a copy of every drawing.",
    "L'Acheteur inspecte les biens à leur arrivée.",
    "Le Licencié ne peut pas copier le logiciel.",
    "Le service à la clientèle est ouvert en semaine seulement.",
])
def test_ordinary_sentences_stay(text):
    assert clean(text) == text


@model
def test_two_companies_get_two_labels():
    assert "COMPANY_1, COMPANY_2 and the PLACE_1" in clean("Les Fermes Valmont, Hudson & Pike Architects and the City of Sherbrooke share the cost.")


@model
def test_job_titles_stay_with_keep_details():
    text = "Ask the customer success manager for the signed copy."
    assert clean(text, hide_details=False) == text


@model
def test_a_long_text_is_read_to_its_end():
    text = "The work goes on as planned and nothing else is new. " * 80 + "Ask the customer success manager."
    assert "success manager" not in clean(text)


@model
def test_the_answer_does_not_depend_on_the_other_texts():
    texts = ["Our chief pilot decides on Monday.", "Nothing new.", "I spoke with Clear Path Legal yesterday and they accept. " * 6]
    together = gliner.read(texts)
    assert together == {text: gliner.read([text])[text] for text in texts}


@model
def test_a_word_without_end():
    """A picture written as text, in one line of 8,000 letters. It once took all the memory."""
    texts = ["A" * 8000, "Only the document controller can open the archive. ![](data:image/png;base64," + "iVBORw0KGgo" * 500 + ")"]
    parts = [part for text in texts for part in gliner._parts(text)]
    assert len(parts) == 1 and parts[0][1] < 30
    found = gliner.read(texts)
    assert [span.value for span in found[texts[1]] if span.kind == "JOB_TITLE"] == ["document controller"]


def test_long_parts_go_in_small_groups():
    parts = [("", [], pieces) for pieces in [380, 20, 380, 20, 380] + [5] * 40]
    groups = list(gliner._groups(parts))
    assert sum(len(group) for group in groups) == len(parts)
    assert all(len(group) <= gliner.AT_ONCE and len(group) * max(part[2] for part in group) ** 2 <= gliner.ROOM for group in groups)


@model
@pytest.mark.parametrize("text, value", [
    ("We buy tape from 3M every month.", "3M"),
    ("The head of planning resigned.", "planning"),
    ("jane tremblay from the bank said no", "tremblay"),
])
def test_names_in_other_shapes(text, value):
    assert value not in clean(text)


@model
def test_a_name_inside_a_title_is_known_elsewhere():
    lines = ["Le directeur de La Bonne Table a signé.", "BONNE TABLE est ouverte."]
    finder = Finder(Settings())
    finder.learn([Block(line) for line in lines])
    assert "BONNE TABLE" not in finder.clean(lines[1])


@model
@pytest.mark.parametrize("text, name", [
    ("gérant de magasin chez Brindleway et Traiteur Mille-Feuilles, Gordon McAllister a signé.", "Brindleway"),
    ("Wilhelmina Achterberg, BlueKiln, Marrowstone / Matane", "Marrowstone"),
])
def test_two_names_in_one_answer_are_known_elsewhere(text, name):
    """The rules alone knew each of them, so the file name below was clean before GLiNER came."""
    finder = Finder(Settings())
    file = f"scans/{name}/page1.pdf"
    finder.learn([Block(text), Block(file)])
    assert name not in finder.clean(file)
    assert name not in finder.clean(text)


@model
def test_lines_of_long_codes_are_not_read_again_and_again():
    codes = [f"{i:08x}-52aa-4c1e-9b7d-0123456789ab" for i in range(300)]
    parts = gliner._parts(" ".join(codes))
    assert sum(len(words) for words, _ in parts) < 1.5 * len(codes)


@model
def test_short_names_in_a_workbook_stay():
    finder = Finder(Settings())
    assert finder.spans("Maintenance crew", aside=True) == []


@model
def test_a_wrong_number_of_threads_is_said(monkeypatch):
    monkeypatch.setenv("ANONYMIZIT_THREADS", "four")
    gliner._model.cache_clear()
    with pytest.raises(AnonymizitError, match="ANONYMIZIT_THREADS"):
        gliner._model()


@model
def test_a_name_in_capitals_does_not_stop_the_file(tmp_path):
    source = tmp_path / "in.txt"
    source.write_text("Peakwise beat Brumeline on price in Guelph.\nRE: PEAKWISE\nsee also peakwise below\n", encoding="utf-8")
    out = anonymize(source, tmp_path / "out.txt").output.read_text(encoding="utf-8")
    assert "Peakwise" not in out and "PEAKWISE" not in out


def test_odd_texts():
    if gliner.available():
        assert gliner.read(["", " ", "…", "\n"]) == {"": [], " ": [], "…": [], "\n": []}


def test_no_models_means_no_model_at_all():
    assert not Finder(Settings(find_names=False)).uses_gliner


@pytest.mark.parametrize("spacy, model_there, details, said", [
    (False, False, True, "Names and job titles nobody listed"),
    (False, True, True, "without the language models"),
    (True, False, True, "unusual job titles and company names"),
    (True, False, False, "unusual company names"),
    (True, True, True, ""),
])
def test_the_report_says_what_was_not_there(tmp_path, spacy, model_there, details, said):
    source = tmp_path / "in.txt"
    source.write_text("Nothing new.", encoding="utf-8")
    finder = Finder(Settings(find_names=False, hide_details=details))
    finder.learn([Block("Nothing new.")])
    finder.uses_models, finder.uses_gliner = spacy, model_there
    limits = anonymize(source, tmp_path / "out.txt", finder=finder).report.limits
    assert said in " ".join(limits) and len(limits) == bool(said)


def test_no_home_folder_is_no_error(monkeypatch):
    def nowhere():
        raise RuntimeError("Could not determine home directory.")

    monkeypatch.delenv("ANONYMIZIT_MODELS", raising=False)
    monkeypatch.setattr(download.Path, "home", nowhere)
    assert not download.ready()
    assert download.main() == 1


@pytest.fixture
def shop(tmp_path, monkeypatch):
    """A small file in place of the model, and a folder in place of the internet."""
    (tmp_path / "shop").mkdir()
    (tmp_path / "shop" / "a.bin").write_bytes(b"model")
    monkeypatch.setenv("ANONYMIZIT_MODELS", str(tmp_path / "models"))
    monkeypatch.setattr(download, "SOURCE", (tmp_path / "shop").as_uri() + "/")
    monkeypatch.setattr(download, "FILES", {"a": ("a.bin", 5, hashlib.sha256(b"model").hexdigest())})
    return tmp_path


def test_download(shop, capsys):
    assert not download.ready()
    assert download.main() == 0
    assert download.ready() and (download.folder() / "a").read_bytes() == b"model"
    (download.folder() / "a").write_bytes(b"other")  # as long as the right one
    assert download.main() == 0 and (download.folder() / "a").read_bytes() == b"model"
    (shop / "shop" / "a.bin").unlink()
    assert download.main() == 0  # it is there and whole, so nothing is fetched


def test_a_wrong_file_is_thrown_away(shop, capsys):
    (shop / "shop" / "a.bin").write_bytes(b"wrong")
    assert download.main() == 1
    assert "thrown away" in capsys.readouterr().err
    assert not download.ready() and not list(download.folder().iterdir())
    with pytest.raises(AnonymizitError):
        download._get("a")
