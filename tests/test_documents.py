"""The fixed documents: is everything hidden that has to be, does the rest stay, and is the result the same as before?

When a change makes a result different on purpose, run `python tests/documents.py accept` and read the
difference in git before you commit it.
"""

from __future__ import annotations

import hashlib
import os
import subprocess
import sys
from pathlib import Path

import documents
import pytest

from anonymizit import ocr
from anonymizit.finders import gliner, names

pytestmark = [
    pytest.mark.skipif(not (names.available() and gliner.available() and ocr.available()), reason="needs anonymizit[names,titles,ocr,video], the language models and python -m anonymizit.download"),
]
ENTRIES = documents.entries()
IDS = [entry["file"] for entry in ENTRIES]
TEXTS = [entry for entry in ENTRIES if Path(entry["file"]).suffix not in documents.VIDEO and not documents.is_scan(entry["file"])]
LOOKS = [entry for entry in ENTRIES if entry not in TEXTS]


@pytest.fixture(scope="session")
def results(tmp_path_factory):
    """Each document is anonymized once, when the first test asks for it."""
    folder, done = tmp_path_factory.mktemp("results"), {}

    def get(entry):
        if entry["file"] not in done:
            done[entry["file"]] = documents.process(entry, folder)
        return done[entry["file"]]

    return get


@pytest.fixture(scope="session")
def second_run(tmp_path_factory):
    """Everything again in another process, with another order for Python's sets and, on Linux, other leftovers in memory."""
    folder = tmp_path_factory.mktemp("again")
    subprocess.run([sys.executable, "-W", "ignore", documents.__file__, "results", str(folder)], check=True, env={**os.environ, "PYTHONHASHSEED": "7", "MALLOC_PERTURB_": "1"})
    return folder


def test_the_set_covers_every_type():
    from anonymizit.pipeline import VIDEOS

    have = {Path(name).suffix for name in IDS}
    # .jpeg, .tiff, .m4v, .bmp and .webp go through the same code as a type that is here.
    assert have >= {".docx", ".pptx", ".xlsx", ".pdf", ".png", ".jpg", ".tif", ".txt", ".md"} | (VIDEOS - {".m4v"})


@pytest.mark.parametrize("entry", ENTRIES, ids=IDS)
def test_nothing_more_is_missed(entry, results):
    now = documents.missed(entry, results(entry).output)
    worse = {what: count for what, count in now.items() if count > entry["missed"].get(what, 0)}
    assert not worse, f"still there in {entry['file']}: {worse}"


def test_a_photo_does_not_say_where_it_was_taken(results):
    from PIL import Image

    entry = next(e for e in ENTRIES if e["file"] == "photo.jpg")
    assert Image.open(documents.FOLDER / "photo.jpg").getexif().get_ifd(0x8825)
    exif = Image.open(results(entry).output).getexif()
    assert not dict(exif) and not exif.get_ifd(0x8825)


@pytest.mark.parametrize("entry", TEXTS, ids=[e["file"] for e in TEXTS])
def test_the_text_is_what_was_accepted(entry, results):
    result = results(entry)
    text = documents.text_of(entry, result.output)
    assert text == (documents.EXPECTED / f"{entry['file']}.txt").read_text(encoding="utf-8")
    assert dict(sorted((+result.report.replaced).items())) == entry["replaced"]


@pytest.mark.parametrize("entry", TEXTS, ids=[e["file"] for e in TEXTS])
def test_ordinary_sentences_stay(entry, results):
    assert set(documents.altered(entry, results(entry).output)) <= set(entry["altered"])


@pytest.mark.parametrize("entry", LOOKS, ids=[e["file"] for e in LOOKS])
def test_no_more_of_the_picture_is_covered(entry, results):
    part = documents.changed(entry, results(entry).output)
    assert abs(part - entry["changed"]) <= max(0.002, entry["changed"] * 0.15)


@pytest.mark.parametrize("entry", ENTRIES, ids=IDS)
def test_a_second_run_gives_the_same_file(entry, results, second_run):
    first, second = results(entry).output, second_run / documents.result_name(entry["file"])
    assert hashlib.sha256(first.read_bytes()).digest() == hashlib.sha256(second.read_bytes()).digest()
