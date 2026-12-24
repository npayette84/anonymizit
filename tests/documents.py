"""The fixed set of test documents in tests/documents: at least one of each type, all invented.

    python tests/documents.py make      write the documents again (only needed for new ones)
    python tests/documents.py accept    store today's results as the expected ones, then read the difference in git

Each document has one entry in documents.json: what is hidden in it, what has to stay, and what was
missed when it was last accepted. The readable results sit in documents/expected. test_documents.py compares.
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import tempfile
import warnings
from pathlib import Path

HERE = Path(__file__).parent
FOLDER = HERE / "documents"
LIST = FOLDER / "documents.json"
EXPECTED = FOLDER / "expected"
VIDEO = {".mp4", ".mov", ".mkv", ".webm", ".avi"}
READ_BY_EYE = {".png", ".jpg", ".tif"}  # and scans: read back with OCR, so their text is not compared letter by letter

sys.path[:0] = [str(HERE), str(HERE.parent / "src")]

PLAIN = {
    "en": """How to book a meeting room

Please choose a room that fits the size of your group. Close the windows and switch off the lights when you leave.

If the screen does not work, try another cable first. Then ask the help desk.

Food is allowed in the kitchen, but not in the meeting rooms.
""",
    "fr": """Comment réserver une salle

Veuillez choisir une salle qui convient à la taille du groupe. Fermez les fenêtres et éteignez les lumières en partant.

Si l'écran ne fonctionne pas, essayez d'abord un autre câble. Demandez ensuite de l'aide au bureau.

La nourriture est permise dans la cuisine, mais pas dans les salles.
""",
}


def entries() -> list[dict]:
    return json.loads(LIST.read_text(encoding="utf-8")) if LIST.exists() else []


def is_scan(name: str) -> bool:
    return name.startswith("scan") or Path(name).suffix in READ_BY_EYE


def result_name(name: str) -> str:
    path = Path(name)
    return path.stem + "-result" + (".mp4" if path.suffix in VIDEO else path.suffix)


def process(entry: dict, folder: Path):
    """Anonymize one document of the set, always in the same way."""
    from anonymizit import anonymize

    warnings.filterwarnings("ignore")
    extra = {"logos": [str(FOLDER / entry["logo"])]} if entry.get("logo") else {}
    return anonymize(FOLDER / entry["file"], folder / result_name(entry["file"]), known_names=entry["known"], **extra)


# --- looking at a result --------------------------------------------------------------------------


def text_of(entry: dict, result: Path) -> str:
    """What a reader of the result sees, for people to compare."""
    from reading import grid, read_all, visible

    text = grid(result) if result.suffix == ".xlsx" else visible(result) if result.suffix in {".docx", ".pptx"} else read_all(result)
    return "\n".join(line for line in (re.sub(r"[ \t\r]+", " ", line).strip() for line in text.splitlines()) if line) + "\n"


def missed(entry: dict, result: Path) -> dict:
    """What can still be found. For a video, how many times each thing shows in a frame."""
    from reading import flat, frames, read_all, showing

    if result.suffix != ".mp4":
        after = flat(read_all(result))
        left = [value for _, value in entry["hidden"] if re.search(r"(?<!\w)" + re.escape(flat(value)) + r"(?!\w)", after)]
        if is_scan(entry["file"]):  # a reader of pictures often drops the space: "TidewaterMarine"
            after = after.replace(" ", "")
            left += [value for _, value in entry["hidden"] if len(value) > 7 and flat(value).replace(" ", "") in after]
        return {value: 1 for value in left}
    out: dict[str, int] = {}
    for number, (before, after) in enumerate(zip(frames(FOLDER / entry["file"]), frames(result), strict=True)):
        for what, *box in entry["places"].get(str(number), ()):
            if showing(before, after, box) > 0.2:
                out[what] = out.get(what, 0) + 1
    return out


def altered(entry: dict, result: Path) -> list[str]:
    """Ordinary sentences that did not come through whole."""
    from reading import flat

    text = flat(text_of(entry, result))
    return sorted({line for line in entry["stays"] if flat(line).rstrip(".") not in text})


def changed(entry: dict, result: Path) -> float:
    """The part of a picture, scan or video that looks different now."""
    import numpy as np

    from reading import frames

    if result.suffix == ".mp4":
        pairs = zip(frames(FOLDER / entry["file"]), frames(result), strict=True)
    else:
        pairs = zip(_pages(FOLDER / entry["file"]), _pages(result), strict=True)
    # A page can come out a pixel wider.
    return round(float(np.mean([(np.abs(a[: len(b), : b.shape[1]].astype(int) - b[: len(a), : a.shape[1]]).max(axis=2) > 60).mean() for a, b in pairs])), 4)


def _pages(path: Path):
    import numpy as np
    from PIL import Image, ImageOps, ImageSequence

    if path.suffix == ".pdf":
        import pypdfium2

        return [np.asarray(page.render(scale=1).to_pil().convert("RGB")) for page in pypdfium2.PdfDocument(path)]
    with Image.open(path) as image:
        return [np.asarray(ImageOps.exif_transpose(page).convert("RGB")) for page in ImageSequence.Iterator(image)]


# --- making them ----------------------------------------------------------------------------------


def _entry(name: str, known: list[str], hidden, stays) -> dict:
    return {"file": name, "known": known, "hidden": [list(v) for v in dict.fromkeys(map(tuple, hidden))], "stays": stays, "missed": {}}


def _written(folder: Path) -> list[dict]:
    """Documents from the corpus: a name, the kind and the seed. The seeds give both languages."""
    import corpus

    out = []
    for name, kind, seed in (
        ("contract-1.docx", "docx", 0), ("contract-2.docx", "docx", 1), ("contract-3.docx", "docx", 2),
        ("slides-1.pptx", "pptx", 0), ("slides-2.pptx", "pptx", 1),
        ("report-1.pdf", "pdf", 0), ("report-2.pdf", "pdf", 1), ("report-3.pdf", "pdf", 3),
        ("scan-1.pdf", "scan", 0), ("scan-2.pdf", "scan", 1), ("page.png", "png", 2),
    ):
        with tempfile.TemporaryDirectory() as place:
            made = corpus.make(kind, seed, "unseen", Path(place))
            shutil.copyfile(made.path, folder / name)
        out.append(_entry(name, [made.company], made.values, made.plain))
    return out


def _pictures(folder: Path) -> list[dict]:
    import corpus
    from PIL import Image

    writer = corpus.Writer(5, "unseen")
    exif = Image.Exif()
    exif[0x010F], exif[0x013B] = "Camera of Odile", "Odile Vasseur"
    exif.get_ifd(0x8825).update({1: "N", 2: (45.0, 30.0, 6.0), 3: "W", 4: (73.0, 34.0, 2.0)})
    corpus._page(writer).save(folder / "photo.jpg", quality=85, exif=exif)
    out = [_entry("photo.jpg", [writer.company], [*writer.values, ("person", "Odile Vasseur")], writer.plain)]
    writer = corpus.Writer(6, "unseen")
    pages = [corpus._page(writer).convert("L") for _ in range(2)]
    pages[0].save(folder / "fax.tif", save_all=True, append_images=pages[1:], compression="tiff_lzw")
    return [*out, _entry("fax.tif", [writer.company], writer.values, writer.plain)]


def _texts(folder: Path) -> list[dict]:
    import corpus
    import docx

    out = []
    for name, seed in (("notes-1.txt", 7), ("notes-2.md", 8)):
        writer = corpus.Writer(seed, "unseen")
        lines = writer.lines(8)
        text = "\n\n".join(lines) if name.endswith(".txt") else f"# {writer.hidden('company')}\n\n" + "\n".join(f"- {line}" for line in lines)
        (folder / name).write_text(text + "\n", encoding="utf-8")
        out.append(_entry(name, [writer.company], writer.values, writer.plain))
    # Nothing to hide in these: they have to come out as they went in.
    for lang, text in PLAIN.items():
        (folder / f"plain-{lang}.txt").write_text(text, encoding="utf-8")
        page = docx.Document()
        for line in filter(None, text.splitlines()):
            page.add_paragraph(line)
        page.save(folder / f"plain-{lang}.docx")
        lines = [line for line in text.splitlines() if line]
        out += [_entry(f"plain-{lang}.txt", [], [], lines), _entry(f"plain-{lang}.docx", [], [], lines)]
    return out


def _workbooks(folder: Path) -> list[dict]:
    """The even seeds are in English and the odd ones in French."""
    import workbooks

    out = []
    for kind, seed in (("budget", 0), ("ledger", 1), ("staff", 0), ("quote", 1), ("projects", 1), ("months", 0)):
        made = workbooks.make(kind, seed, folder)
        name = f"{kind}-{seed}.xlsx"
        out.append(_entry(name, [made.company], [("text", value) for value in made.hidden], made.stays))
    return out


def _videos(folder: Path) -> list[dict]:
    import films
    import heads
    import numpy as np

    out = []
    for name, maker, seed, seconds in (("walk.mp4", films.walk, 31, 2), ("call.mp4", films.call, 32, 1.2), ("desk.mp4", films.desk, 33, 2.4)):
        film = maker(folder, seed, seconds)
        film.path.rename(folder / name)
        places: dict[str, list] = {}
        for what, found in (("face", film.faces), ("logo", film.logos)):
            for number, boxes in found.items():
                places.setdefault(str(number), []).extend([what, *(int(v) for v in box)] for box in boxes)
        for number, boxes in film.text.items():
            places.setdefault(str(number), []).extend([value, *(int(v) for v in box)] for box, value in boxes)
        entry = _entry(name, film.known, [], [])
        if film.logo:
            film.logo.rename(folder / "logo.png")
            entry["logo"] = "logo.png"
        out.append({**entry, "places": places})
    for name in ("clip.mov", "clip.mkv", "clip.webm", "clip.avi"):
        places = {}

        def pictures(places=places):
            for n in range(12):
                pixels = np.full((240, 320, 3), (150, 140, 120), np.uint8)
                places[str(n)] = [["face", *(int(v) for v in heads.paste(pixels, 7, 120 + 4 * n, 115, 150))]]
                yield pixels

        films.write(folder / name, pictures(), (320, 240), 12 / films.RATE)
        out.append({**_entry(name, [], [], []), "places": places})
    return out


def make() -> None:
    FOLDER.mkdir(exist_ok=True)
    _save([*_written(FOLDER), *_pictures(FOLDER), *_texts(FOLDER), *_workbooks(FOLDER), *_videos(FOLDER)])


def _save(rows: list[dict]) -> None:
    """One line for each entry, so git shows which document changed."""
    LIST.write_text("[\n" + ",\n".join(json.dumps(row, ensure_ascii=False, separators=(",", ":")) for row in rows) + "\n]\n", encoding="utf-8")


def accept(folder: Path) -> None:
    EXPECTED.mkdir(exist_ok=True)
    rows = entries()
    for entry in rows:
        name = entry["file"]
        result = process(entry, folder)
        entry["replaced"] = dict(sorted((+result.report.replaced).items()))
        entry["missed"] = missed(entry, result.output)
        if Path(name).suffix in VIDEO or is_scan(name):
            entry["changed"] = changed(entry, result.output)
        else:
            entry["altered"] = altered(entry, result.output)
            (EXPECTED / f"{name}.txt").write_text(text_of(entry, result.output), encoding="utf-8")
        print(name, "replaced", sum(entry["replaced"].values()), "missed", entry["missed"] or "nothing", "altered", entry.get("altered") or "nothing", flush=True)
    _save(rows)


if __name__ == "__main__":
    if sys.argv[1:] == ["make"]:
        make()
    elif sys.argv[1:] == ["accept"]:
        with tempfile.TemporaryDirectory() as folder:
            accept(Path(folder))
    elif len(sys.argv) == 3 and sys.argv[1] == "results":  # for the test that runs everything a second time
        for entry in entries():
            process(entry, Path(sys.argv[2]))
    else:
        sys.exit(__doc__)
