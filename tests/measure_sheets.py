"""What goes wrong in workbooks? Run: python tests/measure_sheets.py 10

LibreOffice works out both files on its own, so a mistake in anonymizit's arithmetic does not hide itself.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import warnings
import zipfile
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

sys.path[:0] = [str(Path(__file__).parent), str(Path(__file__).parent.parent / "src")]

if __name__ == "__main__":  # one thread each, four at a time
    os.environ.setdefault("OMP_NUM_THREADS", "1")

import openpyxl  # noqa: E402
import workbooks  # noqa: E402
from reading import flat, read_all  # noqa: E402

warnings.filterwarnings("ignore")


def _without_results(file: Path, folder: Path) -> Path:
    """LibreOffice trusts the results saved in a file. Without them it has to work everything out."""
    folder.mkdir(parents=True, exist_ok=True)
    bare = folder / file.name
    with zipfile.ZipFile(file) as old, zipfile.ZipFile(bare, "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            if name.startswith("xl/worksheets/sheet"):
                data = re.sub(rb"<c\b[^>]*>\s*<f\b(?:[^>]*/>|.*?</f>)\s*<v>[^<]*</v>", lambda m: re.sub(rb"<v>[^<]*</v>$", b"", re.sub(rb"^(<c\b[^>]*?) t=\"\w+\"", rb"\1", m[0])), data, flags=re.S)
            new.writestr(name, data)
    return bare


def worked_out(files: list[Path], folder: Path) -> dict[Path, openpyxl.Workbook]:
    """What LibreOffice shows in each file."""
    out = folder / "worked-out"
    asked = files
    files = [_without_results(file, folder / f"bare-{i}") for i, file in enumerate(files)]
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out), *map(str, files)], check=True, capture_output=True, timeout=600)
    return {file: openpyxl.load_workbook(out / file.name, data_only=True) for file in asked}


def compare(made: workbooks.Made, result: Path, before, after) -> list[str]:
    """Everything that is wrong with a result, in words."""
    wrong = []
    text = flat(read_all(result))
    for value in made.hidden:
        if re.search(r"(?<!\w)" + re.escape(flat(value)) + r"(?!\w)", text):
            wrong.append(f"name: {value}")
    source, target, shown = openpyxl.load_workbook(made.path), openpyxl.load_workbook(result), openpyxl.load_workbook(result, data_only=True)
    words = " ".join(str(c.value) for sheet in target for row in sheet.iter_rows() for c in row if isinstance(c.value, str))
    wrong += [f"word: {word}" for word in made.stays if word not in words]
    for number, sheet in enumerate(source.worksheets):
        other = target.worksheets[number]
        for row in sheet.iter_rows():
            for cell in row:
                old, new = cell.value, other[cell.coordinate].value
                place = f"{sheet.title}!{cell.coordinate}"
                if isinstance(old, str) and old.startswith("="):
                    if not (isinstance(new, str) and new.startswith("=") and _bones(old) == _bones(new)):
                        wrong.append(f"formula: {place} {old} is now {new}")
                    saved, real = shown.worksheets[number][cell.coordinate].value, after.worksheets[number][cell.coordinate].value
                    if not _same(saved, real):
                        wrong.append(f"saved result: {place} {saved!r}, LibreOffice says {real!r}")
                elif isinstance(old, int | float) and not isinstance(old, bool) and old == new and abs(old) > 1 and cell.number_format.find("%") < 0 and cell.column_letter not in made.quantities:
                    wrong.append(f"number: {place}")
                if cell.number_format != other[cell.coordinate].number_format:
                    wrong.append(f"format: {place}")
    for kind, places, stay in (("gap", made.gaps, True), ("result", made.results, False)):
        for number, place in places:
            a, b = before.worksheets[int(number)][place].value, after.worksheets[int(number)][place].value
            if not isinstance(a, int | float) or not isinstance(b, int | float) or _same(a, b) != stay:
                wrong.append(f"{kind}: {place} on sheet {number}, {a!r} is now {b!r}")
    return wrong


def _bones(formula: str) -> str:
    """A formula without its words, so that only the logic is compared."""
    formula = re.sub(r"'(?:[^']|'')+'!|[^\W\d]\w*!", "S!", formula)
    formula = re.sub(r"\"[^\"]*\"", '""', formula)
    formula = re.sub(r"[^\W\d]\w*\[[^\]]*\]", "T[]", formula)
    return re.sub(r"\b[^\W\d]\w*_(?:Total|\d+)\b", "N", formula)


def _same(a: object, b: object) -> bool:
    if isinstance(a, int | float) and isinstance(b, int | float):
        return abs(a - b) <= max(1e-6, 1e-9 * abs(a))
    return a == b or {a, b} <= {None, "", 0}


def one(job: tuple[str, int, str]) -> tuple:
    from anonymizit import anonymize

    warnings.filterwarnings("ignore")
    kind, seed, folder = job
    made = workbooks.make(kind, seed, Path(folder))
    result = Path(folder) / f"{kind}-{seed}-out.xlsx"
    try:
        anonymize(made.path, result, known_names=[made.company])
    except Exception as error:
        return made, None, f"{made.path.name}: {type(error).__name__}: {error}"
    return made, result, ""


def main() -> None:
    count, start = int(sys.argv[1]), next((int(a.split("=")[1]) for a in sys.argv if a.startswith("--from=")), 0)
    total, wrong, dirty = Counter(), [], 0
    with tempfile.TemporaryDirectory() as folder:
        folder = Path(folder)
        with ProcessPoolExecutor(4) as pool:
            done = list(pool.map(one, [(kind, seed, str(folder)) for seed in range(start, start + count) for kind in workbooks.KINDS]))
        wrong += [error for _, _, error in done if error]
        jobs = [(made, result) for made, result, _ in done if result]
        shown = worked_out([path for made, result in jobs for path in (made.path, result)], folder)
        for made, result in jobs:
            found = compare(made, result, shown[made.path], shown[result])
            total.update(names=len(made.hidden), gaps=len(made.gaps), results=len(made.results), files=1)
            dirty += bool(found)
            wrong += [f"{made.path.name}: {line}" for line in found]
    print(dict(total), "files with something wrong:", dirty)
    print(Counter(line.split(": ")[1] for line in wrong))
    print("\n".join(wrong[:80]))


if __name__ == "__main__":
    main()
