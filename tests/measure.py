"""How much is missed? Run: python tests/measure.py unseen 20

It reads the results with reading.py, not with anonymizit's own check.
"""

from __future__ import annotations

import os
import re
import sys
import tempfile
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

sys.path[:0] = [str(Path(__file__).parent), str(Path(__file__).parent.parent / "src")]

if __name__ == "__main__":  # one thread each, four at a time
    os.environ.setdefault("ANONYMIZIT_THREADS", "1")
    os.environ.setdefault("OMP_NUM_THREADS", "1")

import corpus  # noqa: E402
from reading import flat, read_all, visible  # noqa: E402


def one(job) -> tuple[str, Counter, Counter, list, int, int]:
    import warnings

    warnings.filterwarnings("ignore")
    from anonymizit import anonymize

    kind, seed, which, listed = job
    planted, missed, examples = Counter(), Counter(), []
    with tempfile.TemporaryDirectory() as folder:
        folder = Path(folder)
        item = corpus.make(kind, seed, which, folder)
        output = folder / f"{kind}-out{item.path.suffix}"
        try:
            result = anonymize(item.path, output, known_names=[item.company] if listed else [], review_folder=folder / "review")
        except Exception as error:
            return kind, planted, Counter({"FAILED": 1}), [f"{item.path.name}: {type(error).__name__}: {error}"], 0, 0
        if kind == "pdf":
            examples += [f"{item.path.name}: {x}" for x in result.report.limits if "is now a picture" in x]
        after = flat(read_all(output))
        listing = folder / "review" / "possible-names.txt"
        flagged = flat(listing.read_text(encoding="utf-8")) if listing.exists() else ""
        for name, value in item.values:
            planted[name] += 1
            if re.search(r"(?<!\w)" + re.escape(flat(value)) + r"(?!\w)", after):
                missed[name] += 1
                shown = name in {"person", "company", "city"} and flat(value) in flagged
                examples.append(f"{item.path.name}: {name} {value!r}{' (listed for review)' if shown else ''}")
        # Pieces: a year or a number that stayed although the whole value is gone.
        seen = " ".join(re.sub(r"\b[A-Z_]+_\d+\b", " ", visible(output)).split())
        for piece in {p for _, v in item.values for p in re.findall(r"\d{4,}|\d{1,3}(?:[ ,]\d{3})+", v)}:
            if re.search(rf"(?<![\w.]){re.escape(piece)}(?!\w)", seen) and not any(flat(v) in after and piece in v for _, v in item.values):
                missed["piece"] += 1
                examples.append(f"{item.path.name}: piece {piece!r}")
        kept = sum(flat(line).rstrip(".") in after for line in item.plain) if kind not in {"scan", "png"} else 0
        lines = len(item.plain) if kind not in {"scan", "png"} else 0
    return kind, planted, missed, examples, kept, lines


def main() -> None:
    which, count = sys.argv[1], int(sys.argv[2])
    listed = "--no-list" not in sys.argv
    kinds = [a for a in sys.argv[3:] if a in corpus.MAKERS] or list(corpus.MAKERS)
    start = next((int(a.split("=")[1]) for a in sys.argv if a.startswith("--from=")), 0)
    jobs = [(k, s, which, listed) for s in range(start, start + count) for k in kinds]
    planted, missed, by_kind, dirty, kept, lines = Counter(), Counter(), Counter(), 0, 0, 0
    examples = []
    with ProcessPoolExecutor(4) as pool:
        for kind, p, m, e, k, n in pool.map(one, jobs):
            planted += p
            missed += m
            by_kind[kind] += bool(m)
            dirty += bool(m)
            examples += e
            kept, lines = kept + k, lines + n
    print(f"{which}, customer {'listed' if listed else 'not listed'}: {len(jobs)} files, {len(jobs) - dirty} with nothing missed")
    print(f"values: {sum(planted.values())} planted, {sum(missed.values())} missed", dict(missed))
    print("files with a miss, by kind:", dict(+by_kind))
    print(f"ordinary sentences left untouched: {kept} of {lines}")
    print("\n".join(examples))


if __name__ == "__main__":
    main()
