"""How much is missed in films? Run: python tests/measure_video.py 0 4

It compares the original and the result pixel by pixel at every planted face, name and logo, in every
frame, so it does not lean on the finders it tests.
"""

from __future__ import annotations

import os
import sys
import tempfile
import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

sys.path[:0] = [str(Path(__file__).parent), str(Path(__file__).parent.parent / "src")]
os.environ.setdefault("ANONYMIZIT_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

import cv2  # noqa: E402
import numpy as np  # noqa: E402

cv2.setNumThreads(1)
import films  # noqa: E402

SECONDS = 4


def frames(path: Path):
    import av

    with av.open(str(path)) as film:
        for frame in film.decode(video=0):
            yield frame.to_ndarray(format="bgr24")


def showing(before: np.ndarray, after: np.ndarray, box) -> float:
    """The part of the fine detail in a box that is still there. Flat parts tell nothing and do not count."""
    x0, y0, x1, y1 = (int(v) for v in box)
    a, b = (cv2.cvtColor(p[y0:y1, x0:x1], cv2.COLOR_BGR2GRAY).astype(np.float32) if y1 - y0 > 3 and x1 - x0 > 3 else None for p in (before, after))
    if a is None:
        return 0.0
    soft = max(1.0, min(a.shape) / 6)
    a, b = (p - cv2.GaussianBlur(p, (0, 0), soft) for p in (a, b))
    cell = max(5, min(a.shape) // 3)
    whole = still = 0.0
    for y in range(0, a.shape[0], cell):
        for x in range(0, a.shape[1], cell):
            p, q = a[y : y + cell, x : x + cell], b[y : y + cell, x : x + cell]
            energy = float((p * p).sum())
            whole += energy
            # As strong as before and with the same shape. A label drawn over it is strong but has another shape.
            both = float((p * q).sum())
            if energy > 4 * p.size and both > 0.5 * energy and both > 0.6 * (energy * float((q * q).sum())) ** 0.5:
                still += energy
    return still / whole if whole else 0.0


def one(job):
    kind, seed, keep = job
    import warnings

    warnings.filterwarnings("ignore")
    from anonymizit import anonymize

    with tempfile.TemporaryDirectory() as folder:
        folder = Path(keep) if keep else Path(folder)
        film = films.MAKERS[kind](folder, seed, SECONDS)
        out = folder / f"{kind}-{seed}-out.mp4"
        start = time.time()
        try:
            anonymize(film.path, out, known_names=film.known, logos=[film.logo] if film.logo else [], find_names="auto", review_folder=folder / f"review-{kind}-{seed}")
        except Exception as error:
            return kind, seed, Counter(), Counter({"FAILED": 1}), [f"{kind}-{seed}: {type(error).__name__}: {error}"], 0, 0
        took = time.time() - start
        planted, missed, notes, changed, n = Counter(), Counter(), [], [], -1
        lost = {}
        for n, (a, b) in enumerate(zip(frames(film.path), frames(out), strict=True)):
            for what, items in (("face", film.faces), ("text", film.text), ("logo", film.logos)):
                for item in items.get(n, ()):
                    box, value = item if what == "text" else (item, what)
                    planted[what] += 1
                    part = showing(a, b, box)
                    if part > 0.2:
                        missed[what] += 1
                        lost.setdefault((what, value), []).append((n, round(part, 2), tuple(int(v) for v in box)))
            changed.append(float((np.abs(a.astype(int) - b).max(axis=2) > 40).mean()))
        for (what, value), rows in lost.items():
            notes.append(f"{kind}-{seed}: {what} {value!r} in {len(rows)} frames, first {rows[0]}, last {rows[-1]}")
        return kind, seed, planted, missed, notes, float(np.mean(changed)), took / (n + 1) * films.RATE


def main() -> None:
    first, count = int(sys.argv[1]), int(sys.argv[2])
    kinds = [k for k in sys.argv[3:] if k in films.MAKERS] or list(films.MAKERS)
    keep = next((a.split("=")[1] for a in sys.argv if a.startswith("--keep=")), "")
    if keep:
        Path(keep).mkdir(parents=True, exist_ok=True)
    planted, missed, notes = Counter(), Counter(), []
    with ProcessPoolExecutor(4) as pool:
        for kind, seed, p, m, more, changed, speed in pool.map(one, [(k, s, keep) for s in range(first, first + count) for k in kinds]):
            print(f"{kind}-{seed}: {dict(p)} missed {dict(m)}; {changed:.1%} of the picture changed; {speed:.1f} s of work for each second of film", flush=True)
            planted, missed, notes = planted + p, missed + m, notes + more
    print("in all:", dict(planted), "missed", dict(missed))
    print("\n".join(notes))


if __name__ == "__main__":
    main()
