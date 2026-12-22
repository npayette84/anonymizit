from __future__ import annotations

from collections import Counter
from pathlib import Path

from ..finders import Block, Finder
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    raw = source.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252")
    lines = text.splitlines(keepends=True)
    finder.learn(Block(line) for line in lines)
    out = []
    left = names = 0
    for line in lines:
        report.replaced.update(Counter(s.kind for s in finder.spans(line)))
        left += finder.numbers_left(line) if settings.hide_details else 0
        names += len(finder.maybe_names(line))
        out.append(finder.clean(line))
    result = "".join(out)
    if left:
        report.add(report.to_review, f"{left} numbers were left in the text. Check that none points to a person or a deal.")
    if names:
        report.add(report.to_review, f"{names} capitalized words could be names nobody recognized. The review folder lists them.")
    stop_on_leaks(finder.leaks(result), "the text")
    report.checked.append("The result was searched for every original value")
    target.write_text(result, encoding="utf-8", newline="")
