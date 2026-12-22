from __future__ import annotations

import codecs
import re
from collections import Counter
from pathlib import Path

from ..errors import Unsupported
from ..finders import Block, Finder
from ..finders.patterns import contact_left
from ..pipeline import stop_on_leaks
from ..report import Report
from ..settings import Settings

# The longer mark comes first: the one of UTF-32 starts with the one of UTF-16.
_MARKS = (
    (codecs.BOM_UTF8, "utf-8-sig"),
    (codecs.BOM_UTF32_LE, "utf-32"),
    (codecs.BOM_UTF32_BE, "utf-32"),
    (codecs.BOM_UTF16_LE, "utf-16"),
    (codecs.BOM_UTF16_BE, "utf-16"),
)
# Nothing but these below the space belongs in a text.
_NOT_TEXT = re.compile(r"[\x00-\x08\x0e-\x1a\x1c-\x1f\ufffe\uffff]")


def _encodings(raw: bytes) -> list[str]:
    for mark, name in _MARKS:
        if raw.startswith(mark):
            return [name]
    if b"\0" in raw:
        # Text without a mark that uses two or four bytes for a letter. Zeros say in which order.
        return ["utf-32-le", "utf-32-be", *(["utf-16-le", "utf-16-be"] if raw[1::2].count(0) >= raw[::2].count(0) else ["utf-16-be", "utf-16-le"])]
    return ["utf-8", "cp1252"]


def decode(raw: bytes) -> str:
    """The text of a file, or a refusal. A wrong guess would hide every name from the search."""
    for name in _encodings(raw):
        try:
            text = raw.decode(name)
        except UnicodeDecodeError:
            continue
        if not _NOT_TEXT.search(text):
            return text
    raise Unsupported("the letters in this text file cannot be read. Save it as UTF-8 and try again")


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    lines = decode(source.read_bytes()).splitlines(keepends=True)
    finder.learn(Block(line) for line in lines)
    out = []
    left = names = 0
    for line in lines:
        report.replaced.update(Counter(s.kind for s in finder.spans(line)))
        left += finder.numbers_left(line) if settings.hide_details else 0
        names += len(finder.maybe_names(line))
        out.append(finder.clean(line))
    # A name can start on one line and end on the next.
    result = finder.sweep("".join(out))
    if left:
        report.add(report.to_review, f"{left} numbers were left in the text. Check that none points to a person or a deal.")
    if names:
        report.add(report.to_review, f"{names} capitalized words could be names nobody recognized. The review folder lists them.")
    stop_on_leaks(finder.leaks(result), "the text")
    stop_on_leaks(contact_left(result), "the text")
    report.checked.append("The result was searched again for everything that was found")
    target.write_text(result, encoding="utf-8", newline="")
