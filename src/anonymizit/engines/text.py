from __future__ import annotations

import codecs
import re
from bisect import bisect_left, bisect_right
from collections import Counter
from pathlib import Path

from ..errors import Unsupported
from ..finders import Block, Finder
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

# What accents of old DOS programs turn into when they are read as Windows text: "H‚lŠne".
_OLD_DOS = re.compile(r"[a-z][‚„†‡ˆ‰Š‹][a-z]")


def _encodings(raw: bytes) -> list[str]:
    for mark, name in _MARKS:
        if raw.startswith(mark):
            return [name]
    if b"\0" not in raw:
        return ["utf-8", "cp1252"]
    # Text without a mark that uses two or four bytes for a letter. In most of its letters one side is zero, and always the same one.
    zeros = [raw[at::4].count(0) / max(1, len(raw) // 4) for at in range(4)]
    often, never = [z > 0.3 for z in zeros], [z < 0.05 for z in zeros]
    for name, sides in (("utf-32-le", (0, 1, 1, 1)), ("utf-32-be", (1, 1, 1, 0)), ("utf-16-le", (0, 1, 0, 1)), ("utf-16-be", (1, 0, 1, 0))):
        if len(raw) % 2 == 0 and all(often[i] if side else never[i] for i, side in enumerate(sides)):
            return [name]
    return []


def decode(raw: bytes) -> str:
    """The text of a file, or a refusal. A wrong guess would hide every name from the search."""
    for name in _encodings(raw):
        try:
            text = raw.decode(name)
        except UnicodeDecodeError:
            continue
        if not _NOT_TEXT.search(text) and not (name == "cp1252" and _OLD_DOS.search(text)):
            return text
    raise Unsupported("the letters in this text file cannot be read. Save it as UTF-8 and try again")


def _lines(text: str, finder: Finder) -> list[str]:
    """Line by line, but a value that stays and goes on in the next line is read as one."""
    ends = [m.end() for m in re.finditer(r"\r\n|[\n\r\v\f\x1c-\x1e\x85\u2028\u2029]", text)]
    inside = set()
    for start, end in finder.where_kept(text):
        first, last = bisect_right(ends, start), bisect_left(ends, end)
        if last - first == 1:  # not over an empty line
            inside.add(ends[first])
    ends = [0, *(at for at in ends if at < len(text) and at not in inside), len(text)]
    return [text[start:end] for start, end in zip(ends, ends[1:])]


def run(source: Path, target: Path, finder: Finder, settings: Settings, report: Report) -> None:
    text = decode(source.read_bytes())
    lines = _lines(text, finder)
    finder.read_labels(text.splitlines())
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
    stop_on_leaks(finder.contact_left(result), "the text")
    report.checked.append("The result was searched again for everything that was found")
    target.write_text(result, encoding="utf-8", newline="")
