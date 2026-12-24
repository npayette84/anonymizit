from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Block:
    """One paragraph, cell or line of text, and what its row and column are called."""

    text: str
    context: str = ""
    # A cell of a workbook. It mostly holds a word or two, and the models take "Salaries" on its own for a name.
    cell: bool = False
    # A name of a sheet, a header or a message of a workbook. Short too, but it is read like a sentence.
    aside: bool = False


@dataclass(frozen=True)
class Span:
    start: int
    end: int
    kind: str
    priority: int
    # What the label stands for. Can be shorter than the covered text.
    value: str
    # Set when the label is already known.
    label: str | None = None
    # For a detail: which setting lets it stay, a name in settings.KEEP.
    detail: str = ""


def merge(spans: list[Span]) -> list[Span]:
    """Overlapping findings become one that covers them all, so no half of a name survives."""
    merged: list[Span] = []
    for span in sorted(spans, key=lambda s: (s.start, -s.end)):
        if merged and span.start < merged[-1].end:
            last = merged[-1]
            best = max(last, span, key=lambda s: (s.priority, s.end - s.start))
            merged[-1] = Span(last.start, max(last.end, span.end), best.kind, best.priority, best.value, best.label)
        else:
            merged.append(span)
    return merged
