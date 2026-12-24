"""What was done, what was unsure and what a person must look at.

A report never holds an original value, so it can travel with the result.
"""

from __future__ import annotations

import json
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

FIRST_LINE = "# Anonymization report "


@dataclass
class Report:
    file_type: str = ""
    replaced: Counter = field(default_factory=Counter)
    hidden_parts: list[str] = field(default_factory=list)
    pictures_covered: list[str] = field(default_factory=list)
    pictures_kept: list[str] = field(default_factory=list)
    to_review: list[str] = field(default_factory=list)
    limits: list[str] = field(default_factory=list)
    checked: list[str] = field(default_factory=list)
    # What was left in on purpose, and how many different values that were. Never the values.
    kept: dict[str, int | None] = field(default_factory=dict)
    _unreviewed: int = 0

    @property
    def needs_review(self) -> bool:
        return bool(self.to_review)

    def add(self, where: list[str], line: str) -> None:
        if line not in where:
            where.append(line)

    def cover_picture(self, which: str, why: str) -> None:
        """No code of the picture here: a report travels, and anybody with the same logo could compare codes."""
        self.pictures_covered.append(f"{which}: {why}")
        if why == "nobody reviewed it":
            self._unreviewed += 1
            line = "pictures were covered because nobody reviewed them. The review folder has a code for each, to keep the harmless ones with --keep-picture."
            self.to_review = [row for row in self.to_review if not row.endswith(line)] + [f"{self._unreviewed} {line}"]

    def as_dict(self) -> dict:
        return {
            "file_type": self.file_type,
            "needs_review": self.needs_review,
            "replaced": dict(sorted(self.replaced.items())),
            "kept_on_purpose": self.kept,
            "hidden_parts_cleaned": self.hidden_parts,
            "pictures_covered": self.pictures_covered,
            "pictures_kept": self.pictures_kept,
            "to_review": self.to_review,
            "limits": self.limits,
            "checked": self.checked,
        }

    def as_text(self) -> str:
        lines = [f"{FIRST_LINE}({self.file_type})", ""]
        lines.append("Some points below need a person." if self.needs_review else "Nothing was flagged. Still read the result once before you share it.")
        total = sum(self.replaced.values())
        lines += ["", f"## Replaced: {total}", ""]
        lines += [f"- {kind.replace('_', ' ').lower()}: {n}" for kind, n in sorted(self.replaced.items())] or ["- nothing"]
        kept = [f"{what}: {'the real ones' if n is None else f'{n} different' if n else 'none found'}" for what, n in self.kept.items()]
        for title, rows in (
            ("Still readable, because you chose to keep it", kept),
            ("Look at these", self.to_review),
            ("Hidden parts cleaned", self.hidden_parts),
            ("Pictures covered", self.pictures_covered),
            ("Pictures kept", self.pictures_kept),
            ("Limits of this run", self.limits),
            ("Checks passed", self.checked),
        ):
            if rows:
                lines += ["", f"## {title}", ""] + [f"- {row}" for row in rows]
        return "\n".join(lines) + "\n"

    def save(self, path: Path) -> None:
        path.write_text(self.as_text(), encoding="utf-8")
        path.with_suffix(".json").write_text(json.dumps(self.as_dict(), indent=2, ensure_ascii=False), encoding="utf-8")
