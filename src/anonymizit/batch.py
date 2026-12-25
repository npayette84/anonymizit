"""Several files in one go: which ones, under what names, in what order. The command and the page both use this."""

from __future__ import annotations

import contextlib
import os
import re
import signal
import threading
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass
from pathlib import Path, PurePath

from .errors import AnonymizitError
from .finders import Finder
from .labels import NAME_KINDS
from .pipeline import NAMES_FILE, NAMES_HEAD, READS, VIDEOS, result_name, result_suffix
from .report import FIRST_LINE
from .settings import MACRO_MODES, Settings


UNREADABLE = "it cannot be read"


@dataclass
class Job:
    source: Path
    output: Path
    names_known: int = -1  # how many names were known when it was done

    @property
    def is_video(self) -> bool:
        return self.source.suffix.lower() in VIDEOS


def is_left_over(path: PurePath) -> bool:
    """Files that a system or an open Office program puts beside the real ones."""
    return any(part.startswith((".", "~$")) and part not in {".", ".."} or part == "__MACOSX" for part in path.parts) or path.name.casefold() in {"thumbs.db", "desktop.ini"}


def report_of(output: Path) -> Path:
    return output.with_name(output.stem + ".report.md")


def starts_with(path: Path, text: str) -> bool:
    try:
        with open(path, encoding="utf-8-sig") as file:
            return file.read(len(text)) == text
    except (OSError, UnicodeDecodeError):
        return False


def is_ours(output: Path) -> bool:
    """The report beside a file says that this command made it, and from which type of file."""
    try:
        first = report_of(output).read_text(encoding="utf-8-sig").split("\n", 1)[0]
    except (OSError, UnicodeDecodeError):
        return False
    made_from = re.fullmatch(FIRST_LINE + r"\((\w+)\)", first)
    return made_from is not None and output.suffix.lower() in {result_suffix(Path(f"x.{made_from[1]}"), macros) for macros in MACRO_MODES}


def gather(paths: Iterable[Path], not_in: Iterable[Path | None] = ()) -> tuple[list[tuple[Path, PurePath]], list[tuple[Path, str]]]:
    """Every file with its place inside the folder it came with, and what was left out of a folder, with the reason.

    not_in: the folders for the results and the review. When they lie inside a source, what is in them is no source.
    """
    found: list[tuple[Path, PurePath]] = []
    skipped: list[tuple[Path, str]] = []

    def unreadable(error: OSError) -> None:
        skipped.append((Path(error.filename), UNREADABLE))

    paths = list(paths)
    others = {other.resolve() for other in not_in if other and os.path.isdir(other)}  # Path.is_dir stops at a folder nobody may open
    if any(os.path.isdir(path) and path.resolve() in others for path in paths):
        raise AnonymizitError("choose another folder for the results and the review, not one of the sources")
    for path in paths:
        if not os.path.isdir(path):
            found.append((path, PurePath(path.name)))
            continue
        before = len(found) + len(skipped)
        for folder, inside, names in os.walk(path, onerror=unreadable):
            here = Path(folder)
            if starts_with(here / NAMES_FILE, NAMES_HEAD):
                skipped.append((here, "a review folder with original names in it"))
                inside.clear()
                continue
            inside[:] = sorted(name for name in inside if not is_left_over(PurePath(name)))
            for name in [name for name in inside if (here / name).resolve() in others]:
                skipped.append((here / name, "the folder for the results or the review"))
                inside.remove(name)
            skipped.extend((here / name, "a link to another folder") for name in inside if (here / name).is_symlink())
            for name in sorted(names):
                file = here / name
                place = file.relative_to(path)
                if is_left_over(PurePath(name)):
                    continue
                if not file.is_file():
                    skipped.append((file, "not a file that can be opened"))
                elif file.suffix.lower() not in READS:
                    skipped.append((file, "this type of file is not read"))
                elif is_ours(file) or (name.endswith(".report.md") and starts_with(file, FIRST_LINE)):
                    skipped.append((file, "it came from Anonymizit"))
                else:
                    found.append((file, place if len(paths) == 1 else PurePath(path.resolve().name, place)))
        if before == len(found) + len(skipped):
            skipped.append((path, "there is no file in it, or only hidden ones"))
    return found, skipped


def result_places(places: list[PurePath], settings: Settings) -> list[PurePath]:
    """Where each result goes: in the same folders, under its own name or under one that says nothing."""
    if settings.anonymize_file_names:
        return _neutral(places, settings)
    out, taken = [], set()
    for place in places:
        number = 1
        # contract.docx and contract.pdf would share one report.
        while (key := str(report_of(Path(name := place.with_name(result_name(place, settings, number))))).casefold()) in taken:
            number += 1
        taken.add(key)
        out.append(name)
    return out


def _neutral(places: list[PurePath], settings: Settings) -> list[PurePath]:
    folders: dict[PurePath, PurePath] = {}

    def folder(old: PurePath) -> PurePath:
        if old == old.parent:
            return PurePath()
        if old not in folders:
            above = folder(old.parent)
            folders[old] = above / f"folder-{len(folders) + 1}"
        return folders[old]

    return [
        folder(place.parent) / f"{'video' if place.suffix.lower() in VIDEOS else 'document'}-{number}-anonymized{result_suffix(Path(place), settings.macros)}"
        for number, place in enumerate(places, 1)
    ]


def _names_known(finder: Finder) -> int:
    return sum(known.kind in NAME_KINDS for known in finder.labels.originals.values())


def run_all(jobs: list[Job], finder: Finder, run: Callable[[Job], bool], again: Callable[[list[Job]], object] = lambda late: None) -> bool:
    """Do each job, and the first ones again when later ones named somebody. Says whether one failed."""
    done = []
    # Videos take long. They come last, when the names in the documents are known.
    for job in sorted(jobs, key=lambda job: job.is_video):
        if run(job):
            job.names_known = _names_known(finder)
            done.append(job)
    failed = len(done) < len(jobs)
    # The last file can name somebody the first one only calls by the surname.
    late = [job for job in done if job.names_known < _names_known(finder)]
    if late:
        again(late)
        for job in late:
            if not run(job):
                # The first result still holds a name that is known by now.
                job.output.unlink(missing_ok=True)
                failed = True
    return failed


@contextlib.contextmanager
def tidy_when_stopped() -> Iterator[None]:
    """A signal that ends the command also ends the programs it started and takes away their copies of the source.

    By itself Python stops at once then, and only Ctrl+C lets everything put its things away.
    """
    signals = [getattr(signal, name) for name in ("SIGTERM", "SIGHUP") if hasattr(signal, name)]
    if threading.current_thread() is not threading.main_thread():  # only there Python can listen to them
        signals = []
    before = {number: signal.getsignal(number) for number in signals}
    before = {number: old for number, old in before.items() if old not in {signal.SIG_IGN, None}}  # nohup wants the command to go on

    def stop(number: int, _) -> None:
        for one in before:
            signal.signal(one, signal.SIG_IGN)  # a second one would stop the tidying
        raise SystemExit(128 + number)

    try:
        for number in before:
            signal.signal(number, stop)
        yield
    finally:
        for number, old in before.items():
            signal.signal(number, old)
