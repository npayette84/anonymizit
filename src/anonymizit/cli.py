from __future__ import annotations

import argparse
import contextlib
import re
import signal
import sys
import threading
from collections.abc import Iterator
from dataclasses import dataclass
from pathlib import Path

from . import __version__
from .errors import AnonymizitError
from .finders import Finder
from .labels import NAME_KINDS
from .pipeline import VIDEOS, anonymize, result_suffix
from .settings import FACE_MODES, GAP_MODES, MACRO_MODES, NUMBER_MODES, TEXT_MODES, VOICE_MODES, Settings


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="anonymizit", description="Anonymize documents and videos on your own computer.")
    parser.add_argument("files", nargs="+", type=Path, help="Word, PowerPoint, Excel, PDF, picture, text or video files")
    parser.add_argument("-o", "--output", dest="output_text", metavar="PLACE", help="where to write the result: a file for one source, a folder for several")
    parser.add_argument("--known", type=Path, metavar="FILE", help="names that must always go, one per line, aliases split by |")
    parser.add_argument("--name", action="append", default=[], metavar="NAME", help="one such name, can be repeated")
    parser.add_argument("--text", choices=TEXT_MODES, default="label", help="what takes the place of a finding (default: label)")
    parser.add_argument("--keep-details", action="store_true", help="leave job titles, amounts, dates and reference numbers in")
    parser.add_argument("--keep-picture", action="append", default=[], metavar="CODE", help="keep a picture you reviewed, can be repeated")
    parser.add_argument("--review", type=Path, metavar="FOLDER", help="write thumbnails of covered pictures here. They are originals: keep them private")
    parser.add_argument("--gaps", choices=GAP_MODES, default="compared", help="workbooks: compared keeps gaps like budget against actual and lets profits move, all keeps the real profits too (default: compared)")
    parser.add_argument("--numbers", choices=NUMBER_MODES, default="shift", help="workbooks: shift keeps differences exact, scale multiplies financial figures by one factor (keeps debits == credits and streams large files), jitter scales each cell independently (default: shift)")
    parser.add_argument("--seed", type=int, default=None, metavar="INT", help="optional seed for reproducible workbook randomization")
    parser.add_argument("--macros", choices=MACRO_MODES, default="clean", help="workbooks with macros: clean keeps them without names, passwords and amounts, remove takes them out and writes .xlsx (default: clean)")
    video = parser.add_argument_group("video")
    video.add_argument("--voice", choices=VOICE_MODES, default="mute", help="mute takes the sound out, mask changes the voice, full is not built yet (default: mute)")
    video.add_argument("--faces", choices=FACE_MODES, default="blur", help="what goes over a face (default: blur)")
    video.add_argument("--logo", action="append", default=[], metavar="PICTURE", help="a picture of a logo to look for on the screen, can be repeated")
    video.add_argument("--cover", action="append", default=[], metavar="X,Y,W,H[@START-END]", help="always cover this part, in pixels or percent, can be repeated")
    video.add_argument("--silence", action="append", default=[], metavar="START-END", help="no sound here, for a name that is spoken, can be repeated")
    parser.add_argument("--no-models", action="store_true", help="use your list and fixed patterns only")
    parser.add_argument("--overwrite", action="store_true", help="replace a file that is already there and did not come from anonymizit")
    parser.add_argument("--version", action="version", version=__version__)
    return parser


def _finder(args: argparse.Namespace) -> Finder:
    known = list(args.name)
    if args.known:
        known += args.known.read_text(encoding="utf-8-sig").splitlines()
    return Finder(
        Settings(
            text=args.text, hide_details=not args.keep_details, known_names=known, keep_pictures=set(args.keep_picture),
            review_folder=args.review, find_names=False if args.no_models else "auto",
            gaps=args.gaps, numbers=args.numbers, seed=args.seed, macros=args.macros, voice=args.voice, faces=args.faces, logos=args.logo, cover=args.cover, silence=args.silence,
        )
    )


@dataclass
class _Job:
    source: Path
    output: Path | None  # None: next to the source, under a neutral name
    names_known: int = -1  # how many names were known when it was done

    @property
    def is_video(self) -> bool:
        return self.source.suffix.lower() in VIDEOS


def _report_of(output: Path) -> Path:
    return output.with_name(output.stem + ".report.md")


def _is_ours(output: Path) -> bool:
    """The report beside a file says that this command made it, and from which type of file."""
    try:
        first = _report_of(output).read_text(encoding="utf-8").split("\n", 1)[0]
    except (OSError, UnicodeDecodeError):
        return False
    made_from = re.fullmatch(r"# Anonymization report \((\w+)\)", first)
    return made_from is not None and output.suffix.lower() in {result_suffix(Path(f"x.{made_from[1]}"), macros) for macros in MACRO_MODES}


def _jobs(args: argparse.Namespace) -> list[_Job]:
    """What to write where. No source is ever replaced, and no other file without a word."""
    jobs = []
    sources = {source.resolve() for source in args.files}
    many = len(args.files) > 1
    into_folder = args.output is not None and (many or args.output.is_dir() or args.output_text.endswith(("/", "\\")))
    for number, source in enumerate(args.files, 1):
        kind = "video" if source.suffix.lower() in VIDEOS else "document"
        name = f"{kind}-{number}-anonymized" if many else f"{kind}-anonymized"
        output = args.output if args.output and not into_folder else (args.output or source.parent) / (name + result_suffix(source, args.macros))
        beside = [output, _report_of(output), _report_of(output).with_suffix(".json")]
        if sources & {path.resolve() for path in beside}:
            raise AnonymizitError(f"{output} or its report would replace one of the sources. Choose another place with -o")
        if any(path.exists() for path in beside) and not args.overwrite and not _is_ours(output):
            raise AnonymizitError(f"{output} or its report is already there. Choose another place with -o, or add --overwrite")
        jobs.append(_Job(source, output))
    # Videos take long. They come last, when the names in the documents are known.
    return sorted(jobs, key=lambda job: job.is_video)


def _run(job: _Job, finder: Finder) -> bool:
    try:
        result = anonymize(job.source, job.output, finder=finder)
    except (AnonymizitError, OSError) as error:
        print(f"{job.source}: not anonymized. {error}", file=sys.stderr)
        return False
    result.report.save(_report_of(result.output))
    state = "the report lists points to look at" if result.needs_review else "nothing flagged, still read it once before you share it"
    print(f"{job.source} -> {result.output} ({sum(result.report.replaced.values())} replaced, {state})")
    return True


def _names_known(finder: Finder) -> int:
    return sum(known.kind in NAME_KINDS for known in finder.labels.originals.values())


@contextlib.contextmanager
def _tidy_when_stopped() -> Iterator[None]:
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


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    with _tidy_when_stopped():
        return _all(args)


def _all(args: argparse.Namespace) -> int:
    args.output = Path(args.output_text) if args.output_text else None  # a path forgets the slash behind a folder
    try:
        finder = _finder(args)
        jobs = _jobs(args)
    except (AnonymizitError, OSError, UnicodeDecodeError) as error:
        print(f"anonymizit: {error}", file=sys.stderr)
        return 2
    done = []
    for job in jobs:
        if _run(job, finder):
            job.names_known = _names_known(finder)
            done.append(job)
    failed = len(done) < len(jobs)
    # The last file can name somebody the first one only calls by the surname.
    again = [job for job in done if job.names_known < _names_known(finder)]
    if again:
        print(f"Names were found in a later file. Looking for them in {len(again)} earlier ones too.")
        for job in again:
            if not _run(job, finder):
                # The first result still holds a name that is known by now.
                job.output.unlink(missing_ok=True)
                failed = True
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
