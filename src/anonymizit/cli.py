from __future__ import annotations

import argparse
import glob
import os
import sys
from pathlib import Path

from . import __version__
from .batch import UNREADABLE, Job, gather, is_ours, report_of, result_places, run_all, starts_with, tidy_when_stopped
from .errors import AnonymizitError
from .finders import Finder
from .pipeline import anonymize, result_name
from .report import FIRST_LINE
from .settings import FACE_MODES, GAP_MODES, KEEP, MACRO_MODES, TEXT_MODES, VOICE_MODES, Settings


OLD = "from an earlier run and not made again, so it can hold what you hide now"


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="anonymizit", description="Anonymize documents and videos on your own computer.", epilog="anonymizit ui opens a page in the browser instead, for files and folders by drag and drop.")
    parser.add_argument("files", nargs="+", type=Path, help="Word, PowerPoint, Excel, PDF, picture, text or video files, or folders with them")
    parser.add_argument("-o", "--output", dest="output_text", metavar="PLACE", help="where to write the result: a file for one source, a folder for several")
    parser.add_argument("--known", type=Path, metavar="FILE", help="names that must always go, one per line, aliases split by |")
    parser.add_argument("--name", action="append", default=[], metavar="NAME", help="one such name, can be repeated")
    parser.add_argument("--text", choices=TEXT_MODES, default="label", help="what takes the place of a finding (default: label)")
    parser.add_argument("--keep-details", action="store_true", help="leave job titles, amounts, dates and reference numbers in, all of --keep at once")
    parser.add_argument("--keep", action="append", default=[], choices=KEEP, metavar="KIND", help="leave one kind of detail in, can be repeated: " + ", ".join(KEEP))
    parser.add_argument("--keep-value", action="append", default=[], metavar="VALUE", help='leave this exact value in, also a name, can be repeated: "Phase 2"')
    parser.add_argument("--keep-picture", action="append", default=[], metavar="CODE", help="keep a picture you reviewed, can be repeated")
    parser.add_argument("--review", type=Path, metavar="FOLDER", help="write thumbnails of covered pictures here. They are originals: keep them private")
    parser.add_argument("--gaps", choices=GAP_MODES, default="compared", help="workbooks: compared keeps gaps like budget against actual and lets profits move, all keeps the real profits too (default: compared)")
    parser.add_argument("--macros", choices=MACRO_MODES, default="clean", help="workbooks with macros: clean keeps them without names, passwords and amounts, remove takes them out and writes .xlsx (default: clean)")
    parser.add_argument("--anonymize-file-names", action="store_true", help="give results and their folders names that say nothing, like document-1-anonymized.docx (default: contract.docx becomes contract-anonymizit.docx)")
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
            text=args.text, hide_details=not args.keep_details, keep=set(args.keep), keep_values=args.keep_value, known_names=known, keep_pictures=set(args.keep_picture),
            review_folder=args.review, find_names=False if args.no_models else "auto", anonymize_file_names=args.anonymize_file_names,
            gaps=args.gaps, macros=args.macros, voice=args.voice, faces=args.faces, logos=args.logo, cover=args.cover, silence=args.silence,
        )
    )


def _expand(paths: list[Path]) -> list[Path]:
    """Windows hands over *.pdf as it was typed. Results and reports of an earlier run are no sources then."""
    out = []
    for path in paths:
        found = sorted(map(Path, glob.glob(str(path)))) if "*" in path.name and not os.path.lexists(path) else []
        out += [one for one in found if not is_ours(one) and not one.name.endswith(".report.json") and not starts_with(one, FIRST_LINE)] or [path]
    return out


def _jobs(args: argparse.Namespace, settings: Settings) -> tuple[list[Job], bool]:
    """What to write where, and whether a folder could not be read. No source is ever replaced, and no other file without a word."""
    jobs = []
    args.files = _expand(args.files)
    files, skipped = gather(args.files, not_in=(args.output, args.review))
    for path, why in skipped:
        print(f"{path}: skipped, {why}", file=sys.stderr)
    if not files:
        raise AnonymizitError("there is no file to anonymize")
    sources = {source.resolve() for source, _ in files}
    folders = any(os.path.isdir(path) for path in args.files)
    if folders and (args.output is None or args.output.is_file()):
        raise AnonymizitError("choose a folder for the results with -o")
    many = len(files) > 1 or folders
    names = result_places([inside for _, inside in files], settings)
    into_folder = args.output is not None and (many or args.output.is_dir() or args.output_text.endswith(("/", "\\")))
    for (source, _), name in zip(files, names):
        if not many:
            name = result_name(source, settings)
        output = args.output if args.output and not into_folder else (args.output or source.parent) / name
        beside = [output, report_of(output), report_of(output).with_suffix(".json")]
        if sources & {path.resolve() for path in beside}:
            raise AnonymizitError(f"{output} or its report would replace one of the sources. Choose another place with -o")
        if any(path.exists() for path in beside) and not args.overwrite and not is_ours(output):
            raise AnonymizitError(f"{output} or its report is already there. Choose another place with -o, or add --overwrite")
        jobs.append(Job(source, output))
    if into_folder:
        now = {job.output for job in jobs}
        old = sorted(path for end in ("anonymizit", "anonymized") for path in args.output.rglob(f"*-{end}.*") if path not in now and is_ours(path))
        if old:
            print(f"{args.output}: {OLD}: {', '.join(str(path.relative_to(args.output)) for path in old[:5])}{f' and {len(old) - 5} more' if len(old) > 5 else ''}", file=sys.stderr)
    return jobs, any(why == UNREADABLE for _, why in skipped)


def _run(job: Job, finder: Finder) -> bool:
    try:
        result = anonymize(job.source, job.output, finder=finder)
    except (AnonymizitError, OSError) as error:
        print(f"{job.source}: not anonymized. {error}", file=sys.stderr)
        if job.names_known < 0 and is_ours(job.output) and job.output.exists():  # the second time it is of this run, and goes
            print(f"{job.output}: {OLD}", file=sys.stderr)
        return False
    result.report.save(report_of(result.output))
    state = "the report lists points to look at" if result.needs_review else "nothing flagged, still read it once before you share it"
    print(f"{job.source} -> {result.output} ({sum(result.report.replaced.values())} replaced, {state})")
    return True


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if argv[:1] == ["ui"]:
        from .ui import main as page

        return page(argv[1:])
    args = _parser().parse_args(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="backslashreplace")  # a file can have a name that nobody can print
    with tidy_when_stopped():
        return _all(args)


def _all(args: argparse.Namespace) -> int:
    args.output = Path(args.output_text) if args.output_text else None  # a path forgets the slash behind a folder
    try:
        finder = _finder(args)
        jobs, unread = _jobs(args, finder.settings)
    except (AnonymizitError, OSError, UnicodeDecodeError) as error:
        print(f"anonymizit: {error}", file=sys.stderr)
        return 2
    failed = run_all(jobs, finder, lambda job: _run(job, finder), lambda late: print(f"Names were found in a later file. Looking for them in {len(late)} earlier ones too."))
    return 1 if failed or unread else 0


if __name__ == "__main__":
    sys.exit(main())
