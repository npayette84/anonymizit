from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .errors import AnonymizitError
from .finders import Finder
from .pipeline import anonymize
from .settings import TEXT_MODES, Settings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="anonymizit", description="Anonymize documents on your own computer.")
    parser.add_argument("files", nargs="+", type=Path, help="Word, PowerPoint, PDF, picture or text files")
    parser.add_argument("-o", "--output", type=Path, help="where to write the result: a file for one source, a folder for several")
    parser.add_argument("--known", type=Path, metavar="FILE", help="names that must always go, one per line, aliases split by |")
    parser.add_argument("--name", action="append", default=[], metavar="NAME", help="one such name, can be repeated")
    parser.add_argument("--text", choices=TEXT_MODES, default="label", help="what takes the place of a finding (default: label)")
    parser.add_argument("--keep-details", action="store_true", help="leave job titles, amounts, dates and reference numbers in")
    parser.add_argument("--keep-picture", action="append", default=[], metavar="CODE", help="keep a picture you reviewed, can be repeated")
    parser.add_argument("--review", type=Path, metavar="FOLDER", help="write thumbnails of covered pictures here. They are originals: keep them private")
    parser.add_argument("--no-models", action="store_true", help="use your list and fixed patterns only")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)

    known = list(args.name)
    try:
        if args.known:
            known += args.known.read_text(encoding="utf-8").splitlines()
        finder = Finder(
            Settings(
                text=args.text, hide_details=not args.keep_details, known_names=known, keep_pictures=set(args.keep_picture),
                review_folder=args.review, find_names=False if args.no_models else "auto",
            )
        )
    except (AnonymizitError, OSError) as error:
        print(f"anonymizit: {error}", file=sys.stderr)
        return 2

    failed = False
    many = len(args.files) > 1
    for number, source in enumerate(args.files, 1):
        output = args.output
        if many:
            output = (args.output or source.parent) / f"document-{number}-anonymized{source.suffix.lower()}"
        try:
            result = anonymize(source, output, finder=finder)
        except (AnonymizitError, OSError) as error:
            print(f"{source}: not anonymized. {error}", file=sys.stderr)
            failed = True
            continue
        report = result.output.with_name(result.output.stem + ".report.md")
        result.report.save(report)
        state = "the report lists points to look at" if result.needs_review else "nothing flagged, still read it once before you share it"
        print(f"{source} -> {result.output} ({sum(result.report.replaced.values())} replaced, {state})")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
