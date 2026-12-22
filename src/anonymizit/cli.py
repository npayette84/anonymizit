from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .errors import AnonymizitError
from .finders import Finder
from .pipeline import VIDEOS, anonymize, result_suffix
from .settings import FACE_MODES, TEXT_MODES, VOICE_MODES, Settings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="anonymizit", description="Anonymize documents and videos on your own computer.")
    parser.add_argument("files", nargs="+", type=Path, help="Word, PowerPoint, PDF, picture, text or video files")
    parser.add_argument("-o", "--output", type=Path, help="where to write the result: a file for one source, a folder for several")
    parser.add_argument("--known", type=Path, metavar="FILE", help="names that must always go, one per line, aliases split by |")
    parser.add_argument("--name", action="append", default=[], metavar="NAME", help="one such name, can be repeated")
    parser.add_argument("--text", choices=TEXT_MODES, default="label", help="what takes the place of a finding (default: label)")
    parser.add_argument("--keep-details", action="store_true", help="leave job titles, amounts, dates and reference numbers in")
    parser.add_argument("--keep-picture", action="append", default=[], metavar="CODE", help="keep a picture you reviewed, can be repeated")
    parser.add_argument("--review", type=Path, metavar="FOLDER", help="write thumbnails of covered pictures here. They are originals: keep them private")
    video = parser.add_argument_group("video")
    video.add_argument("--voice", choices=VOICE_MODES, default="mute", help="mute takes the sound out, mask changes the voice, full is not built yet (default: mute)")
    video.add_argument("--faces", choices=FACE_MODES, default="blur", help="what goes over a face (default: blur)")
    video.add_argument("--logo", action="append", default=[], metavar="PICTURE", help="a picture of a logo to look for on the screen, can be repeated")
    video.add_argument("--cover", action="append", default=[], metavar="X,Y,W,H[@START-END]", help="always cover this part, in pixels or percent, can be repeated")
    video.add_argument("--silence", action="append", default=[], metavar="START-END", help="no sound here, for a name that is spoken, can be repeated")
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
                voice=args.voice, faces=args.faces, logos=args.logo, cover=args.cover, silence=args.silence,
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
            output = (args.output or source.parent) / f"{'video' if source.suffix.lower() in VIDEOS else 'document'}-{number}-anonymized{result_suffix(source)}"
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
