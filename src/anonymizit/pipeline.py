from __future__ import annotations

import os
import tempfile
from collections import Counter
from dataclasses import dataclass, fields
from pathlib import Path, PurePath

from .errors import AnonymizitError, LeakFound, Unsupported
from .finders import Finder
from .labels import DETAIL_KINDS, company_core, plain
from .report import Report
from .settings import KEEP, Settings

NAMES_FILE = "possible-names.txt"  # in the review folder
NAMES_HEAD = "# Words that stayed in the text and could be names"
NAME_TELLS = "The name of the file holds something that was hidden. Rename it and this report before you share them, or use --anonymize-file-names."
VIDEOS = {".mp4", ".mov", ".m4v", ".mkv", ".webm", ".avi"}
PICTURES = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}
READS = {".docx", ".pptx", ".xlsx", ".xlsm", ".xls", ".pdf", ".txt", ".md"} | PICTURES | VIDEOS


def result_suffix(source: Path, macros: str = "clean") -> str:
    """Videos come out as MP4, an old workbook or one without its macros as .xlsx, everything else as the type it was."""
    suffix = source.suffix.lower()
    if suffix == ".xls" or (suffix == ".xlsm" and macros == "remove"):
        return ".xlsx"
    return ".mp4" if suffix in VIDEOS else suffix


def result_name(source: PurePath, settings: Settings, number: int = 1) -> str:
    """The name of a result that nobody gave a name. A number is for a second result that would get the same one."""
    suffix, again = result_suffix(Path(source), settings.macros), f"-{number}" if number > 1 else ""
    if settings.anonymize_file_names:
        return f"{'video' if source.suffix.lower() in VIDEOS else 'document'}{again}-anonymized{suffix}"
    stem = os.fsencode(source.stem)
    stem = source.stem if len(stem) <= 200 else stem[:200].decode("utf-8", "ignore")  # 255 is the most a system takes, and the report gets a longer name
    return f"{stem}{again}-anonymizit{suffix}"


def _name_tells(output: Path, finder: Finder) -> bool:
    """Whether the name of the file itself holds something that was hidden, also when it is written together."""
    stem = plain(output.stem.replace("_", " "))
    words, together = stem.split(), stem.replace(" ", "")
    for known in finder.labels.originals.values():
        if known.kind in DETAIL_KINDS:
            continue
        value = plain(known.value.replace("_", " "))
        parts = {"PERSON": value.split(), "COMPANY": plain(company_core(known.value)).split()[:1]}.get(known.kind, [])  # a surname, or "Boreal" of Boreal Freight
        if f" {value} " in f" {stem} " and len(value) > 2 or len(value) > 5 and value.replace(" ", "") in together or any(len(part) > 2 and part in words for part in parts):
            return True
    return False


@dataclass
class Result:
    output: Path
    report: Report

    @property
    def needs_review(self) -> bool:
        return self.report.needs_review


def _engine(suffix: str):
    if suffix in {".docx", ".pptx"}:
        from .engines import office

        return office.run
    if suffix in {".xlsx", ".xlsm"}:
        from .engines import sheet

        return sheet.run
    if suffix == ".xls":
        from .engines import xls

        return xls.run
    if suffix == ".pdf":
        from .engines import pdf

        return pdf.run
    if suffix in PICTURES:
        from .engines import image

        return image.run
    if suffix in {".txt", ".md"}:
        from .engines import text

        return text.run
    if suffix in VIDEOS:
        from .engines import video

        return video.run
    if suffix in {".xlsb", ".xltx", ".xltm", ".ods", ".numbers"}:
        raise Unsupported(f"{suffix} cannot be anonymized. Save the workbook as .xlsx, or as .xlsm when it has macros, and try again")
    raise Unsupported(f"{suffix or 'files with no extension'} cannot be anonymized yet")


def anonymize(source: str | Path, output: str | Path | None = None, *, settings: Settings | None = None, finder: Finder | None = None, **options) -> Result:
    """Write an anonymized copy of a document or a video and say what was done.

    Pass settings as keywords, or one Settings object. Pass the same Finder for several
    files to give a company the same label in all of them. The source is never changed.
    """
    source = Path(source)
    if not source.is_file():
        raise AnonymizitError(f"no such file: {source}")
    if settings is not None and options:
        raise AnonymizitError("pass settings or keywords, not both")
    unknown = set(options) - {f.name for f in fields(Settings)}
    if unknown:
        raise AnonymizitError(f"unknown setting: {', '.join(sorted(unknown))}")
    settings = settings or (finder.settings if finder else Settings(**options))
    finder = finder or Finder(settings)
    run = _engine(source.suffix.lower())

    suffix = result_suffix(source, settings.macros)
    if output is None:
        output = source.with_name(result_name(source, settings))
    output = Path(output)
    if output.resolve() == source.resolve():
        raise AnonymizitError("the output would replace the source")
    if output.suffix.lower() != suffix:
        raise AnonymizitError(f"the output must end in {suffix}")

    report = Report(file_type=source.suffix.lower().lstrip("."))
    if not finder.uses_models and not finder.uses_gliner:
        report.add(report.limits, "Names were found from your list and fixed patterns only. Names and job titles nobody listed can remain.")
    elif not finder.uses_models:
        report.add(report.limits, "Names were found from your list, fixed patterns and GLiNER, without the language models. More names nobody listed can remain.")
    elif not finder.uses_gliner:
        missing = "job titles and company names" if settings.hides("job-titles") else "company names"
        report.add(report.limits, f"The GLiNER model was not used, so unusual {missing} can remain. See README.")
    finder.start_file()
    output.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(suffix=suffix, dir=output.parent)
    os.close(handle)
    temporary = Path(temporary)
    try:
        run(source, temporary, finder, settings, report)
        # A temporary file is private. The result gets the rights any new file gets.
        mask = os.umask(0)
        os.umask(mask)
        temporary.chmod(0o666 & ~mask)
        os.replace(temporary, output)
    except (AnonymizitError, OSError, ImportError):
        raise
    except Exception as error:
        # A damaged file can break a reader in any way. The message of its error can quote the file, so it is not repeated.
        raise Unsupported(f"something went wrong with this file ({type(error).__name__}). It may be damaged. Nothing was written") from error
    finally:
        temporary.unlink(missing_ok=True)
    report.kept = _what_stayed(settings, finder)
    if _name_tells(output, finder):
        report.add(report.to_review, NAME_TELLS)
    if settings.review_folder and finder.candidates:
        settings.review_folder.mkdir(parents=True, exist_ok=True)
        lines = "".join(f"{name}\n" for name, _ in finder.candidates.most_common())
        (settings.review_folder / NAMES_FILE).write_text(
            f"{NAMES_HEAD}. Move the real ones to your list of known names\n"
            "# and run anonymizit again. This file shows originals: keep it private and delete it afterwards.\n" + lines,
            encoding="utf-8",
        )
    return Result(output, report)


def _what_stayed(settings: Settings, finder: Finder) -> dict[str, int | None]:
    """How many different values each choice left in the file. None for numbers in cells: they stay all, and nobody counted them."""
    counts = Counter(which for which, _ in finder.stayed)
    out: dict[str, int | None] = {KEEP[which]: None if which == "cell-numbers" else counts[which] for which in KEEP if which in settings.keep}
    return out | ({"exact values you chose": counts["values"]} if settings.keep_values else {})


def stop_on_leaks(leaks: set[str] | list[str], where: str) -> None:
    if leaks:
        raise LeakFound(f"original values are still readable in {where} ({', '.join(sorted(leaks))}). Nothing was written.")
