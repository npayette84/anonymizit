"""The process that does the work, so that the page keeps answering and a run can be stopped at once."""

from __future__ import annotations

import os
import re
import shutil
import tempfile
from multiprocessing.connection import Connection
from pathlib import Path

from ..batch import Job, run_all, tidy_when_stopped
from ..errors import AnonymizitError

# Reports speak to somebody who types commands. On the page the same things have a place of their own.
_ON_THE_PAGE = (
    (r"The review folder has a code for each, to keep the harmless ones with --keep-picture\.", "You can keep the harmless ones below."),
    (r"or use --anonymize-file-names\.", 'or check "Anonymize file and folder names" under What to hide.'),
    (r"The review folder lists them\.", "They are listed below."),
    (r"possible-faces\.html in the review folder shows them\.", "They are shown below."),
    (r"silence those moments with --silence", "add those moments under Videos"),
    (r"when you show them with --logo", "when you add a picture of them under Videos"),
    (r"Cover that part with --cover\.", "Add that part under Videos."),
    (r"With --gaps all they stay, and then the real ones are in the file\.", "You can keep them under Spreadsheets, and then the real ones are in the file."),
)


def for_the_page(line: str) -> str:
    for command, page in _ON_THE_PAGE:
        line = re.sub(command, page, line)
    return line


def _found(finder) -> list[dict]:
    """What each label stands for. Only the page of the person who gave the files shows this."""
    out: dict[str, dict] = {}
    for known in finder.labels.originals.values():
        out.setdefault(known.label, {"label": known.label, "kind": known.kind, "values": []})["values"].append(known.value)
    return list(out.values())


def _work(task: dict, pipe: Connection) -> None:
    from ..finders import Finder
    from ..pipeline import anonymize
    from ..settings import Settings

    def send(*event) -> None:
        pipe.send((task["run"], *event))

    review = Path(task["review"])
    finder = Finder(Settings(**task["settings"], review_folder=review))
    files = {str(output): (number, places) for number, _, output, places in task["files"]}
    cover = finder.settings.cover
    spots: dict[int, list] = {}

    def run(job: Job) -> bool:
        number, places = files[str(job.output)]
        send("start", number)
        finder.settings.cover = [*cover, *places]
        finder.settings.review_folder = review / str(number)
        finder.spots = []
        try:
            report = anonymize(job.source, job.output, finder=finder).report
        except (AnonymizitError, OSError, ImportError) as error:
            # The name of a copy says nothing to anybody.
            send("failed", number, for_the_page(str(error)).replace(str(job.source), "this file"))
            return False
        spots[number] = finder.spots
        report.to_review = [for_the_page(line) for line in report.to_review]
        send("done", number, {"replaced": sum(report.replaced.values()), "review": report.to_review, "limits": report.limits, "text": report.as_text()})
        return True

    run_all([Job(Path(source), Path(output)) for _, source, output, _ in task["files"]], finder, run, lambda late: send("again", [files[str(job.output)][0] for job in late]))
    pictures = []
    for code, (why, shown) in finder.pictures.items():
        image = next(review.glob(f"*/{code}.png"), None) if shown else None
        pictures.append({"code": code, "why": why, "image": str(image) if image else None})
    names = [name for name, _ in finder.candidates.most_common() if not finder.known(name)]  # a later file can have named some
    send("finished", {
        "found": _found(finder),
        "names": names[:500],
        "more_names": max(0, len(names) - 500),
        "pictures": pictures,
        "spots": [{"file": number, "image": str(review / str(number) / name), "place": place} for number, some in spots.items() for name, place in some],
    })


def serve(pipe: Connection, folder: str) -> None:
    """Take one task after the other. The models stay loaded in between."""
    # Every copy that any engine makes lies in the one folder that goes at the end, also when this process is killed.
    copies = Path(folder) / "copies"
    copies.mkdir(exist_ok=True)
    tempfile.tempdir = str(copies)
    os.environ.update(TMPDIR=str(copies), TEMP=str(copies), TMP=str(copies))
    with tidy_when_stopped():
        while True:
            try:
                task = pipe.recv()
            except KeyboardInterrupt:
                return
            except (EOFError, OSError):  # the server is gone, and nobody else tidies up
                shutil.rmtree(folder, ignore_errors=True)
                return
            try:
                _work(task, pipe)
            except KeyboardInterrupt:
                return
            except AnonymizitError as error:
                pipe.send((task["run"], "stopped", for_the_page(str(error))))
            except BrokenPipeError:
                continue
            except Exception as error:  # the message can quote a file
                pipe.send((task["run"], "stopped", f"something went wrong ({type(error).__name__})"))
