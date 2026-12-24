from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from .errors import NotBuiltYet, AnonymizitError

TEXT_MODES = ("label", "remove", "box")
VOICE_MODES = ("mute", "mask", "full")
FACE_MODES = ("blur", "box")
GAP_MODES = ("compared", "all")
NUMBER_MODES = ("shift", "scale", "jitter")
MACRO_MODES = ("clean", "remove")


@dataclass
class Settings:
    """Everything a caller can choose.

    Logos have no setting on purpose: they are always removed.
    """

    # What takes the place of a finding in Word, PowerPoint and text files.
    text: str = "label"
    # Job titles, amounts, percentages, reference numbers, dates and telling numbers.
    hide_details: bool = True
    # Workbooks. "compared" keeps every gap between two numbers, like budget and actual, and lets profits and balances move.
    # "all" keeps every subtraction as it was, so real profits stay in the file.
    gaps: str = "compared"
    # Workbooks. "shift" moves numbers by additive shifts (keeps gaps exact), "scale" multiplies all financial figures by one
    # workbook-wide factor (keeps debits == credits and ratios intact, streams large workbooks), "jitter" scales each cell independently.
    numbers: str = "shift"
    # Optional integer seed for reproducible workbook randomization (defaults to a hash of the workbook).
    seed: int | None = None
    # Workbooks with macros. "clean" keeps the macros and takes names, passwords, paths and amounts out of them.
    # "remove" takes the macros out and writes an .xlsx file.
    macros: str = "clean"
    # In the design as a low priority item.
    hide_industry: bool = False
    # Names that must always go. "Boreal Freight Inc | Boreal | BFI" lists aliases of one name.
    # Prefix with "person:", "product:" or "address:" when it is not a company.
    known_names: list[str] = field(default_factory=list)
    # Use Presidio, spaCy and GLiNER for names nobody listed. "auto" uses what is installed. GLiNER also finds job titles.
    find_names: str | bool = "auto"
    # Read text inside pictures and scanned pages. "auto" uses OCR when installed.
    ocr: str | bool = "auto"
    # Ids of pictures a person looked at and wants to keep. Everything else is covered.
    keep_pictures: set[str] = field(default_factory=set)
    # Video. "mute" takes the sound out, "mask" changes the voice, "full" is planned.
    voice: str = "mute"
    # What goes over a face: "blur" or a plain "box".
    faces: str = "blur"
    # Pictures of logos to look for on the screen. Files, any size.
    logos: list[str | Path] = field(default_factory=list)
    # Parts of the video that are always covered: "x,y,width,height" in pixels or percent, with "@0:05-0:12" for a part of the time.
    cover: list[str] = field(default_factory=list)
    # Times with no sound at all, for a name that is spoken: "0:12-0:15".
    silence: list[str] = field(default_factory=list)
    # Folder for the thumbnails a person needs for that choice. Holds originals: keep it private.
    review_folder: Path | None = None

    def __post_init__(self) -> None:
        if self.text not in TEXT_MODES:
            raise AnonymizitError(f"text must be one of {', '.join(TEXT_MODES)}")
        if self.voice not in VOICE_MODES:
            raise AnonymizitError(f"voice must be one of {', '.join(VOICE_MODES)}")
        if self.faces not in FACE_MODES:
            raise AnonymizitError(f"faces must be one of {', '.join(FACE_MODES)}")
        if self.gaps not in GAP_MODES:
            raise AnonymizitError(f"gaps must be one of {', '.join(GAP_MODES)}")
        if self.numbers not in NUMBER_MODES:
            raise AnonymizitError(f"numbers must be one of {', '.join(NUMBER_MODES)}")
        if self.macros not in MACRO_MODES:
            raise AnonymizitError(f"macros must be one of {', '.join(MACRO_MODES)}")
        if self.voice == "full":
            raise NotBuiltYet("voice='full' is planned and has no code yet. Use mute or mask")
        if self.hide_industry:
            raise NotBuiltYet("hide_industry is planned and has no code yet")
        self.keep_pictures = set(self.keep_pictures)
        if self.review_folder is not None:
            self.review_folder = Path(self.review_folder)
