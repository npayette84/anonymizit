"""A font for the test pages: one that is there on Linux, one that is there on a Mac."""

from pathlib import Path

PLACES = (
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)
FONT = next((p for p in PLACES if Path(p).exists()), PLACES[0])
