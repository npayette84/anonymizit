"""Which pictures go and which a person chose to keep."""

from __future__ import annotations

import hashlib
import html
import io

from PIL import Image

from .settings import Settings


def picture_id(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:10]


class ReviewSheet:
    """A page with a thumbnail of every covered picture. It shows originals, so it stays private."""

    def __init__(self, settings: Settings, rows: dict[str, tuple[str, bool]]) -> None:
        self.folder = settings.review_folder
        self.rows = rows  # those of the files before stay on the page

    def add(self, data: bytes, why: str) -> str:
        name = picture_id(data)
        if name in self.rows or self.folder is None:
            self.rows.setdefault(name, (why, False))
            return name
        self.folder.mkdir(parents=True, exist_ok=True)
        shown = False
        try:
            with Image.open(io.BytesIO(data)) as image:
                image.thumbnail((400, 400))
                image.convert("RGBA").save(self.folder / f"{name}.png")
                shown = True
        except (OSError, ValueError, Image.DecompressionBombError):
            pass
        self.rows[name] = (why, shown)
        return name

    def save(self) -> None:
        if self.folder is None or not self.rows:
            return
        self.folder.mkdir(parents=True, exist_ok=True)
        cards = "".join(
            f"<figure>{f'<img src={name}.png alt=>' if shown else '<p>No preview for this format</p>'}"
            f"<figcaption><code>{name}</code><br>{html.escape(why)}</figcaption></figure>"
            for name, (why, shown) in self.rows.items()
        )
        (self.folder / "pictures.html").write_text(
            "<!doctype html><meta charset=utf-8><title>Pictures to review</title>"
            "<style>body{font:16px system-ui;margin:2rem;max-width:70rem}figure{display:inline-block;margin:1rem;vertical-align:top}"
            "img{max-width:300px;border:1px solid #ccc}</style>"
            "<h1>Pictures to review</h1><p>These are the originals, so keep this folder private and delete it afterwards. "
            "Every picture here is covered in the result. To keep one that shows no logo, face or name, run anonymizit again with "
            "<code>--keep-picture</code> and its code.</p>" + cards,
            encoding="utf-8",
        )
