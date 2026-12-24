"""Gets the GLiNER model, once. Run: python -m anonymizit.download

This is the only code here that uses the network, and nothing else calls it.
"""

from __future__ import annotations

import hashlib
import http.client
import os
import sys
import tempfile
import urllib.request
from pathlib import Path

from .errors import AnonymizitError

# One fixed version, so that everybody gets the same results. The numbers are the size and the SHA-256 of each file.
SOURCE = "https://huggingface.co/onnx-community/gliner_multi_pii-v1/resolve/2e0397a7e8a250d76c37122232b3cbde42c8d629/"
FILES = {
    "tokenizer.json": ("tokenizer.json", 16_331_948, "914bd3c8fb7b525af9e23b60d0ec7b1248ddb2b99014efd9c02ebeb022f8cab7"),
    "model.onnx": ("onnx/model_fp16.onnx", 579_717_643, "e756837e13d16ef832f6cd9fca473c2c3dd1eb232cab13e6443d958d608e797b"),
}


def folder() -> Path:
    """Where the model is kept. ANONYMIZIT_MODELS names another place."""
    return Path(os.environ.get("ANONYMIZIT_MODELS") or Path.home() / ".cache" / "anonymizit") / "gliner_multi_pii-v1"


def ready() -> bool:
    try:
        return all((folder() / name).stat().st_size == size for name, (_, size, _) in FILES.items())
    except (OSError, RuntimeError):  # RuntimeError: this user has no home folder
        return False


def _digest(path: Path) -> str:
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def _get(name: str) -> None:
    source, size, digest = FILES[name]
    # Under a name of its own until it is whole and checked, also when somebody starts this twice.
    handle, part = tempfile.mkstemp(prefix=name + ".", suffix=".part", dir=folder())
    part, done = Path(part), 0
    try:
        with os.fdopen(handle, "wb") as file, urllib.request.urlopen(SOURCE + source, timeout=60) as answer:
            while done <= size and (block := answer.read(1 << 20)):
                file.write(block)
                done += len(block)
                print(f"\r{name}: {done / 1e6:,.0f} of {size / 1e6:,.0f} MB", end="", file=sys.stderr)
        print(file=sys.stderr)
        if _digest(part) != digest:
            raise AnonymizitError(f"{name} did not arrive as expected, so it was thrown away. Try again")
        part.chmod(0o644)
        part.replace(folder() / name)
    finally:
        part.unlink(missing_ok=True)


def main() -> int:
    try:
        folder().mkdir(parents=True, exist_ok=True)
        for name, (_, _, digest) in FILES.items():
            path = folder() / name
            if not path.exists() or _digest(path) != digest:
                _get(name)
    except (AnonymizitError, OSError, RuntimeError, http.client.HTTPException) as error:
        print(f"anonymizit: the model could not be fetched. {error}", file=sys.stderr)
        return 1
    print(f"The model is ready in {folder()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
