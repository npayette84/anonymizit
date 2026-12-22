import io
import warnings

import pytest
from PIL import Image, ImageDraw

warnings.filterwarnings("ignore")

NAMES = ["Boreal Freight Demo Inc. | BFD", "person: Marie Tremblay", "person: Paul Gagnon", "Zentrix Corp"]


@pytest.fixture
def picture():
    def make(colour="#c22", size=(300, 120), **save):
        image = Image.new("RGB", size, colour)
        ImageDraw.Draw(image).ellipse((10, 10, 80, 80), fill="white")
        out = io.BytesIO()
        image.save(out, save.pop("format", "PNG"), **save)
        out.seek(0)
        return out

    return make


@pytest.fixture
def options():
    """Fixed patterns and a list, so these tests need no language model and run fast."""
    return {"known_names": list(NAMES), "find_names": False, "ocr": False}
