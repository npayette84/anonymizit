"""anonymizit: anonymize documents and videos on your own computer."""

from .errors import LeakFound, NotBuiltYet, Unsupported, AnonymizitError
from .pipeline import Result, anonymize
from .settings import Settings

__version__ = "0.10.0"
__all__ = [
    "LeakFound",
    "NotBuiltYet",
    "Result",
    "Settings",
    "Unsupported",
    "AnonymizitError",
    "anonymize",
]
