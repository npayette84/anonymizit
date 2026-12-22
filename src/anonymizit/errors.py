class AnonymizitError(Exception):
    """Base class for every error anonymizit raises on purpose."""


class Unsupported(AnonymizitError):
    """The file holds something anonymizit cannot clean, so it is refused, not passed through."""


class NotBuiltYet(AnonymizitError):
    """The setting is in the design but has no code yet."""


class LeakFound(AnonymizitError):
    """The final check still found an original value. No output file is left behind."""
