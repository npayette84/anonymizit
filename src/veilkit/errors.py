class VeilkitError(Exception):
    """Base class for every error veilkit raises on purpose."""


class Unsupported(VeilkitError):
    """The file holds something veilkit cannot clean, so it is refused, not passed through."""


class NotBuiltYet(VeilkitError):
    """The setting is in the design but has no code yet."""


class LeakFound(VeilkitError):
    """The final check still found an original value. No output file is left behind."""
