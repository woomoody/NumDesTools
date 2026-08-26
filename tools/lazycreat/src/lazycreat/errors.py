class LazycreatError(Exception):
    """Base error surfaced by the backend."""


class BrowserConnectionError(LazycreatError):
    pass


class AuthenticationRequiredError(LazycreatError):
    pass


class GenerationError(LazycreatError):
    """Generation did not produce a usable media URL."""


class DownloadError(LazycreatError):
    """A usable media URL could not be downloaded or validated."""
