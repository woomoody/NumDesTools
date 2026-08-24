class LazycreatError(Exception):
    """Base error surfaced by the backend."""


class BrowserConnectionError(LazycreatError):
    pass


class AuthenticationRequiredError(LazycreatError):
    pass
