class LazycreatError(Exception):
    """Base error shown by the CLI without exposing browser internals."""


class BrowserConnectionError(LazycreatError):
    pass


class AuthenticationRequiredError(LazycreatError):
    pass


class SiteCapabilityError(LazycreatError):
    pass
