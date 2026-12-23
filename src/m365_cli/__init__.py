"""m365-cli: modular, token-efficient Microsoft 365 automation (Outlook on the web and Teams web)."""

from importlib.metadata import version as _pkg_version

__all__ = ["__version__"]


def __getattr__(name: str) -> str:
    """Resolve package metadata lazily so CLI startup skips scanning site-packages."""
    if name == "__version__":
        val = _pkg_version("m365-cli")
        globals()["__version__"] = val
        return val
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
