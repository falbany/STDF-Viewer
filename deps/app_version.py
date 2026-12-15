"""Application version and update check for STDF-Viewer-NG.

The version is never typed: hatch-vcs derives it from the git tag and writes
``deps/_version.py`` each time uv builds the project. A release is exactly its
tag; a development checkout gets the next version with a ``.dev`` suffix.
"""

from __future__ import annotations

FALLBACK_VERSION = "0.0.0-dev"  # a source tree uv never built (the README's manual pip install)


def currentVersion() -> str:
    """The version hatch-vcs derived, or ``FALLBACK_VERSION`` without the generated file."""
    try:
        from deps._version import __version__
    except ImportError:
        return FALLBACK_VERSION
    return __version__
