"""Application version and update check for STDF-Viewer-NG.

The version is never typed: hatch-vcs derives it from the git tag and writes
``deps/_version.py`` each time uv builds the project. A release is exactly its
tag; a development checkout gets the next version with a ``.dev`` suffix.
"""

from __future__ import annotations

import json
import re
import urllib.error
from collections.abc import Callable
from typing import Any, NamedTuple
from urllib.request import urlopen

FALLBACK_VERSION = "0.0.0-dev"  # a source tree uv never built (the README's manual pip install)
RELEASES_LATEST_URL = "https://api.github.com/repos/falbany/STDF-Viewer-NG/releases/latest"

_THREE_NUMBERS = re.compile(r"^\s*[vV]?(\d+)\.(\d+)\.(\d+)")


class LatestRelease(NamedTuple):
    """What "Check For Updates" needs to know about a release."""

    tag: str
    notes: str
    url: str


def currentVersion() -> str:
    """The version hatch-vcs derived, or ``FALLBACK_VERSION`` without the generated file."""
    try:
        from deps._version import __version__
    except ImportError:
        return FALLBACK_VERSION
    return __version__


def versionNumbers(text: str) -> tuple[int, int, int] | None:
    """The first three numbers of a version string, or ``None`` when there are not three."""
    match = _THREE_NUMBERS.match(text)
    if match is None:
        return None
    return (int(match.group(1)), int(match.group(2)), int(match.group(3)))


def isNewer(latestTag: str, current: str) -> bool:
    """Whether the release is newer than the running version; ``False`` if either cannot be read."""
    latest = versionNumbers(latestTag)
    mine = versionNumbers(current)
    if latest is None or mine is None:
        return False
    return latest > mine


def latestRelease(
    urlopen: Callable[[str], Any] = urlopen,
    url: str = RELEASES_LATEST_URL,
) -> LatestRelease | None:
    """The latest published release, or ``None`` while the repository has none (HTTP 404)."""
    try:
        response = urlopen(url)
    except urllib.error.HTTPError as error:
        if error.code == 404:
            return None
        raise
    data = json.loads(response.read())
    return LatestRelease(
        tag=data["tag_name"],
        notes=data.get("body") or "",
        url=data["html_url"],
    )
