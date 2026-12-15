"""Which tags may be released (NG#3).

Usage::

    python3 scripts/release_guard.py <tag> [tagAtHead]

``tagAtHead`` is what ``git describe --tags --exact-match HEAD`` prints, empty when
the checked-out commit carries no tag. The file also runs on a runner's Python 3.10.
"""

from __future__ import annotations

import re
import sys

_TAG = re.compile(r"^v(\d+)\.(\d+)\.(\d+)$")
_NOT_A_VERSION = "tag '{tag}' is not v followed by three numbers, as in v4.1.0"
_NOT_AT_HEAD = ("tag '{tag}' is not on the checked-out commit ({found}): "
                "fetch the full history, or move the tag")
_USAGE = "usage: release_guard.py <tag> [tagAtHead]"


def tagVersion(tag: str) -> str | None:
    """The version a release tag names, or ``None`` for any other tag."""
    if _TAG.match(tag) is None:
        return None
    return tag[1:]


def guard(tag: str, tagAtHead: str) -> list[str]:
    """The reasons that forbid releasing ``tag``; empty when all is well."""
    problems = []
    version = tagVersion(tag)
    if version is None:
        problems.append(_NOT_A_VERSION.format(tag=tag))
    if tagAtHead != tag:
        found = f"found '{tagAtHead}'" if tagAtHead else "found no tag"
        problems.append(_NOT_AT_HEAD.format(tag=tag, found=found))
    return problems


def main(argv: list[str]) -> int:
    """Check one tag; 0 releasable, 1 refused, 2 not understood."""
    if not argv or len(argv) > 2:
        print(_USAGE)
        return 2
    problems = guard(argv[0], argv[1] if len(argv) == 2 else "")
    for problem in problems:
        print(f"::error::{problem}")
    if problems:
        return 1
    print(f"tag {argv[0]} is releasable: version {tagVersion(argv[0])}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
