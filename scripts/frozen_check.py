"""The two guards a build leg runs on its frozen STDF-Viewer-NG before keeping its installer.

Usage::

    python scripts/frozen_check.py modules <frozen executable>
    python scripts/frozen_check.py start <frozen executable> [--seconds N]

``modules`` fails unless every name in ``REQUIRED_MODULES`` is inside the frozen
executable. ``start`` launches the app offscreen and fails if it exits early.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import time
from pathlib import Path

REQUIRED_MODULES: tuple[str, ...] = (
    "deps.exporter.generator",
    "deps.temperature",
    "deps.dut_supersede",
    "deps._version",
    "PIL.Image",
    "xlsxwriter",
)

_QUOTED_NAME = re.compile(r"'([A-Za-z_][\w.]*)'")
_STOP_TIMEOUT = 10.0
_USAGE = "usage: frozen_check.py modules <frozen executable> | start <frozen executable> [--seconds N]"


class FrozenCheckError(RuntimeError):
    """A guard failed."""


def moduleNames(archiveListing: str) -> set[str]:
    """The quoted module names in PyInstaller's archive listing."""
    return set(_QUOTED_NAME.findall(archiveListing))


def missingModules(
    archiveListing: str, required: tuple[str, ...] = REQUIRED_MODULES
) -> tuple[str, ...]:
    """The required modules that are not in the listing, sorted."""
    inside = moduleNames(archiveListing)
    return tuple(sorted(name for name in required if name not in inside))


def frozenModuleListing(executable: str | Path) -> str:
    """PyInstaller's recursive archive listing of a frozen executable."""
    command = [
        sys.executable,
        "-m",
        "PyInstaller.utils.cliutils.archive_viewer",
        "-l",
        "-r",
        str(executable),
    ]
    try:
        result = subprocess.run(command, capture_output=True, text=True, check=False)
    except OSError as error:
        raise FrozenCheckError(f"cannot list {executable}: {error}") from error
    if result.returncode != 0:
        raise FrozenCheckError(f"cannot list {executable}: {result.stderr.strip()}")
    return result.stdout


def _stop(process: subprocess.Popen[str]) -> None:
    """End a process that is still running, waiting for it to be gone."""
    if process.poll() is not None:
        return
    process.terminate()
    try:
        process.communicate(timeout=_STOP_TIMEOUT)
    except subprocess.TimeoutExpired:
        process.kill()
        process.communicate()


def startOnce(command: list[str], seconds: float = 15.0, env: dict[str, str] | None = None) -> None:
    """Run ``command`` for ``seconds``; fail if it exits before then."""
    environment = {**os.environ, "QT_QPA_PLATFORM": "offscreen", **(env or {})}
    try:
        process = subprocess.Popen(
            command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, env=environment
        )
    except OSError as error:
        raise FrozenCheckError(f"cannot start {command[0]}: {error}") from error
    try:
        time.sleep(seconds)
        if process.poll() is not None:
            output = process.communicate(timeout=_STOP_TIMEOUT)[0] or ""
            if process.returncode >= 0:
                how = f"exit code {process.returncode}"
            else:
                how = f"signal {-process.returncode}"
            raise FrozenCheckError(
                f"{command[0]} exited with {how} within {seconds:g} seconds:\n{output.strip()}"
            )
    finally:
        _stop(process)
    print(f"{command[0]} was still running after {seconds:g} seconds")


def _runModules(executable: str) -> int:
    try:
        missing = missingModules(frozenModuleListing(executable))
    except FrozenCheckError as error:
        print(f"::error::{error}")
        return 1
    for name in missing:
        print(f"::error::module missing from the frozen app: {name}")
    if missing:
        return 1
    print(f"{len(REQUIRED_MODULES)} modules found inside {executable}")
    return 0


def _runStart(argv: list[str]) -> int:
    seconds = 15.0
    options = argv[1:]
    if options[:1] == ["--seconds"]:
        if len(options) != 2:
            return _usage()
        try:
            seconds = float(options[1])
        except ValueError:
            return _usage()
    elif options:
        return _usage()
    try:
        startOnce([argv[0]], seconds=seconds)
    except FrozenCheckError as error:
        print(f"::error::{error}")
        return 1
    return 0


def _usage() -> int:
    print(_USAGE)
    return 2


def main(argv: list[str]) -> int:
    """Run one guard from the command line; 0 passed, 1 failed, 2 not understood."""
    if len(argv) >= 2 and argv[0] == "modules":
        return _runModules(argv[1])
    if len(argv) >= 2 and argv[0] == "start":
        return _runStart(argv[1:])
    return _usage()


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
