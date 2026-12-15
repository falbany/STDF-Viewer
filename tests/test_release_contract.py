"""What a release promises (NG#3): the installers the build names are the ones the release
job accepts, a release installer is named after its tag, and the procedure keeps both ways
of re-running a Mac leg that got no machine."""

import os
import subprocess
import textwrap
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / ".github" / "workflows" / "build.yml"
RELEASE = ROOT / ".github" / "workflows" / "release.yml"
PROCEDURE = ROOT / "docs" / "ng" / "RELEASING.md"
# each leg: the runner's OS, what uname prints there, the installer before it is named,
# and the end of its name (design C12)
LEGS = [
    ("macOS", "arm64", "build_tools/STDF-Viewer-macos.dmg", "macOS-arm64.dmg"),
    ("macOS", "x86_64", "build_tools/STDF-Viewer-macos.dmg", "macOS-intel.dmg"),
    ("Linux", "x86_64", "build_tools/STDF-Viewer-emptyDEB.deb", "ubuntu.deb"),
    ("Windows", "x86_64", "STDF_Viewer_win.zip", "win10.zip"),
]
LEG_NAMES = ["macOS-arm64", "macOS-intel", "ubuntu", "win10"]


def _shellBlock(path: Path, starts: str, ends: str) -> str:
    """The lines of a workflow file, from the one starting with ``starts`` to the one ``ends``."""
    lines = path.read_text(encoding="utf-8").splitlines()
    first = next(i for i, line in enumerate(lines) if line.strip().startswith(starts))
    last = next(i for i in range(first, len(lines)) if lines[i].strip() == ends)
    return textwrap.dedent("\n".join(lines[first:last + 1])) + "\n"


def _run(script: str, cwd: Path, **environment: str) -> subprocess.CompletedProcess[str]:
    """Run ``script`` the way GitHub runs the shell steps of a workflow."""
    return subprocess.run(
        ["bash", "-e", "-o", "pipefail", "-c", script],
        cwd=cwd, env={**os.environ, **environment}, check=False, capture_output=True, text=True,
    )


def _namedInstaller(work: Path, runner_os: str, machine: str, installer: str, **names: str) -> str:
    """The name the build's "Name the installer" step gives one leg's installer."""
    (work / installer).parent.mkdir(parents=True, exist_ok=True)
    (work / installer).write_bytes(b"installer")
    fake_bin = work / "bin"
    fake_bin.mkdir(exist_ok=True)
    (fake_bin / "uname").write_text(f'#!/bin/sh\necho "{machine}"\n')
    (fake_bin / "uname").chmod(0o755)
    result = _run(
        _shellBlock(BUILD, "mkdir -p upload", "ls -la upload"),
        work,
        PATH=f"{fake_bin}{os.pathsep}{os.environ['PATH']}",
        RUNNER_OS=runner_os,
        **names,
    )
    assert result.returncode == 0, result.stderr
    (produced,) = (work / "upload").iterdir()
    return produced.name


def _releaseJob(dist: Path) -> subprocess.CompletedProcess[str]:
    """The release job's check of the four installers, in the folder it downloads them to."""
    return _run(_shellBlock(RELEASE, "for suffix in", "done"), dist)


class TestTheInstallersAReleaseGets:
    def test_the_four_installers_of_a_tag_build_pass_the_release_job(self, tmp_path):
        dist = tmp_path / "dist"
        dist.mkdir()
        for runner_os, machine, installer, _ in LEGS:
            name = _namedInstaller(tmp_path / f"leg-{runner_os}-{machine}", runner_os, machine, installer,
                                   APP_VERSION="0.0.1", RELEASE_NAME="v0.0.1")
            (dist / name).write_bytes(b"installer")
        result = _releaseJob(dist)
        assert result.returncode == 0, result.stdout
        assert "::error" not in result.stdout

    @pytest.mark.parametrize("runner_os, machine, installer, suffix", LEGS, ids=LEG_NAMES)
    def test_a_release_installer_is_named_after_its_tag(self, tmp_path, runner_os, machine, installer, suffix):
        name = _namedInstaller(tmp_path, runner_os, machine, installer, APP_VERSION="0.0.1", RELEASE_NAME="v0.0.1")
        assert name == f"STDF-Viewer-v0.0.1-64bit-{suffix}"

    @pytest.mark.parametrize("runner_os, machine, installer", [leg[:3] for leg in LEGS], ids=LEG_NAMES)
    def test_any_other_build_is_named_after_the_derived_version(self, tmp_path, runner_os, machine, installer):
        version = "0.0.0.dev721+g1a2b3c4"
        name = _namedInstaller(tmp_path, runner_os, machine, installer, APP_VERSION=version, RELEASE_NAME="")
        assert name.startswith(f"STDF-Viewer-{version}-64bit-")


def test_the_release_workflow_hands_its_tag_to_the_build():
    assert "release-name: ${{ github.ref_name }}" in RELEASE.read_text(encoding="utf-8")
    build = BUILD.read_text(encoding="utf-8")
    assert "release-name:" in build
    assert build.count("RELEASE_NAME: ${{ inputs.release-name }}") == 2


class TestTheVersionOfAReleaseBuild:
    @pytest.mark.parametrize("version, release_name, accepted", [
        ("0.0.1", "v0.0.1", True),
        ("0.0.2.dev0+g1a2b3c4", "v0.0.1", False),
        ("0.0.0.dev721+g1a2b3c4", "", True),
    ], ids=["the tag", "the next version", "not a release"])
    def test_a_release_build_must_derive_its_tag(self, tmp_path, version, release_name, accepted):
        """The check at the end of "Read the application version", for one derived version."""
        script = f"app_version='{version}'\n" + _shellBlock(BUILD, "release_version=", "fi")
        result = _run(script, tmp_path, RELEASE_NAME=release_name)
        assert (result.returncode == 0) is accepted
        assert ("::error::" in result.stdout) is not accepted


class TestTheReleasingProcedure:
    def test_it_keeps_both_ways_to_rerun_a_mac_leg_that_got_no_machine(self):
        procedure = PROCEDURE.read_text(encoding="utf-8")
        assert "`gh run rerun <id> --failed`" in procedure
        assert "gh run rerun <id>`" in procedure
