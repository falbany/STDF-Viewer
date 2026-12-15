"""deps.app_version — the git tag is the version's single source of truth (NG#3)."""

import io
import json
import re
import sys
import types
import urllib.error
from pathlib import Path

import pytest

from deps import app_version

ROOT = Path(__file__).resolve().parent.parent


class TestCurrentVersion:
    def test_reads_what_hatch_vcs_wrote(self, monkeypatch):
        generated = types.ModuleType("deps._version")
        generated.__version__ = "4.1.1.dev12+g1a2b3c4"
        monkeypatch.setitem(sys.modules, "deps._version", generated)
        assert app_version.currentVersion() == "4.1.1.dev12+g1a2b3c4"

    def test_a_tree_that_was_never_built_gets_the_fallback(self, monkeypatch):
        monkeypatch.setitem(sys.modules, "deps._version", None)
        assert app_version.currentVersion() == "0.0.0-dev"


class TestNoTypedVersion:
    def test_the_script_has_no_version_number(self):
        source = (ROOT / "STDF-Viewer.py").read_text(encoding="utf-8")
        assert re.search(r'^Version\s*=\s*["\']V?\d', source, re.MULTILINE) is None
        assert 'Version = f"V{currentVersion()}"' in source

    def test_pyproject_has_no_version_number(self):
        pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
        assert re.search(r'^version\s*=\s*"\d', pyproject, re.MULTILINE) is None

    def test_the_script_shows_the_derived_version(self, main_window_module):
        assert main_window_module.Version == f"V{app_version.currentVersion()}"


def _http_error(code: int) -> urllib.error.HTTPError:
    return urllib.error.HTTPError("https://example.invalid", code, "error", {}, None)


def _serving(payload: dict):
    return lambda url: io.BytesIO(json.dumps(payload).encode())


def _failing(error: Exception, asked: list | None = None):
    def urlopen(url):
        if asked is not None:
            asked.append(url)
        raise error

    return urlopen


class TestVersionNumbers:
    @pytest.mark.parametrize("text, expected", [
        ("V4.1.0", (4, 1, 0)),
        ("v4.1.0", (4, 1, 0)),
        ("4.1.0", (4, 1, 0)),
        ("4.1.1.dev12+g1a2b3c4", (4, 1, 1)),
        ("V0.0.0-dev", (0, 0, 0)),
        ("4.1", None),
        ("nightly", None),
        ("", None),
    ])
    def test_first_three_numbers_or_nothing(self, text, expected):
        assert app_version.versionNumbers(text) == expected


class TestIsNewer:
    def test_a_newer_release_is_offered(self):
        assert app_version.isNewer("v4.1.1", "V4.1.0") is True

    def test_a_development_build_is_not_sent_backwards(self):
        assert app_version.isNewer("v4.1.0", "V4.1.1.dev12+g1a2b3c4") is False

    def test_same_version(self):
        assert app_version.isNewer("v4.1.0", "V4.1.0") is False

    def test_a_release_tag_that_cannot_be_read_is_not_offered(self):
        assert app_version.isNewer("nightly", "V4.1.0") is False


class TestLatestRelease:
    RELEASE = {"tag_name": "v4.1.0", "body": "the notes", "html_url": "https://example.invalid/v4.1.0"}

    def test_a_repository_without_a_release_gives_none(self):
        assert app_version.latestRelease(_failing(_http_error(404))) is None

    def test_reads_tag_notes_and_link(self):
        assert app_version.latestRelease(_serving(self.RELEASE)) == ("v4.1.0", "the notes", "https://example.invalid/v4.1.0")

    def test_a_release_without_notes_does_not_crash(self):
        assert app_version.latestRelease(_serving({**self.RELEASE, "body": None})) == ("v4.1.0", "", "https://example.invalid/v4.1.0")

    def test_it_asks_ng(self):
        asked: list = []
        app_version.latestRelease(_failing(_http_error(404), asked))
        assert asked == ["https://api.github.com/repos/falbany/STDF-Viewer-NG/releases/latest"]

    def test_other_failures_are_not_hidden(self):
        with pytest.raises(urllib.error.HTTPError):
            app_version.latestRelease(_failing(_http_error(500)))
