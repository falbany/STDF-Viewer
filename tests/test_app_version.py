"""deps.app_version — the git tag is the version's single source of truth (NG#3)."""

import re
import sys
import types
from pathlib import Path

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
