"""The About box's "Check For Updates" (NG#3): it asks NG, and it does not mislead."""

import types
from pathlib import Path

import pytest

from deps import app_version

MAIN_SCRIPT = Path(__file__).resolve().parent.parent / "STDF-Viewer.py"
LATEST = "You're using the latest version."
RELEASE = app_version.LatestRelease("v4.1.0", "the notes", "https://example.invalid/v4.1.0")


class FakeMessageBox:
    """Records what checkNewVersion shows instead of opening a window."""

    shown: list[tuple[str, str]] = []

    class ButtonRole:  # the enum checkNewVersion names when it adds its button
        NoRole = "NoRole"

    def __init__(self, parent):
        self.text = ""
        self.informative = ""

    def setWindowFlag(self, *args):
        pass

    def setTextFormat(self, *args):
        pass

    def setText(self, text):
        self.text = text

    def setInformativeText(self, text):
        self.informative = text

    def addButton(self, *args):
        pass

    def exec_(self):
        FakeMessageBox.shown.append((self.text, self.informative))


@pytest.fixture()
def dialogs(main_window_module, monkeypatch):
    FakeMessageBox.shown = []
    monkeypatch.setattr(main_window_module, "QMessageBox", FakeMessageBox)
    return FakeMessageBox


def _click(main_window_module, monkeypatch, latest):
    monkeypatch.setattr(main_window_module, "latestRelease", lambda: latest)
    main_window_module.MyWindow.checkNewVersion(types.SimpleNamespace(tr=str))


class TestCheckForUpdates:
    def test_no_release_yet_says_latest(self, main_window_module, monkeypatch, dialogs):
        _click(main_window_module, monkeypatch, None)
        assert dialogs.shown == [(LATEST, "")]

    def test_newer_release_shows_tag_link_and_notes(self, main_window_module, monkeypatch, dialogs):
        monkeypatch.setattr(main_window_module, "Version", "V4.0.0")
        _click(main_window_module, monkeypatch, RELEASE)
        ((text, informative),) = dialogs.shown
        assert "v4.1.0 is available!" in text
        assert "https://example.invalid/v4.1.0" in text
        assert informative == "Change List:\n\nthe notes"

    def test_development_build_ahead_of_the_release_says_latest(self, main_window_module, monkeypatch, dialogs):
        monkeypatch.setattr(main_window_module, "Version", "V4.1.1.dev12+g1a2b3c4")
        _click(main_window_module, monkeypatch, RELEASE)
        assert dialogs.shown == [(LATEST, "")]

    def test_same_version_says_latest(self, main_window_module, monkeypatch, dialogs):
        monkeypatch.setattr(main_window_module, "Version", "V4.1.0")
        _click(main_window_module, monkeypatch, RELEASE)
        assert dialogs.shown == [(LATEST, "")]

    def test_a_release_tag_that_cannot_be_read_says_latest(self, main_window_module, monkeypatch, dialogs):
        monkeypatch.setattr(main_window_module, "Version", "V4.1.0")
        _click(main_window_module, monkeypatch, RELEASE._replace(tag="nightly"))
        assert dialogs.shown == [(LATEST, "")]

    def test_a_failure_says_it_cannot_connect(self, main_window_module, monkeypatch, dialogs):
        def offline():
            raise OSError("offline")

        monkeypatch.setattr(main_window_module, "latestRelease", offline)
        main_window_module.MyWindow.checkNewVersion(types.SimpleNamespace(tr=str))
        ((text, informative),) = dialogs.shown
        assert text == "Cannot connect to Github"
        assert "offline" in informative


def test_the_update_check_no_longer_asks_upstream():
    source = MAIN_SCRIPT.read_text(encoding="utf-8")
    assert "repos/noonchen/STDF-Viewer/releases" not in source
