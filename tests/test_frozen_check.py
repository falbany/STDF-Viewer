"""scripts.frozen_check — the two guards a build leg runs on its frozen app (NG#3)."""

import os
import sys
import time

import pytest

from scripts import frozen_check

LISTING = (
    " 1, 17, 1023, 'PIL'\n"
    " 0, 1040, 6536, 'PIL.Image'\n"
    " 0, 7576, 10272, 'deps.exporter.generator'\n"
    " 3, 90, 511, 'pyi_rth_pkgutil'\n"
    " lib-dynload/_sqlite3.cpython-313-x86_64-linux-gnu.so\n"
)
COMPLETE = "".join(f" 0, 1, 2, '{name}'\n" for name in frozen_check.REQUIRED_MODULES)


def _sleeper(code: str) -> list[str]:
    return [sys.executable, "-c", code]


class TestMissingModules:
    def test_missing_modules_names_what_is_absent(self):
        assert frozen_check.missingModules(LISTING, ("PIL.Image", "deps.temperature")) == ("deps.temperature",)

    def test_nothing_missing(self):
        assert frozen_check.missingModules(LISTING, ("PIL.Image", "deps.exporter.generator")) == ()

    def test_a_mere_package_entry_does_not_count(self):
        assert frozen_check.missingModules(" 1, 17, 1023, 'deps'\n", ("deps.temperature",)) == ("deps.temperature",)

    def test_a_complete_listing_has_nothing_missing(self):
        assert frozen_check.missingModules(COMPLETE) == ()


class TestModuleNames:
    def test_quoted_names_are_modules_and_bare_paths_are_not(self):
        names = frozen_check.moduleNames(LISTING)
        assert {"PIL", "PIL.Image", "deps.exporter.generator", "pyi_rth_pkgutil"} <= names
        assert not any("lib-dynload" in name for name in names)


class TestStartOnce:
    def test_an_app_that_stays_up_passes_and_is_stopped(self, tmp_path):
        pid_file = tmp_path / "pid"
        code = f"import os, time, pathlib; pathlib.Path({str(pid_file)!r}).write_text(str(os.getpid())); time.sleep(60)"
        frozen_check.startOnce(_sleeper(code), seconds=0.5)
        pid = int(pid_file.read_text())
        deadline = time.time() + 5
        while time.time() < deadline:
            try:
                os.kill(pid, 0)
            except ProcessLookupError:
                return
            time.sleep(0.1)
        pytest.fail("the app was left running")

    def test_an_app_that_exits_early_fails_with_code_and_output(self):
        with pytest.raises(frozen_check.FrozenCheckError) as raised:
            frozen_check.startOnce(_sleeper("import sys; print('boom'); sys.exit(3)"), seconds=0.5)
        message = str(raised.value)
        assert "3" in message and "boom" in message

    def test_a_missing_executable_fails_clearly(self, tmp_path):
        with pytest.raises(frozen_check.FrozenCheckError, match="nope"):
            frozen_check.startOnce([str(tmp_path / "nope")], seconds=0.5)

    def test_the_app_runs_with_the_offscreen_qt_platform(self, tmp_path):
        seen = tmp_path / "env.txt"
        code = f"import os, time, pathlib; pathlib.Path({str(seen)!r}).write_text(os.environ.get('QT_QPA_PLATFORM', '')); time.sleep(60)"
        frozen_check.startOnce(_sleeper(code), seconds=0.5)
        assert seen.read_text() == "offscreen"


class TestCommandLine:
    def test_modules_passes_when_everything_is_inside(self, capsys, monkeypatch):
        monkeypatch.setattr(frozen_check, "frozenModuleListing", lambda executable: COMPLETE)
        assert frozen_check.main(["modules", "dist/app"]) == 0
        assert "6 modules found inside dist/app" in capsys.readouterr().out

    def test_modules_fails_and_names_the_missing_ones(self, capsys, monkeypatch):
        monkeypatch.setattr(frozen_check, "frozenModuleListing", lambda executable: " 1, 17, 1023, 'PIL'\n")
        assert frozen_check.main(["modules", "dist/app"]) == 1
        out = capsys.readouterr().out
        assert out.startswith("::error::") and "deps._version" in out

    def test_unknown_command_fails_with_usage(self, capsys):
        assert frozen_check.main([]) == 2
        assert "usage" in capsys.readouterr().out
