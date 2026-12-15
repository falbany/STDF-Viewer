"""Fixtures shared by the whole suite."""

import importlib.util
import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

MAIN_SCRIPT = Path(__file__).resolve().parent.parent / "STDF-Viewer.py"


@pytest.fixture(scope="module")
def main_window_module():
    """Import the dashed-name STDF-Viewer.py via importlib (main-guarded,
    offscreen-safe) to exercise the real MyWindow methods."""
    spec = importlib.util.spec_from_file_location("stdf_viewer_main_mod", MAIN_SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module
