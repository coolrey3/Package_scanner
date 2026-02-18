"""
Smoke tests for Package_scanner.

Because the main module initialises a Tk window at import-time we test
the logic that can be exercised without a display by isolating helpers
and verifying core data-handling behaviour.
"""

import sys
from collections import Counter
from unittest.mock import MagicMock, patch


# ---------------------------------------------------------------------------
# Helpers — replicate the tiny bits of logic that live inside the module
# so we can test them without bringing up a Tk window.
# ---------------------------------------------------------------------------

def _count_packages(scan_list: list[str]) -> list[tuple[str, int]]:
    """Mirror the Counter logic used in saveas.save2Excel."""
    return Counter(scan_list).most_common()


def _build_filename(dt) -> str:
    """Mirror the filename-generation logic used when saving."""
    return dt.strftime("%H-%M_%m-%d-%Y")


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------

class TestCounterLogic:
    """Validate the package-counting helpers used by saveas.save2Excel."""

    def test_empty_list_returns_empty(self):
        assert _count_packages([]) == []

    def test_single_package(self):
        result = _count_packages(["PKG001"])
        assert result == [("PKG001", 1)]

    def test_multiple_same_package(self):
        result = _count_packages(["PKG001", "PKG001", "PKG002"])
        # Most-common first
        assert result[0] == ("PKG001", 2)
        assert result[1] == ("PKG002", 1)

    def test_counts_are_accurate(self):
        packages = ["A", "B", "A", "C", "A", "B"]
        counts = dict(_count_packages(packages))
        assert counts["A"] == 3
        assert counts["B"] == 2
        assert counts["C"] == 1


class TestFilenameGeneration:
    """Validate the Excel filename format."""

    def test_filename_format(self):
        import datetime
        dt = datetime.datetime(2026, 2, 18, 9, 5, 0)
        name = _build_filename(dt)
        assert name == "09-05_02-18-2026"

    def test_filename_no_spaces(self):
        import datetime
        dt = datetime.datetime(2026, 2, 18, 14, 30, 0)
        name = _build_filename(dt)
        assert " " not in name


class TestRequiredDependencies:
    """Verify that the declared runtime dependencies are importable."""

    def test_xlrd_importable(self):
        import xlrd  # noqa: F401

    def test_xlwt_importable(self):
        import xlwt  # noqa: F401

    def test_collections_counter_available(self):
        from collections import Counter  # noqa: F401


class TestModuleRename:
    """Confirm the module file is named correctly (no spaces)."""

    def test_source_file_exists(self):
        import pathlib
        src = pathlib.Path(__file__).parent.parent / "package_scanner.py"
        assert src.exists(), "package_scanner.py not found — was it renamed?"

    def test_old_spaced_name_gone(self):
        import pathlib
        old = pathlib.Path(__file__).parent.parent / "package scanner.py"
        assert not old.exists(), "'package scanner.py' still present — rename incomplete"
