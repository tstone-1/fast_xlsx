"""Tests for ``sheet_view``: how a sheet looks and behaves when the workbook is opened.

Every accepted key is checked in the written XML, against a control written by
the same call without ``sheet_view``, which must not carry the fragment. The
display keys are in the sheet's ``<sheetView>``; the sheet state keys are in
``xl/workbook.xml`` (``activeTab``, ``firstSheet``, ``state``) and in each
sheet's ``tabSelected``.
"""

from __future__ import annotations

import re
import warnings
import zipfile
from pathlib import Path
from types import MappingProxyType
from typing import Any
from xml.etree import ElementTree as ET

import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo import ExportOptions
from xlsxturbo.types import SheetViewOptions

SHEET = "xl/worksheets/sheet1.xml"
WORKBOOK = "xl/workbook.xml"


def _frame() -> pd.DataFrame:
    """Two columns, five rows, one zero."""
    return pd.DataFrame({"Name": list("abcde"), "Score": [1, 0, 3, 4, 5]})


def _part(path: str | Path, part: str) -> str:
    """One part of the written package, as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(part).decode("utf-8")


def _sheet(path: str | Path, n: int) -> str:
    """The n-th worksheet part, counted from 1."""
    return _part(path, f"xl/worksheets/sheet{n}.xml")


def _book_view(path: str | Path) -> str:
    """The ``<workbookView>`` element of the workbook."""
    match = re.search(r"<workbookView [^>]*/>", _part(path, WORKBOOK))
    assert match, "no workbookView element"
    return match.group(0)


# (key, value, fragment that the key must write into the sheet)
ACCEPTED: list[tuple[str, Any, str]] = [
    ("hidden_rows", ["2"], 'hidden="1"'),
    ("hidden_columns", ["B"], 'hidden="1"'),
    ("default_row_height", 21, 'defaultRowHeight="21"'),
    ("hide_unused_rows", True, 'zeroHeight="1"'),
    ("zoom", 10, 'zoomScale="10" zoomScaleNormal="10"'),
    ("zoom", 400, 'zoomScale="400" zoomScaleNormal="400"'),
    ("zoom", 150, 'zoomScale="150"'),
    ("show_gridlines", False, 'showGridLines="0"'),
    ("right_to_left", True, 'rightToLeft="1"'),
    ("view", "page_layout", 'view="pageLayout"'),
    ("view", "page_break_preview", 'view="pageBreakPreview"'),
    ("show_zeros", False, 'showZeros="0"'),
    ("selection", "B2:D5", '<selection activeCell="B2" sqref="B2:D5"/>'),
    ("selection", "c3", '<selection activeCell="C3" sqref="C3"/>'),
    # Lowercase is accepted and written in upper case.
    ("selection", "b2:d5", '<selection activeCell="B2" sqref="B2:D5"/>'),
    ("top_left_cell", "c10", 'topLeftCell="C10"'),
    ("selection", "XFD1048576", 'activeCell="XFD1048576"'),
    ("top_left_cell", "C10", 'topLeftCell="C10"'),
    ("top_left_cell", "B1", 'topLeftCell="B1"'),
    ("summary_rows_below", False, '<outlinePr summaryBelow="0"/>'),
    ("summary_columns_right", False, '<outlinePr summaryRight="0"/>'),
]


class TestEachKey:
    """Each display key reaches the XML, and the control without it does not."""

    @pytest.mark.parametrize(
        ("key", "value", "fragment"),
        ACCEPTED,
        ids=[f"{key}-{i}" for i, (key, *_rest) in enumerate(ACCEPTED)],
    )
    def test_key_is_written(self, key: str, value: Any, fragment: str, tmp_path: Path) -> None:
        """The key's fragment is in the sheet, and absent without sheet_view."""
        with_key = tmp_path / "with.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), with_key, sheet_view={key: value})  # type: ignore[misc]
        xlsxturbo.df_to_xlsx(_frame(), control)
        assert fragment in _part(with_key, SHEET)
        assert fragment not in _part(control, SHEET)

    def test_every_key_is_covered(self) -> None:
        """Every key of SheetViewOptions has a test that it is written."""
        elsewhere = {
            # TestFreezePanes, TestSheetState
            "freeze_panes_top_left_cell",
            "hidden",
            "active",
            "selected",
            "first_tab",
        }
        keys = set(SheetViewOptions.__annotations__)
        assert keys == {key for key, *_rest in ACCEPTED} | elsewhere

    def test_zoom_follows_the_view(self, tmp_path: Path) -> None:
        """The zoom is stored for the view the sheet opens in, as Excel stores it."""
        layout = tmp_path / "layout.xlsx"
        breaks = tmp_path / "breaks.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), layout, sheet_view={"view": "page_layout", "zoom": 75})
        xlsxturbo.df_to_xlsx(_frame(), breaks, sheet_view={"view": "page_break_preview", "zoom": 75})
        assert 'zoomScale="75" zoomScalePageLayoutView="75"' in _part(layout, SHEET)
        assert 'zoomScale="75" zoomScaleSheetLayoutView="75"' in _part(breaks, SHEET)

    def test_selection_and_top_left_cell_together(self, tmp_path: Path) -> None:
        """Both are written into one sheetView."""
        path = tmp_path / "both.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, sheet_view={"selection": "AA32", "top_left_cell": "AA32"})
        xml = _part(path, SHEET)
        assert 'topLeftCell="AA32"' in xml
        assert '<selection activeCell="AA32" sqref="AA32"/>' in xml

    def test_default_values_write_nothing(self, tmp_path: Path) -> None:
        """A key set to its default, and a key set to None, leave the sheet as it was."""
        path = tmp_path / "defaults.xlsx"
        control = tmp_path / "control.xlsx"
        view: Any = {
            "zoom": 100,
            "show_gridlines": True,
            "right_to_left": False,
            "view": "normal",
            "show_zeros": True,
            "top_left_cell": "A1",
            "hidden": False,
            "active": True,
            "first_tab": True,
            "selected": True,
            "selection": None,
        }
        xlsxturbo.df_to_xlsx(_frame(), path, sheet_view=view)
        xlsxturbo.df_to_xlsx(_frame(), control)
        assert _part(path, SHEET) == _part(control, SHEET)
        assert _part(path, WORKBOOK) == _part(control, WORKBOOK)

    def test_any_mapping_is_accepted(self, tmp_path: Path) -> None:
        """The option is annotated as a TypedDict; a read-only mapping works too."""
        path = tmp_path / "map.xlsx"
        view = MappingProxyType({"zoom": 120})
        xlsxturbo.df_to_xlsx(_frame(), path, sheet_view=view)  # type: ignore[arg-type]
        assert 'zoomScale="120"' in _part(path, SHEET)

    def test_the_shape_type_checks(self, tmp_path: Path) -> None:
        """'very_hidden' and a bool are both valid for 'hidden'; no ignore comment is needed."""
        hidden: SheetViewOptions = {"hidden": "very_hidden"}
        shown: SheetViewOptions = {"hidden": False, "active": True, "view": "page_break_preview"}
        path = tmp_path / "typed.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "A", {"sheet_view": hidden}), (_frame(), "B", {"sheet_view": shown})], path
        )
        assert 'state="veryHidden"' in _part(path, WORKBOOK)


# (sheet_view, exception class, regex the message must match)
REFUSED: list[tuple[Any, type[Exception], str]] = [
    ({"zom": 100}, xlsxturbo.ConfigurationError, r"unknown option 'zom'\. Valid: zoom, show_gridlines"),
    ({"zoom": 9}, xlsxturbo.ConfigurationError, r"'zoom' must be between 10 and 400, got 9$"),
    ({"zoom": 401}, xlsxturbo.ConfigurationError, r"'zoom' must be between 10 and 400, got 401$"),
    ({"zoom": 0}, xlsxturbo.ConfigurationError, r"'zoom' must be between 10 and 400, got 0$"),
    ({"zoom": -100}, xlsxturbo.ConfigurationError, r"'zoom' must be between 10 and 400, got -100$"),
    ({"zoom": 150.0}, xlsxturbo.ConfigurationTypeError, r"'zoom' must be an integer, got float"),
    ({"zoom": True}, xlsxturbo.ConfigurationTypeError, r"'zoom' must be an integer, got bool"),
    ({"zoom": "150"}, xlsxturbo.ConfigurationTypeError, r"'zoom' must be an integer, got str"),
    (
        {"zoom": 10**30},
        xlsxturbo.ConfigurationError,
        r"'zoom' must be between 10 and 400, got an integer far outside that range",
    ),
    ({"hidden_rows": "2:4"}, xlsxturbo.ConfigurationTypeError, "hidden_rows.*sequence"),
    ({"hidden_rows": [2]}, xlsxturbo.ConfigurationTypeError, "hidden_rows.*string"),
    ({"hidden_columns": ["B:A"]}, xlsxturbo.ConfigurationError, "hidden_columns.*ends before"),
    ({"hidden_columns": ["XFE"]}, xlsxturbo.ConfigurationError, "hidden_columns.*column range"),
    ({"hidden_rows": ["0"]}, xlsxturbo.ConfigurationError, "hidden_rows.*row range"),
    ({"hidden_rows": ["1048577"]}, xlsxturbo.ConfigurationError, "hidden_rows.*row range"),
    ({"hidden_columns": ["A1"]}, xlsxturbo.ConfigurationError, "hidden_columns.*column range"),
    ({"default_row_height": True}, xlsxturbo.ConfigurationTypeError, "default_row_height.*number"),
    ({"default_row_height": float("nan")}, xlsxturbo.ConfigurationError, "default_row_height.*finite"),
    ({"default_row_height": 0.1}, xlsxturbo.ConfigurationError, "default_row_height.*0.75"),
    ({"default_row_height": 410}, xlsxturbo.ConfigurationError, "default_row_height.*409.5"),
    ({"hide_unused_rows": 1}, xlsxturbo.ConfigurationTypeError, "hide_unused_rows.*bool"),
    ({"show_gridlines": 0}, xlsxturbo.ConfigurationTypeError, r"'show_gridlines' must be a bool, got int"),
    ({"right_to_left": "yes"}, xlsxturbo.ConfigurationTypeError, r"'right_to_left' must be a bool, got str"),
    ({"show_zeros": 1}, xlsxturbo.ConfigurationTypeError, r"'show_zeros' must be a bool, got int"),
    (
        {"view": "pageLayout"},
        xlsxturbo.ConfigurationError,
        r"'view' must be 'normal', 'page_layout' or 'page_break_preview', got 'pageLayout'",
    ),
    ({"view": "Normal"}, xlsxturbo.ConfigurationError, r"'view' must be 'normal'.*got 'Normal'"),
    ({"view": 1}, xlsxturbo.ConfigurationTypeError, r"'view' must be a string, got int"),
    ({"selection": "B2:A1"}, xlsxturbo.ConfigurationError, r"'selection': Invalid cell range 'B2:A1'"),
    ({"selection": "A1:B2:C3"}, xlsxturbo.ConfigurationError, r"'selection': Invalid cell range 'A1:B2:C3'"),
    ({"selection": "A0"}, xlsxturbo.ConfigurationError, r"'selection': Invalid cell reference 'A0'"),
    ({"selection": ""}, xlsxturbo.ConfigurationError, r"'selection': Empty cell reference"),
    ({"selection": "XFE1"}, xlsxturbo.ConfigurationError, r"'selection': Column 'XFE' exceeds"),
    ({"selection": "A1048577"}, xlsxturbo.ConfigurationError, r"'selection' 'A1048577' goes past Excel's last row"),
    (
        {"selection": "A1:A1048577"},
        xlsxturbo.ConfigurationError,
        r"'selection' 'A1:A1048577' goes past Excel's last row",
    ),
    ({"selection": ("B2", "D5")}, xlsxturbo.ConfigurationTypeError, r"'selection' must be a string, got tuple"),
    (
        {"top_left_cell": "A1:B2"},
        xlsxturbo.ConfigurationError,
        r"'top_left_cell' 'A1:B2' is a range, and the key takes one cell, such as 'B2'$",
    ),
    (
        {"top_left_cell": "A1048577"},
        xlsxturbo.ConfigurationError,
        r"'top_left_cell' 'A1048577' goes past Excel's last row",
    ),
    ({"top_left_cell": (2, 1)}, xlsxturbo.ConfigurationTypeError, r"'top_left_cell' must be a string, got tuple"),
    (
        {"freeze_panes_top_left_cell": 20},
        xlsxturbo.ConfigurationTypeError,
        r"'freeze_panes_top_left_cell' must be a string, got int",
    ),
    ({"freeze_panes_top_left_cell": "1A"}, xlsxturbo.ConfigurationError, r"'freeze_panes_top_left_cell': Invalid"),
    (
        {"hidden": "hidden"},
        xlsxturbo.ConfigurationError,
        r"'hidden' must be True, False or 'very_hidden', got 'hidden'",
    ),
    ({"hidden": "Very_Hidden"}, xlsxturbo.ConfigurationError, r"got 'Very_Hidden'"),
    ({"hidden": 1}, xlsxturbo.ConfigurationTypeError, r"'hidden' must be a bool or 'very_hidden', got int"),
    ({"active": 1}, xlsxturbo.ConfigurationTypeError, r"'active' must be a bool, got int"),
    ({"selected": "yes"}, xlsxturbo.ConfigurationTypeError, r"'selected' must be a bool, got str"),
    ({"first_tab": 1}, xlsxturbo.ConfigurationTypeError, r"'first_tab' must be a bool, got int"),
    ({"hidden": True, "active": True}, xlsxturbo.ConfigurationError, r"'hidden' and 'active' are both set"),
    (
        {"hidden": "very_hidden", "selected": True},
        xlsxturbo.ConfigurationError,
        r"'hidden' and 'selected' are both set",
    ),
    ({"hidden": True, "first_tab": True}, xlsxturbo.ConfigurationError, r"'hidden' and 'first_tab' are both set"),
    ({1: True}, xlsxturbo.ConfigurationTypeError, r"sheet_view: keys must be strings, got int"),
]


class TestRefused:
    """Every bad value is refused before the workbook is written, with its context."""

    @pytest.mark.parametrize(
        ("view", "error", "pattern"),
        REFUSED,
        ids=[f"refused-{i}" for i in range(len(REFUSED))],
    )
    def test_df_to_xlsx_names_the_sheet_option_and_key(
        self, view: Any, error: type[Exception], pattern: str, tmp_path: Path
    ) -> None:
        """The message starts with the sheet and the option."""
        path = tmp_path / "bad.xlsx"
        with pytest.raises(error, match=pattern) as caught:
            xlsxturbo.df_to_xlsx(_frame(), path, sheet_name="Report", sheet_view=view)
        assert str(caught.value).startswith("sheet 'Report': sheet_view")
        assert not path.exists()

    @pytest.mark.parametrize(("view", "error", "pattern"), REFUSED[:8] + REFUSED[-4:])
    def test_a_per_sheet_dict_names_the_entry(
        self, view: Any, error: type[Exception], pattern: str, tmp_path: Path
    ) -> None:
        """A per-sheet failure names the entry's index and sheet."""
        with pytest.raises(error, match=pattern) as caught:
            xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B", {"sheet_view": view})], tmp_path / "bad.xlsx")
        assert str(caught.value).startswith("sheets[1] ('B'): sheet_view")

    def test_a_workbook_wide_failure_names_the_option(self, tmp_path: Path) -> None:
        """The keyword of dfs_to_xlsx belongs to no single sheet."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.dfs_to_xlsx([(_frame(), "A")], tmp_path / "bad.xlsx", sheet_view={"zoom": 5})
        assert str(caught.value).startswith("sheet_view: 'zoom'")

    def test_the_unknown_key_message_lists_every_key(self, tmp_path: Path) -> None:
        """The list of valid keys is the TypedDict's, in its order."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", sheet_view={"zom": 1})  # type: ignore[typeddict-unknown-key]
        valid = ", ".join(SheetViewOptions.__annotations__)
        assert str(caught.value).endswith(f"Valid: {valid}")

    def test_a_non_dict_is_refused(self, tmp_path: Path) -> None:
        """sheet_view itself must be a dict."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="expected dict for 'sheet_view', got int"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", sheet_view=150)  # type: ignore[arg-type]
        pattern = r"sheets\[0\] \('A'\): sheet_view must be a dict, got int"
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=pattern):
            xlsxturbo.dfs_to_xlsx([(_frame(), "A", {"sheet_view": 150})], tmp_path / "bad.xlsx")  # type: ignore[typeddict-item]

    def test_no_message_reaches_stderr(self, tmp_path: Path, capfd: pytest.CaptureFixture[str]) -> None:
        """A zoom the crate would only warn about never reaches it."""
        for zoom in (5, 500):
            with pytest.raises(xlsxturbo.ConfigurationError):
                xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", sheet_view={"zoom": zoom})
        assert capfd.readouterr().err == ""


REFERENCE_KEYS = ["selection", "top_left_cell", "freeze_panes_top_left_cell"]


def _example(key: str) -> str:
    """The accepted form a refusal for this key quotes."""
    return "'B2' or 'B2:D5'" if key == "selection" else "'B2'"


# (value, message after "'<key>' '<value>' ", with {ex} for the key's example)
LOOSE_REFERENCES: list[tuple[str, str]] = [
    ("$B$2", "contains '$' signs, which sheet_view does not take: write the reference without them, such as {ex}"),
    ("B$2", "contains '$' signs, which sheet_view does not take: write the reference without them, such as {ex}"),
    (
        "Sheet1!B2",
        "names a sheet, and sheet_view always refers to its own sheet: write the reference without the "
        "sheet name, such as {ex}",
    ),
    (
        "'My Sheet'!B2",
        "names a sheet, and sheet_view always refers to its own sheet: write the reference without the "
        "sheet name, such as {ex}",
    ),
    (
        "B:B",
        "is a whole column, which sheet_view does not accept: write a cell or a range of cells, such as {ex}",
    ),
    (
        "b:d",
        "is a whole column, which sheet_view does not accept: write a cell or a range of cells, such as {ex}",
    ),
    ("2:2", "is a whole row, which sheet_view does not accept: write a cell or a range of cells, such as {ex}"),
    ("A01", "has a leading zero in a row number: write 'A1' instead of 'A01'"),
    ("c007", "has a leading zero in a row number: write 'c7' instead of 'c007'"),
    (" B2 ", "contains a space: write the reference without spaces, such as {ex}"),
    ("B2 ", "contains a space: write the reference without spaces, such as {ex}"),
    ("B 2", "contains a space: write the reference without spaces, such as {ex}"),
    ("B2\t", "contains a space: write the reference without spaces, such as {ex}"),
]


class TestReferenceSpelling:
    """selection, top_left_cell and freeze_panes_top_left_cell take plain references only.

    The shared reference parser trims spaces, reads leading zeros and answers
    '$B$2' with "no column letters"; these keys are new and start strict.
    """

    @pytest.mark.parametrize("key", REFERENCE_KEYS)
    @pytest.mark.parametrize(("value", "tail"), LOOSE_REFERENCES)
    def test_refused_with_the_accepted_form(self, key: str, value: str, tail: str, tmp_path: Path) -> None:
        """The whole message names the key, the value and the form that is accepted."""
        path = tmp_path / "bad.xlsx"
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(_frame(), path, sheet_name="R", freeze_panes=(1, 1), sheet_view={key: value})  # type: ignore[misc]
        expected = f"sheet 'R': sheet_view: '{key}' '{value}' " + tail.format(ex=_example(key))
        assert str(caught.value) == expected
        assert not path.exists()

    @pytest.mark.parametrize(
        ("value", "tail"),
        [
            ("B2 : D5", "contains a space: write the reference without spaces, such as 'B2' or 'B2:D5'"),
            ("B2:D05", "has a leading zero in a row number: write 'D5' instead of 'D05'"),
            (
                "$B$2:$D$5",
                "contains '$' signs, which sheet_view does not take: write the reference without them, "
                "such as 'B2' or 'B2:D5'",
            ),
            (
                "B2:D",
                "is a whole column, which sheet_view does not accept: write a cell or a range of cells, "
                "such as 'B2' or 'B2:D5'",
            ),
        ],
    )
    def test_range_spellings_refused(self, value: str, tail: str, tmp_path: Path) -> None:
        """The same rules hold on either side of the colon of a selection."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", sheet_name="R", sheet_view={"selection": value})
        assert str(caught.value) == f"sheet 'R': sheet_view: 'selection' '{value}' {tail}"

    @pytest.mark.parametrize(
        ("key", "value", "fragment"),
        [
            ("selection", "b2:d5", '<selection pane="bottomRight" activeCell="B2" sqref="B2:D5"/>'),
            ("selection", "B10", 'activeCell="B10" sqref="B10"'),
            ("freeze_panes_top_left_cell", "c20", 'topLeftCell="C20"'),
            ("freeze_panes_top_left_cell", "B10", 'topLeftCell="B10"'),
        ],
    )
    def test_neighbours_accepted(self, key: str, value: str, fragment: str, tmp_path: Path) -> None:
        """Lowercase, and a row number ending in 0, are plain references."""
        path = tmp_path / "ok.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, freeze_panes=(1, 1), sheet_view={key: value})  # type: ignore[misc]
        assert fragment in _part(path, SHEET)

    def test_the_shared_parser_stays_lenient_elsewhere(self, tmp_path: Path) -> None:
        """An existing option keeps what it accepted: the strictness is this option's."""
        path = tmp_path / "cells.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, cells={" A01 ": "x"})
        assert '<c r="A1"' in _part(path, SHEET)


class TestFreezePanes:
    """sheet_view against freeze_panes on the same sheet."""

    def test_the_scroll_position_is_written_into_the_pane(self, tmp_path: Path) -> None:
        """freeze_panes_top_left_cell is the pane's topLeftCell; the control has the freeze cell."""
        path = tmp_path / "scroll.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, freeze_panes=True, sheet_view={"freeze_panes_top_left_cell": "A20"})
        xlsxturbo.df_to_xlsx(_frame(), control, freeze_panes=True)
        assert '<pane ySplit="1" topLeftCell="A20"' in _part(path, SHEET)
        assert '<pane ySplit="1" topLeftCell="A2"' in _part(control, SHEET)
        assert 'topLeftCell="A20"' not in _part(control, SHEET)

    def test_the_scroll_position_with_rows_and_columns_frozen(self, tmp_path: Path) -> None:
        """At or below and right of the freeze cell is accepted."""
        path = tmp_path / "scroll.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, freeze_panes=(2, 1), sheet_view={"freeze_panes_top_left_cell": "D30"})
        assert 'xSplit="1" ySplit="2" topLeftCell="D30"' in _part(path, SHEET)

    @pytest.mark.parametrize(
        ("kwargs", "message"),
        [
            (
                {"freeze_panes": True, "sheet_view": {"view": "page_layout"}},
                "sheet 'Sheet1': sheet_view: 'view' is 'page_layout' and freeze_panes freezes panes",
            ),
            (
                {"freeze_panes": (0, 2), "sheet_view": {"view": "page_layout"}},
                "'view' is 'page_layout' and freeze_panes",
            ),
            (
                {"sheet_view": {"freeze_panes_top_left_cell": "A20"}},
                "sheet 'Sheet1': sheet_view: 'freeze_panes_top_left_cell' 'A20' is the first cell shown in "
                "the scrolling area of frozen panes, and freeze_panes freezes nothing on this sheet",
            ),
            (
                {"freeze_panes": True, "header": False, "sheet_view": {"freeze_panes_top_left_cell": "A20"}},
                "freeze_panes freezes nothing on this sheet",
            ),
            (
                {"freeze_panes": (0, 0), "sheet_view": {"freeze_panes_top_left_cell": "A20"}},
                "freeze_panes freezes nothing on this sheet",
            ),
            (
                {"freeze_panes": (3, 0), "sheet_view": {"freeze_panes_top_left_cell": "A3"}},
                "'freeze_panes_top_left_cell' 'A3' lies in the frozen area: the scrolling area starts at 'A4'",
            ),
            (
                {"freeze_panes": (1, 2), "sheet_view": {"freeze_panes_top_left_cell": "B20"}},
                "'freeze_panes_top_left_cell' 'B20' lies in the frozen area: the scrolling area starts at 'C2'",
            ),
            # Only a frozen axis is scrolled.
            (
                {"freeze_panes": True, "sheet_view": {"freeze_panes_top_left_cell": "C20"}},
                "sheet 'Sheet1': sheet_view: 'freeze_panes_top_left_cell' 'C20' scrolls the columns, but "
                "freeze_panes freezes no column on this sheet, and only a frozen axis can be scrolled: with "
                "only rows frozen the cell must be in column A, such as 'A20'",
            ),
            (
                {"freeze_panes": (0, 2), "sheet_view": {"freeze_panes_top_left_cell": "F5"}},
                "sheet 'Sheet1': sheet_view: 'freeze_panes_top_left_cell' 'F5' scrolls the rows, but "
                "freeze_panes freezes no row on this sheet, and only a frozen axis can be scrolled: with "
                "only columns frozen the cell must be in row 1, such as 'F1'",
            ),
            # top_left_cell beside frozen panes.
            (
                {"freeze_panes": True, "sheet_view": {"top_left_cell": "C10"}},
                "sheet 'Sheet1': sheet_view: 'top_left_cell' 'C10' is set and freeze_panes freezes panes on "
                "this sheet: with frozen panes, set the first cell of the scrolling area with "
                "'freeze_panes_top_left_cell' instead",
            ),
            (
                {"freeze_panes": (0, 2), "sheet_view": {"top_left_cell": "A1"}},
                "'top_left_cell' 'A1' is set and freeze_panes freezes panes on this sheet",
            ),
            # A selection reaching into a frozen pane.
            (
                {"freeze_panes": True, "sheet_view": {"selection": "A1"}},
                "sheet 'Sheet1': sheet_view: 'selection' 'A1' reaches into the frozen panes, and the writer "
                "puts the selection into the scrolling pane only, which starts at 'A2', the freeze_panes "
                "cell: the selection must be neither above nor left of it",
            ),
            (
                {"freeze_panes": (2, 1), "sheet_view": {"selection": "B2:D5"}},
                "'selection' 'B2:D5' reaches into the frozen panes, and the writer puts the selection into "
                "the scrolling pane only, which starts at 'B3'",
            ),
            (
                {"freeze_panes": (2, 1), "sheet_view": {"selection": "A3:C5"}},
                "'selection' 'A3:C5' reaches into the frozen panes",
            ),
            (
                {"freeze_panes": (0, 2), "sheet_view": {"selection": "B1:D1"}},
                "'selection' 'B1:D1' reaches into the frozen panes, and the writer puts the selection into "
                "the scrolling pane only, which starts at 'C1'",
            ),
        ],
    )
    def test_refused(self, kwargs: dict[str, Any], message: str, tmp_path: Path) -> None:
        """A view freeze_panes contradicts is refused before anything is written."""
        path = tmp_path / "bad.xlsx"
        with pytest.raises(xlsxturbo.ConfigurationError, match=re.escape(message)):
            xlsxturbo.df_to_xlsx(_frame(), path, **kwargs)
        assert not path.exists()

    @pytest.mark.parametrize(
        "kwargs",
        [
            # Nothing is frozen: no header to freeze below, or the (0, 0) cell.
            {"freeze_panes": True, "header": False, "sheet_view": {"view": "page_layout"}},
            {"freeze_panes": (0, 0), "sheet_view": {"view": "page_layout"}},
            # Excel shows frozen panes in page break preview.
            {"freeze_panes": True, "sheet_view": {"view": "page_break_preview"}},
            # The scroll position may be the freeze cell itself.
            {"freeze_panes": (1, 1), "sheet_view": {"freeze_panes_top_left_cell": "B2"}},
            # A frozen axis is scrolled; the other stays at column A or row 1.
            {"freeze_panes": True, "sheet_view": {"freeze_panes_top_left_cell": "A20"}},
            {"freeze_panes": (0, 2), "sheet_view": {"freeze_panes_top_left_cell": "F1"}},
            {"freeze_panes": (2, 1), "sheet_view": {"freeze_panes_top_left_cell": "D30"}},
            # top_left_cell where nothing is frozen.
            {"freeze_panes": True, "header": False, "sheet_view": {"top_left_cell": "C10"}},
            {"freeze_panes": (0, 0), "sheet_view": {"top_left_cell": "C10"}},
            # A selection in the scrolling pane, or with nothing frozen.
            {"freeze_panes": True, "sheet_view": {"selection": "A2"}},
            {"freeze_panes": (2, 1), "sheet_view": {"selection": "B3:D5"}},
            {"freeze_panes": (0, 2), "sheet_view": {"selection": "C1:D1"}},
            {"freeze_panes": True, "header": False, "sheet_view": {"selection": "A1"}},
            {"freeze_panes": (0, 0), "sheet_view": {"selection": "A1"}},
            # Without sheet_view the freeze_panes call is what it always was.
            {"freeze_panes": True},
        ],
    )
    def test_controls_accepted(self, kwargs: dict[str, Any], tmp_path: Path) -> None:
        """The checks refuse only what Excel cannot show."""
        path = tmp_path / "ok.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, **kwargs)
        assert path.exists()

    def test_page_layout_without_freeze_writes_no_pane(self, tmp_path: Path) -> None:
        """Control for the refusal: the view alone is written, with no pane."""
        path = tmp_path / "layout.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, freeze_panes=True, header=False, sheet_view={"view": "page_layout"})
        xml = _part(path, SHEET)
        assert 'view="pageLayout"' in xml
        assert "<pane" not in xml

    def test_dfs_names_the_sheet(self, tmp_path: Path) -> None:
        """dfs_to_xlsx checks each sheet against its own freeze_panes."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"^sheet 'B': sheet_view: 'view' is 'page_layout'"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A"), (_frame(), "B", {"freeze_panes": True})],
                tmp_path / "bad.xlsx",
                sheet_view={"view": "page_layout"},
            )
        # Control: without B's freeze_panes the same keyword is accepted on both sheets.
        path = tmp_path / "ok.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], path, sheet_view={"view": "page_layout"})
        assert 'view="pageLayout"' in _sheet(path, 2)


class TestSheetState:
    """hidden, active, selected and first_tab: checked across every sheet of the call."""

    def test_active_is_written(self, tmp_path: Path) -> None:
        """The active sheet is activeTab and the only selected tab; the control keeps the first."""
        path = tmp_path / "active.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B", {"sheet_view": {"active": True}})], path)
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], control)
        assert 'activeTab="1"' in _book_view(path)
        assert 'tabSelected="1"' in _sheet(path, 2)
        assert 'tabSelected="1"' not in _sheet(path, 1)
        assert "activeTab" not in _book_view(control)
        assert 'tabSelected="1"' in _sheet(control, 1)

    def test_selected_is_written(self, tmp_path: Path) -> None:
        """A selected sheet's tab is selected beside the active one."""
        path = tmp_path / "selected.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B", {"sheet_view": {"selected": True}})], path)
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], control)
        assert 'tabSelected="1"' in _sheet(path, 1)
        assert 'tabSelected="1"' in _sheet(path, 2)
        assert 'tabSelected="1"' not in _sheet(control, 2)

    def test_first_tab_is_written(self, tmp_path: Path) -> None:
        """The workbook names the leftmost tab shown in firstSheet; the control writes none."""
        path = tmp_path / "first.xlsx"
        control = tmp_path / "control.xlsx"
        sheets: list[Any] = [(_frame(), "A"), (_frame(), "B"), (_frame(), "C", {"sheet_view": {"first_tab": True}})]
        xlsxturbo.dfs_to_xlsx(sheets, path)
        xlsxturbo.dfs_to_xlsx([*sheets[:2], (_frame(), "C")], control)
        assert 'firstSheet="2"' in _book_view(path)
        assert "firstSheet" not in _book_view(control)

    @pytest.mark.parametrize(("hidden", "state"), [(True, "hidden"), ("very_hidden", "veryHidden")])
    def test_hidden_is_written(self, hidden: Any, state: str, tmp_path: Path) -> None:
        """A hidden sheet carries its state; the control is visible."""
        path = tmp_path / "hidden.xlsx"
        control = tmp_path / "control.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B", {"sheet_view": {"hidden": hidden}})], path)
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], control)
        assert f'<sheet name="B" sheetId="2" state="{state}"' in _part(path, WORKBOOK)
        assert "state=" not in _part(control, WORKBOOK)

    def test_very_hidden_leaves_the_document_properties(self, tmp_path: Path) -> None:
        """Excel's list of sheet titles does not name a very hidden sheet; a hidden one stays."""
        path = tmp_path / "vh.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [
                (_frame(), "A"),
                (_frame(), "Hid", {"sheet_view": {"hidden": True}}),
                (_frame(), "Secret", {"sheet_view": {"hidden": "very_hidden"}}),
            ],
            path,
        )
        app = _part(path, "docProps/app.xml")
        assert "<vt:lpstr>Hid</vt:lpstr>" in app
        assert "Secret" not in app

    def test_a_hidden_first_sheet_beside_an_active_one(self, tmp_path: Path) -> None:
        """The first sheet may be hidden when another is active; the writer keeps it hidden."""
        path = tmp_path / "h.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [
                (_frame(), "Lookup", {"sheet_view": {"hidden": True}}),
                (_frame(), "Report", {"sheet_view": {"active": True}}),
            ],
            path,
        )
        assert '<sheet name="Lookup" sheetId="1" state="hidden"' in _part(path, WORKBOOK)
        assert 'activeTab="1"' in _book_view(path)
        assert 'tabSelected="1"' not in _sheet(path, 1)

    @pytest.mark.parametrize(
        ("sheets", "kwargs", "message"),
        [
            (
                [(None, "A", {"active": True}), (None, "B", {"active": True})],
                {},
                "sheet_view: 'active' is True on sheets 'A' and 'B', and a workbook has one active sheet",
            ),
            (
                [(None, "A", None), (None, "B", None)],
                {"sheet_view": {"active": True}},
                "'active' is True on sheets 'A' and 'B', and a workbook has one active sheet. The sheet_view "
                "keyword of dfs_to_xlsx applies to every sheet",
            ),
            (
                [(None, "A", {"first_tab": True}), (None, "B", None), (None, "C", {"first_tab": True})],
                {},
                "sheet_view: 'first_tab' is True on sheets 'A' and 'C', and a workbook has one first tab",
            ),
            (
                [(None, "A", None), (None, "B", None)],
                {"sheet_view": {"first_tab": True}},
                "a workbook has one first tab. The sheet_view keyword of dfs_to_xlsx applies to every sheet",
            ),
            (
                [(None, "A", {"hidden": True}), (None, "B", None)],
                {},
                "sheet_view: sheet 'A' is hidden, and with no sheet set active=True the first sheet is the "
                "active one, which Excel cannot hide",
            ),
            (
                [(None, "A", {"hidden": "very_hidden"}), (None, "B", {"selected": True})],
                {},
                "sheet 'A' is hidden, and with no sheet set active=True",
            ),
            (
                [(None, "A", None), (None, "B", None)],
                {"sheet_view": {"hidden": True}},
                "sheet 'A' is hidden, and with no sheet set active=True",
            ),
            (
                [(None, "A", {"active": False}), (None, "B", None)],
                {},
                "sheet_view: sheet 'A' sets active=False, but with no sheet set active=True the first sheet "
                "is the active one",
            ),
            (
                [(None, "A", {"selected": False}), (None, "B", None)],
                {},
                "sheet_view: sheet 'A' sets selected=False, but it is the active sheet",
            ),
            (
                [(None, "A", None), (None, "B", {"active": True, "selected": False})],
                {},
                "sheet 'B' sets selected=False, but it is the active sheet",
            ),
            (
                [(None, "A", {"first_tab": False}), (None, "B", None)],
                {},
                "sheet_view: sheet 'A' sets first_tab=False, but with no sheet set first_tab=True the first "
                "sheet is the first tab",
            ),
        ],
        ids=[
            "two-active",
            "keyword-active",
            "two-first-tabs",
            "keyword-first-tab",
            "first-hidden",
            "first-very-hidden",
            "keyword-hidden",
            "first-active-false",
            "first-selected-false",
            "active-selected-false",
            "first-first-tab-false",
        ],
    )
    def test_refused(
        self, sheets: list[tuple[None, str, Any]], kwargs: dict[str, Any], message: str, tmp_path: Path
    ) -> None:
        """A sheet state the workbook cannot show is refused before anything is written."""
        entries: list[Any] = [
            (_frame(), name) if view is None else (_frame(), name, {"sheet_view": view}) for _, name, view in sheets
        ]
        path = tmp_path / "bad.xlsx"
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=re.escape(message)):
            xlsxturbo.dfs_to_xlsx(entries, path, **kwargs)
        assert not path.exists()

    @pytest.mark.parametrize(
        "views",
        [
            # False asks for nothing on a sheet that is not active or first anyway.
            [None, {"active": False, "selected": False, "first_tab": False}],
            [{"active": False}, {"active": True}],
            [{"first_tab": False}, {"first_tab": True}],
            [{"selected": False}, {"active": True}],
            # Every sheet but the active one hidden.
            [{"hidden": True}, {"hidden": "very_hidden"}, {"active": True}],
            # A hidden sheet is not the active one when it is not first.
            [None, {"hidden": True}],
        ],
    )
    def test_controls_accepted(self, views: list[Any], tmp_path: Path) -> None:
        """The checks refuse only what the workbook cannot show."""
        entries: list[Any] = [
            (_frame(), f"S{i}") if view is None else (_frame(), f"S{i}", {"sheet_view": view})
            for i, view in enumerate(views)
        ]
        path = tmp_path / "ok.xlsx"
        xlsxturbo.dfs_to_xlsx(entries, path)
        assert path.exists()

    @pytest.mark.parametrize("hidden", [True, "very_hidden"])
    def test_df_to_xlsx_refuses_hidden(self, hidden: Any, tmp_path: Path) -> None:
        """The one sheet of df_to_xlsx is the active sheet."""
        path = tmp_path / "bad.xlsx"
        message = (
            "sheet 'Report': sheet_view: 'hidden' is set, and df_to_xlsx writes one sheet, which Excel "
            "cannot hide: a workbook needs a visible active sheet. Use dfs_to_xlsx to hide a sheet beside "
            "a visible one"
        )
        with pytest.raises(xlsxturbo.WorkbookValidationError) as caught:
            xlsxturbo.df_to_xlsx(_frame(), path, sheet_name="Report", sheet_view={"hidden": hidden})
        assert str(caught.value) == message
        assert not path.exists()

    def test_df_to_xlsx_refuses_hidden_with_a_pivot_sheet(self, tmp_path: Path) -> None:
        """A pivot table's new sheet does not make hiding the data sheet possible."""
        with pytest.raises(xlsxturbo.WorkbookValidationError, match="df_to_xlsx writes one sheet"):
            xlsxturbo.df_to_xlsx(
                _frame(),
                tmp_path / "bad.xlsx",
                sheet_view={"hidden": True},
                pivot_tables={"Pivot!A3": {"rows": ["Name"]}},
            )

    @pytest.mark.parametrize(
        ("view", "message"),
        [
            ({"active": False}, "sets active=False"),
            ({"selected": False}, "sets selected=False"),
            ({"first_tab": False}, "sets first_tab=False"),
        ],
    )
    def test_df_to_xlsx_refuses_false_on_its_one_sheet(self, view: Any, message: str, tmp_path: Path) -> None:
        """The one sheet is active, selected and the first tab whatever False says."""
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=message):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", sheet_view=view)

    def test_a_shared_sheet_takes_its_state_from_the_first_entry(self, tmp_path: Path) -> None:
        """A later frame inherits the keyword but does not set the sheet's state.

        The keyword's first_tab reaches the later frame on A; counted as A's,
        it would be a second first tab beside B's.
        """
        path = tmp_path / "shared.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [
                (_frame(), "A", {"sheet_view": {}}),
                (_frame(), "A", {"startrow": 8}),
                (_frame(), "B", {"sheet_view": {"first_tab": True}}),
            ],
            path,
            sheet_view={"first_tab": True},
        )
        assert 'firstSheet="1"' in _book_view(path)

    def test_the_sheet_order_is_the_workbook_order(self, tmp_path: Path) -> None:
        """A sheet named again later stays where its first entry put it."""
        with pytest.raises(xlsxturbo.WorkbookValidationError, match="sheet 'A' is hidden"):
            xlsxturbo.dfs_to_xlsx(
                [
                    (_frame(), "A", {"sheet_view": {"hidden": True}}),
                    (_frame(), "B"),
                    (_frame(), "A", {"startrow": 8}),
                ],
                tmp_path / "bad.xlsx",
            )


class TestEntryPoints:
    """dfs_to_xlsx takes it workbook-wide and per sheet; constant_memory keeps it."""

    def test_the_keyword_applies_to_every_sheet(self, tmp_path: Path) -> None:
        """The workbook-wide default reaches each sheet."""
        path = tmp_path / "wb.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A"), (_frame(), "B")], path, sheet_view={"zoom": 150})
        for n in (1, 2):
            assert 'zoomScale="150"' in _sheet(path, n)

    def test_a_per_sheet_dict_replaces_the_keyword(self, tmp_path: Path) -> None:
        """Override, empty-dict off switch, and None inheriting, side by side."""
        path = tmp_path / "wb.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [
                (_frame(), "Over", {"sheet_view": {"show_gridlines": False}}),
                (_frame(), "Off", {"sheet_view": {}}),
                (_frame(), "Inherit", {"sheet_view": None}),
            ],
            path,
            sheet_view={"zoom": 150},
        )
        over, off, inherit = (_sheet(path, n) for n in (1, 2, 3))
        assert 'showGridLines="0"' in over
        assert "zoomScale" not in over
        assert "zoomScale" not in off
        assert "showGridLines" not in off
        assert 'zoomScale="150"' in inherit

    def test_constant_memory_writes_it_without_a_warning(self, tmp_path: Path) -> None:
        """Set after the rows, the crate still writes every view setting of a streamed sheet."""
        view: Any = {
            "zoom": 150,
            "show_gridlines": False,
            "right_to_left": True,
            "view": "page_break_preview",
            "show_zeros": False,
            "selection": "C4:D5",
            "freeze_panes_top_left_cell": "C10",
        }
        path = tmp_path / "cm.xlsx"
        control = tmp_path / "plain.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.df_to_xlsx(_frame(), path, sheet_view=view, freeze_panes=(1, 1), constant_memory=True)
        xlsxturbo.df_to_xlsx(_frame(), control, sheet_view=view, freeze_panes=(1, 1))
        streamed = re.search(r"<sheetViews>.*</sheetViews>", _part(path, SHEET))
        plain = re.search(r"<sheetViews>.*</sheetViews>", _part(control, SHEET))
        assert streamed
        assert plain
        assert streamed.group(0) == plain.group(0)
        for fragment in (
            'zoomScale="150"',
            'showGridLines="0"',
            'showZeros="0"',
            'rightToLeft="1"',
            'view="pageBreakPreview"',
            'topLeftCell="C10"',
            'activeCell="C4" sqref="C4:D5"',
        ):
            assert fragment in streamed.group(0)

    def test_constant_memory_writes_top_left_cell(self, tmp_path: Path) -> None:
        """The window's scroll position, refused beside frozen panes, reaches a streamed sheet."""
        view: Any = {"top_left_cell": "B2", "selection": "C4"}
        path = tmp_path / "cm.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.df_to_xlsx(_frame(), path, sheet_view=view, constant_memory=True)
        xml = _part(path, SHEET)
        assert 'topLeftCell="B2"' in xml
        assert '<selection activeCell="C4" sqref="C4"/>' in xml

    def test_dfs_constant_memory_sheet_state(self, tmp_path: Path) -> None:
        """The sheet state reaches the workbook with streamed sheets too."""
        path = tmp_path / "cm.xlsx"
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            xlsxturbo.dfs_to_xlsx(
                [
                    (_frame(), "A", {"sheet_view": {"hidden": True}}),
                    (_frame(), "B", {"sheet_view": {"active": True, "zoom": 80}}),
                ],
                path,
                constant_memory=True,
            )
        assert 'state="hidden"' in _part(path, WORKBOOK)
        assert 'activeTab="1"' in _book_view(path)
        assert 'zoomScale="80"' in _sheet(path, 2)


    def test_a_pivot_tables_sheet_does_not_take_it(self, tmp_path: Path) -> None:
        """The keyword reaches every sheet of the call, not the sheet pivot_tables adds."""
        path = tmp_path / "pivot.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "Data", {"pivot_tables": {"Pivot!A3": {"rows": ["Name"]}}})],
            path,
            sheet_view={"zoom": 150, "show_gridlines": False},
        )
        assert '<sheet name="Pivot" sheetId="2"' in _part(path, WORKBOOK)
        data, pivot = _sheet(path, 1), _sheet(path, 2)
        assert 'zoomScale="150"' in data
        assert 'showGridLines="0"' in data
        assert "zoomScale" not in pivot
        assert "showGridLines" not in pivot


class TestSeveralFrames:
    """On a sheet with several frames sheet_view describes the sheet: the first entry decides."""

    def test_the_first_entrys_dict_wins_over_the_keyword_a_later_entry_inherits(self, tmp_path: Path) -> None:
        """Only the first entry's view reaches the sheet."""
        path = tmp_path / "s.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "S", {"sheet_view": {"zoom": 150}}), (_frame(), "S", {"startrow": 8})],
            path,
            sheet_view={"show_gridlines": False},
        )
        xml = _part(path, SHEET)
        assert 'zoomScale="150"' in xml
        assert "showGridLines" not in xml

    def test_a_later_entry_may_not_set_it(self, tmp_path: Path) -> None:
        """Refused by name, like every whole-sheet option."""
        pattern = r"sheets\[1\] \('S'\): 'sheet_view' describes the whole sheet"
        with pytest.raises(xlsxturbo.ConfigurationError, match=pattern):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "S"), (_frame(), "S", {"startrow": 8, "sheet_view": {"zoom": 50}})],
                tmp_path / "s.xlsx",
            )


class TestExportOptions:
    """The bundle carries sheet_view to both lowerings."""

    def test_both_lowerings_carry_it(self, tmp_path: Path) -> None:
        """As a keyword and as a per-sheet option."""
        bundle = ExportOptions(sheet_view={"zoom": 130, "right_to_left": True})
        a = tmp_path / "a.xlsx"
        b = tmp_path / "b.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), a, **bundle.as_kwargs())
        xlsxturbo.dfs_to_xlsx([(_frame(), "Sheet1", bundle.as_sheet_options())], b)
        for path in (a, b):
            assert 'zoomScale="130"' in _part(path, SHEET)
            assert 'rightToLeft="1"' in _part(path, SHEET)


class TestSheetDimensions:
    """Check individual rows and columns, including streamed rows."""

    @pytest.mark.parametrize("stream", [False, True])
    def test_hidden_ranges(self, tmp_path: Path, stream: bool) -> None:
        """Hidden ranges keep data and do not create an outline or affect other sheets."""
        path = tmp_path / "hidden.xlsx"
        view: SheetViewOptions = {
            "hidden_rows": ("5", "2:3", "3"),
            "hidden_columns": ["d:e", "B", "E:F"],
            "default_row_height": 20,
            "hide_unused_rows": True,
        }
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "Data", {"sheet_view": view}), (_frame(), "Control")],
            path, constant_memory=stream,
        )
        sheet = ET.fromstring(_sheet(path, 1))  # noqa: S314 - generated by this test
        rows = sheet.findall(".//{*}row")
        assert [r.get("r") for r in rows if r.get("hidden") == "1"] == ["2", "3", "5"]
        assert len(rows) == 6
        assert all(r.get("ht") == "20.25" for r in rows)
        assert all(len(r.findall("{*}c")) == 2 for r in rows)
        assert {
            i for c in sheet.findall(".//{*}col") if c.get("hidden") == "1"
            for i in range(int(c.attrib["min"]), int(c.attrib["max"]) + 1)
        } == {2, 4, 5, 6}
        assert "outlineLevel" not in _sheet(path, 1)
        assert 'zeroHeight="1"' in _sheet(path, 1)
        for marker in ('hidden="1"', 'zeroHeight="1"', 'defaultRowHeight="20.25"'):
            assert marker not in _sheet(path, 2)

    @pytest.mark.parametrize("stream", [False, True])
    def test_blank_rows_beyond_data(self, tmp_path: Path, stream: bool) -> None:
        """A blank row after the frame can be hidden without hiding the gap before it."""
        path = tmp_path / "blank.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, constant_memory=stream, sheet_view={"hidden_rows": ["8:9"]})
        sheet = ET.fromstring(_sheet(path, 1))  # noqa: S314 - generated by this test
        assert [r.get("r") for r in sheet.findall(".//{*}row[@hidden='1']")] == ["8", "9"]

    def test_explicit_sizes(self, tmp_path: Path) -> None:
        """Individual heights override the default and widths preserve hidden columns."""
        path = tmp_path / "sizes.xlsx"
        xlsxturbo.df_to_xlsx(
            _frame(), path, sheet_view={"default_row_height": 24, "hidden_rows": ["2"], "hidden_columns": ["B"]},
            row_heights={1: 30}, column_widths={1: 20}, row_groups=["3:4"],
        )
        sheet = ET.fromstring(_sheet(path, 1))  # noqa: S314 - generated by this test
        rows = sheet.findall(".//{*}row")
        assert rows[1].get("ht") == "30"
        assert rows[1].get("hidden") == "1"
        assert rows[2].get("ht") == "24"
        assert rows[2].get("outlineLevel") == "1"
        col = sheet.find(".//{*}col[@min='2']")
        assert col is not None
        assert col.get("hidden") == "1"
        assert float(col.attrib["width"]) >= 20
