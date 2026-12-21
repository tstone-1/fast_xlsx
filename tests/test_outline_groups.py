"""Row and column outline groups: ``row_groups``, ``column_groups`` and the summary position.

Every outline test reads the written XML: a row's ``outlineLevel``, ``hidden``
and ``collapsed`` attributes, and a column's ``<col>`` element. The expected
values are what Excel itself stored for the same groups in
``tests/excel_native/outline_*.xlsx`` (steps in ``cases.json`` there), so the
comparison is with Excel's own file, not with an expectation written here.

Rows are grouped before any frame is written. A ``constant_memory`` worksheet
writes each ``<row>`` to disk when the next row starts, and a group set after
that point would be accepted without an error and lost; every row test
therefore runs in both export modes.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any

import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo.types import SheetOptions, SheetViewOptions

from tests.helpers import REPO_ROOT, repo_checkout_available

NATIVE = Path(__file__).resolve().parent / "excel_native"
SHEET = "xl/worksheets/sheet1.xml"

# The groups of outline_rows.xlsx, made in Excel with Data > Group.
FIXTURE_ROW_GROUPS: list[Any] = ["3:6", "8:12", {"rows": "9:10", "collapsed": True}]
# The groups of outline_columns.xlsx.
FIXTURE_COLUMN_GROUPS: list[Any] = [{"columns": "C:D", "collapsed": True}, "F:G"]
ROW_ATTRIBUTES = ("outlineLevel", "hidden", "collapsed")


def numbers() -> pd.DataFrame:
    """Return the data of outline_rows.xlsx: 'n' in A1 and 1 .. 14 in A2:A15."""
    return pd.DataFrame({"n": list(range(1, 15))})


def letters() -> pd.DataFrame:
    """Return the data of outline_columns.xlsx: a .. h over 1 .. 8."""
    return pd.DataFrame([list(range(1, 9))], columns=list("abcdefgh"))


def sheet_xml(path: Path) -> str:
    """Return the first worksheet's XML."""
    with zipfile.ZipFile(path) as z:
        return z.read(SHEET).decode("utf-8")


def outline_rows(xml: str) -> dict[int, dict[str, str]]:
    """Map each written row number to its outline attributes, other attributes dropped."""
    rows: dict[int, dict[str, str]] = {}
    for tag in re.findall(r"<row [^>]*>", xml):
        attributes = dict(re.findall(r'(\w+)="([^"]*)"', tag))
        rows[int(attributes["r"])] = {k: v for k, v in attributes.items() if k in ROW_ATTRIBUTES}
    return rows


def element(xml: str, name: str) -> str | None:
    """Return the first ``<name ...>`` element (with its content for ``cols``), or None."""
    if name == "cols":
        m = re.search(r"<cols>.*?</cols>", xml)
    else:
        m = re.search(rf"<{name}\b[^>]*/>|<{name}\b[^>]*>.*?</{name}>", xml)
    return m.group(0) if m else None


def format_attribute(xml: str, name: str) -> str | None:
    """Return attribute ``name`` of ``<sheetFormatPr>``, or None when it is absent."""
    tag = element(xml, "sheetFormatPr")
    assert tag is not None
    m = re.search(rf'{name}="([^"]*)"', tag)
    return m.group(1) if m else None


def write(tmp_path: Path, df: pd.DataFrame, name: str = "out.xlsx", **kwargs: Any) -> str:
    """Write ``df`` with ``kwargs`` and return the sheet XML."""
    path = tmp_path / name
    xlsxturbo.df_to_xlsx(df, path, **kwargs)
    return sheet_xml(path)


def native(name: str) -> str:
    """Return the sheet XML of an Excel-written fixture."""
    return sheet_xml(NATIVE / name)


MODES = pytest.mark.parametrize("constant_memory", [False, True], ids=["normal", "constant_memory"])


class TestRowGroupsMatchExcel:
    """xlsxturbo's rows carry the outline attributes Excel wrote for the same groups."""

    @MODES
    def test_levels_hidden_and_button_row(self, tmp_path: Path, constant_memory: bool) -> None:
        """Every row's outlineLevel, hidden and collapsed equal Excel's, rows 7 and 13 included.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        ours = outline_rows(
            write(tmp_path, numbers(), row_groups=FIXTURE_ROW_GROUPS, constant_memory=constant_memory)
        )
        theirs = outline_rows(native("outline_rows.xlsx"))
        assert ours == theirs
        # Controls inside the comparison: rows outside every group carry nothing,
        # and the comparison is not between two empty maps.
        assert theirs[7] == {}
        assert theirs[13] == {}
        assert theirs[9] == {"hidden": "1", "outlineLevel": "2"}
        assert theirs[11] == {"outlineLevel": "1", "collapsed": "1"}

    @MODES
    def test_deepest_level_is_recorded(self, tmp_path: Path, constant_memory: bool) -> None:
        """``outlineLevelRow`` is 2, as in Excel's file.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        ours = write(tmp_path, numbers(), row_groups=FIXTURE_ROW_GROUPS, constant_memory=constant_memory)
        assert format_attribute(ours, "outlineLevelRow") == "2"
        assert format_attribute(native("outline_rows.xlsx"), "outlineLevelRow") == "2"

    def test_without_groups_no_row_has_an_outline(self, tmp_path: Path) -> None:
        """Control: the same frame without row_groups writes no outline attribute."""
        ours = outline_rows(write(tmp_path, numbers()))
        assert len(ours) == 15
        assert all(attributes == {} for attributes in ours.values())

    @MODES
    def test_summary_above_writes_excels_outline_settings(self, tmp_path: Path, constant_memory: bool) -> None:
        """``summary_rows_below=False`` writes the ``<sheetPr>`` Excel wrote for 'summary above'.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        ours = write(
            tmp_path,
            numbers(),
            row_groups=FIXTURE_ROW_GROUPS,
            sheet_view={"summary_rows_below": False},
            constant_memory=constant_memory,
        )
        theirs = native("outline_rows_summary_above.xlsx")
        expected = '<sheetPr><outlinePr summaryBelow="0"/></sheetPr>'
        assert element(ours, "sheetPr") == element(theirs, "sheetPr") == expected
        expected_rows = outline_rows(theirs)
        assert expected_rows[8]["collapsed"] == "1"
        assert "collapsed" not in expected_rows[11]
        assert outline_rows(ours) == expected_rows

    def test_summary_columns_left(self, tmp_path: Path) -> None:
        """``summary_columns_right=False`` writes Excel's attribute for buttons left of a group."""
        ours = write(
            tmp_path, letters(), column_groups=FIXTURE_COLUMN_GROUPS, sheet_view={"summary_columns_right": False}
        )
        cols = element(ours, "cols") or ""
        assert re.findall(r'<col min="(\d+)" [^>]*collapsed="1"', cols) == ["2"]
        assert element(ours, "sheetPr") == '<sheetPr><outlinePr summaryRight="0"/></sheetPr>'


class TestRowGroupPlacement:
    """Rows are Excel's row numbers, whatever the frame and the export mode."""

    @MODES
    def test_startrow_does_not_move_a_group(self, tmp_path: Path, constant_memory: bool) -> None:
        """A group names sheet rows: with startrow=4 the header is on row 5, the group stays on 2:3.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        rows = outline_rows(
            write(tmp_path, numbers(), row_groups=["2:3"], startrow=4, constant_memory=constant_memory)
        )
        assert rows[2] == rows[3] == {"outlineLevel": "1"}
        assert rows[5] == {}

    @MODES
    def test_a_group_below_the_data_is_written(self, tmp_path: Path, constant_memory: bool) -> None:
        """Rows past the last data row are grouped and hidden, and get their button row.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        rows = outline_rows(
            write(
                tmp_path,
                pd.DataFrame({"a": [1, 2, 3]}),
                row_groups=[{"rows": "10:12", "collapsed": True}],
                constant_memory=constant_memory,
            )
        )
        assert {r: rows[r] for r in (10, 11, 12, 13)} == {
            10: {"hidden": "1", "outlineLevel": "1"},
            11: {"hidden": "1", "outlineLevel": "1"},
            12: {"hidden": "1", "outlineLevel": "1"},
            13: {"collapsed": "1"},
        }
        assert rows[4] == {}

    def test_row_heights_keep_the_level(self, tmp_path: Path) -> None:
        """A row height set on a grouped row keeps its outline level."""
        xml = write(tmp_path, numbers(), row_groups=["3:4"], row_heights={2: 30})
        assert re.search(r'<row r="3" [^>]*ht="30"[^>]*outlineLevel="1"', xml)

    def test_one_row(self, tmp_path: Path) -> None:
        """'5' groups row 5 alone."""
        rows = outline_rows(write(tmp_path, numbers(), row_groups=["5"]))
        assert rows[5] == {"outlineLevel": "1"}
        assert rows[4] == rows[6] == {}

    def test_seven_levels(self, tmp_path: Path) -> None:
        """Seven nested groups are Excel's deepest outline."""
        groups = [f"{2 + i}:{14 - i}" for i in range(7)]
        rows = outline_rows(write(tmp_path, numbers(), row_groups=groups))
        assert rows[8] == {"outlineLevel": "7"}
        assert rows[2] == {"outlineLevel": "1"}


class TestCollapsedGroupsAtTheEdge:
    """A collapsed group may start on the first row or end on the last one.

    The expected markers are Excel 16.0.20625's for the same groups, except that
    Excel also marks the group's own outermost row where no summary row exists.
    Excel reads the same levels and hidden rows, and expands the group, without it.
    """

    @MODES
    @pytest.mark.parametrize(
        ("group", "below", "marked"),
        [
            ("1048575:1048576", False, [1048574]),
            ("1048575:1048576", True, []),
            ("1:2", False, []),
            ("1:2", True, [3]),
        ],
        ids=["last-above", "last-below", "first-above", "first-below"],
    )
    def test_marker(
        self, tmp_path: Path, group: str, below: bool, marked: list[int], constant_memory: bool
    ) -> None:
        """Both rows are hidden at level 1, and only an existing summary row is marked.

        Args:
            tmp_path: pytest's per-test temporary directory.
            group: The collapsed rows.
            below: The summary side.
            marked: The rows that carry ``collapsed``.
            constant_memory: The export mode under test.
        """
        rows = outline_rows(
            write(
                tmp_path,
                numbers(),
                row_groups=[{"rows": group, "collapsed": True}],
                sheet_view={"summary_rows_below": below},
                constant_memory=constant_memory,
            )
        )
        first, last = (int(n) for n in group.split(":"))
        assert rows[first] == rows[last] == {"hidden": "1", "outlineLevel": "1"}
        assert [r for r, attributes in rows.items() if "collapsed" in attributes] == marked


class TestColumnGroupsMatchExcel:
    """xlsxturbo's ``<cols>`` equals the one Excel wrote for the same groups."""

    @MODES
    def test_cols_element_is_excels(self, tmp_path: Path, constant_memory: bool) -> None:
        """Byte-identical ``<cols>``: widths, hidden columns, levels and the button column.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        ours = write(tmp_path, letters(), column_groups=FIXTURE_COLUMN_GROUPS, constant_memory=constant_memory)
        theirs = native("outline_columns.xlsx")
        assert element(ours, "cols") == element(theirs, "cols")
        assert 'min="5" max="5" width="9.140625" collapsed="1"' in (element(theirs, "cols") or "")

    def test_without_groups_there_is_no_cols(self, tmp_path: Path) -> None:
        """Control: the same frame without column_groups writes no ``<cols>``."""
        assert element(write(tmp_path, letters()), "cols") is None

    def test_autofit_width_and_level_together(self, tmp_path: Path) -> None:
        """A grouped column keeps the width autofit gives it, narrower than the default."""
        xml = write(tmp_path, pd.DataFrame({"a": [1], "b": [2]}), column_groups=["B"], autofit=True)
        col = re.search(r'<col min="2" max="2" [^>]*/>', xml)
        assert col is not None
        width = float(re.search(r'width="([^"]*)"', col.group(0)).group(1))  # type: ignore[union-attr]
        assert width < 8.43
        assert 'outlineLevel="1"' in col.group(0)

    def test_explicit_width_and_level_together(self, tmp_path: Path) -> None:
        """column_widths and a group on one column both reach its ``<col>``."""
        xml = write(tmp_path, letters(), column_groups=["C"], column_widths={2: 20})
        assert re.search(r'<col min="3" max="3" width="20\.\d*" customWidth="1" outlineLevel="1"/>', xml)


class TestSeveralSheetsAndFrames:
    """The options describe a whole sheet, as freeze_panes and page_setup do."""

    def test_each_sheet_has_its_own_groups(self, tmp_path: Path) -> None:
        """Per-sheet groups go to their sheet; the workbook-wide value fills the others."""
        path = tmp_path / "two.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(numbers(), "A"), (numbers(), "B", {"row_groups": ["5:6"]}), (numbers(), "C", {"row_groups": []})],
            path,
            row_groups=["2:3"],
        )
        with zipfile.ZipFile(path) as z:
            sheets = [outline_rows(z.read(f"xl/worksheets/sheet{i}.xml").decode()) for i in (1, 2, 3)]
        assert sheets[0][2] == {"outlineLevel": "1"}
        assert sheets[0][5] == {}
        assert sheets[1][5] == {"outlineLevel": "1"}
        assert sheets[1][2] == {}
        assert all(attributes == {} for attributes in sheets[2].values())

    @pytest.mark.parametrize("option", ["row_groups", "column_groups"])
    def test_a_later_frame_on_the_sheet_cannot_set_it(self, tmp_path: Path, option: str) -> None:
        """Only the first entry for a sheet sets a whole-sheet option.

        Args:
            tmp_path: pytest's per-test temporary directory.
            option: The option under test.
        """
        later: SheetOptions = {"startrow": 20}
        if option == "column_groups":
            later["column_groups"] = ["C"]
        else:
            later["row_groups"] = ["30:31"]
        with pytest.raises(xlsxturbo.ConfigurationError, match=option):
            xlsxturbo.dfs_to_xlsx([(numbers(), "S"), (numbers(), "S", later)], tmp_path / "x.xlsx")


class TestRefused:
    """Groups Excel cannot show as given are refused before anything is written."""

    @pytest.mark.parametrize("after", [False, True])
    def test_collapsed_group_at_last_column(self, tmp_path: Path, after: bool) -> None:
        """Excel's outline buttons leave column XFD hidden, wherever the summary is."""
        path = tmp_path / "edge.xlsx"
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"last column.*do not show again"):
            xlsxturbo.df_to_xlsx(
                numbers(), path,
                column_groups=[{"columns": "XFC:XFD", "collapsed": True}],
                sheet_view={"summary_columns_right": after},
            )
        assert not path.exists()

    @pytest.mark.parametrize(
        ("groups", "message"),
        [
            (["0"], "row"),
            (["1048577"], "row"),
            (["A"], "row"),
            (["6:5"], "before"),
            (["3:6", "5:8"], "overlap"),
            (["3:6", "3:6"], "repeats"),
            (["3:6", "7:9"], "touch"),
            ([f"{2 + i}:{20 - i}" for i in range(8)], "7 levels"),
        ],
        ids=["zero", "past-last", "letter", "reversed", "overlap", "duplicate", "adjacent", "depth-8"],
    )
    def test_bad_row_groups(self, tmp_path: Path, groups: list[Any], message: str) -> None:
        """Each bad group raises ConfigurationError naming the problem and the option.

        Args:
            tmp_path: pytest's per-test temporary directory.
            groups: The row_groups value under test.
            message: A word the error message contains.
        """
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(numbers(), tmp_path / "x.xlsx", row_groups=groups)
        assert "row_groups" in str(caught.value)
        assert message in str(caught.value).lower()
        assert not (tmp_path / "x.xlsx").exists()

    @pytest.mark.parametrize(
        ("groups", "message"),
        [(["5"], "column"), (["E:C"], "before"), (["XFE"], "column"), (["B:D", "C:E"], "overlap")],
        ids=["digit", "reversed", "past-last", "overlap"],
    )
    def test_bad_column_groups(self, tmp_path: Path, groups: list[Any], message: str) -> None:
        """Columns are letters, inside the grid, nested or apart.

        Args:
            tmp_path: pytest's per-test temporary directory.
            groups: The column_groups value under test.
            message: A word the error message contains.
        """
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(letters(), tmp_path / "x.xlsx", column_groups=groups)
        assert "column_groups" in str(caught.value)
        assert message in str(caught.value).lower()

    @pytest.mark.parametrize(
        "group",
        [{"rows": "2:3", "hidden": True}, {"collapsed": True}, {"rows": 5}, {"rows": "2:3", "collapsed": 1}, 5],
        ids=["unknown-key", "no-rows", "int-rows", "int-collapsed", "int-item"],
    )
    def test_bad_shape(self, tmp_path: Path, group: Any) -> None:
        """A wrong key or type is a configuration error naming row_groups.

        Args:
            tmp_path: pytest's per-test temporary directory.
            group: The malformed list item.
        """
        with pytest.raises((xlsxturbo.ConfigurationError, xlsxturbo.ConfigurationTypeError), match="row_groups"):
            xlsxturbo.df_to_xlsx(numbers(), tmp_path / "x.xlsx", row_groups=[group])

    def test_nested_groups_may_share_an_edge(self, tmp_path: Path) -> None:
        """Control for 'touch': a group inside another may start or end on its rows."""
        rows = outline_rows(write(tmp_path, numbers(), row_groups=["3:9", "3:5", "7:9"]))
        assert rows[3] == rows[9] == {"outlineLevel": "2"}
        assert rows[6] == {"outlineLevel": "1"}


class TestSingleLevelOutline:
    """One grouping level is enough to set the sheet maximum."""

    @MODES
    def test_outline_level_row(self, tmp_path: Path, constant_memory: bool) -> None:
        """Both export modes record the first level.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        ours = write(tmp_path, numbers(), row_groups=["3:6"], constant_memory=constant_memory)
        assert format_attribute(ours, "outlineLevelRow") == "1"

    def test_outline_level_col(self, tmp_path: Path) -> None:
        """The same for columns: Excel's outline_columns.xlsx has ``outlineLevelCol="1"``."""
        ours = write(tmp_path, letters(), column_groups=FIXTURE_COLUMN_GROUPS)
        assert format_attribute(ours, "outlineLevelCol") == "1"
        assert format_attribute(native("outline_columns.xlsx"), "outlineLevelCol") == "1"


# ---------------------------------------------------------------------------
# What Excel reads: opt-in, Windows with Excel only.

PWSH = shutil.which("pwsh")
EXCEL_WANTED = os.environ.get("XLSXTURBO_EXCEL") == "1"


def excel_outline(path: Path, rows: int, columns: int) -> dict[str, Any]:
    """Ask Excel for the outline level and hidden state of the first rows and columns."""
    assert PWSH is not None
    run = subprocess.run(  # noqa: S603 - fixed repository script and resolved interpreter
        [PWSH, "-NoProfile", "-File", str(REPO_ROOT / "scripts" / "excel_read_outline.ps1"),
         "-Path", str(path), "-Rows", str(rows), "-Columns", str(columns)],
        capture_output=True, text=True, encoding="utf-8", timeout=180, check=False,
    )
    assert run.returncode == 0, run.stdout + run.stderr
    result: dict[str, Any] = json.loads(run.stdout.strip().splitlines()[-1])
    return result


@pytest.mark.skipif(
    not (EXCEL_WANTED and sys.platform == "win32" and PWSH and repo_checkout_available()),
    reason="reads outlines in Excel: set XLSXTURBO_EXCEL=1 on Windows with Excel",
)
class TestReadInExcel:
    """Excel builds the same outline from xlsxturbo's file as from its own."""

    @pytest.mark.parametrize(
        ("fixture", "sheet_view"),
        [("outline_rows.xlsx", None), ("outline_rows_summary_above.xlsx", {"summary_rows_below": False})],
    )
    @MODES
    def test_rows(
        self, tmp_path: Path, fixture: str, sheet_view: SheetViewOptions | None, constant_memory: bool
    ) -> None:
        """Levels, hidden rows and the summary position agree for rows 1 .. 16.

        Args:
            tmp_path: pytest's per-test temporary directory.
            fixture: Excel's file for the same groups.
            sheet_view: The summary setting of that file.
            constant_memory: The export mode under test.
        """
        path = tmp_path / "rows.xlsx"
        xlsxturbo.df_to_xlsx(
            numbers(), path, row_groups=FIXTURE_ROW_GROUPS, sheet_view=sheet_view, constant_memory=constant_memory
        )
        ours = excel_outline(path, 16, 2)
        theirs = excel_outline(NATIVE / fixture, 16, 2)
        assert ours == theirs
        assert theirs["rows"]["9"] == [3, True]

    @MODES
    def test_columns(self, tmp_path: Path, constant_memory: bool) -> None:
        """Levels and hidden columns agree for columns A .. I.

        Args:
            tmp_path: pytest's per-test temporary directory.
            constant_memory: The export mode under test.
        """
        path = tmp_path / "cols.xlsx"
        xlsxturbo.df_to_xlsx(letters(), path, column_groups=FIXTURE_COLUMN_GROUPS, constant_memory=constant_memory)
        ours = excel_outline(path, 2, 9)
        theirs = excel_outline(NATIVE / "outline_columns.xlsx", 2, 9)
        assert ours == theirs
        assert theirs["columns"]["3"] == [2, True]
