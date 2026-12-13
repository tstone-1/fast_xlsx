"""Tests for ``table_options``: the total row, banding, filter and alt text of a frame's table.

Every accepted key is checked in the written table part (``xl/tables/table1.xml``) or the
sheet XML, against a control written by the same call without the key, which must not
carry the fragment. The total row is one more row of the table, so the tests also check
everything that reads a frame's extent: the next frame on the sheet, ``startrow``'s limit,
cell writes, a pivot table's source and the capped autofit.
"""

from __future__ import annotations

import re
import warnings
import zipfile
from pathlib import Path
from types import MappingProxyType
from typing import Any

import numpy as np
import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo import ExportOptions
from xlsxturbo.types import SheetOptions, TableOptions

TABLE = "xl/tables/table1.xml"
SHEET = "xl/worksheets/sheet1.xml"


def _untyped(value: Any) -> Any:
    """A deliberately ill-typed argument, passed past the type checker."""
    return value


def _frame() -> pd.DataFrame:
    """Three columns, three rows: the table is A1:C4, its total row row 5."""
    return pd.DataFrame({"Name": ["a", "b", "c"], "q1": [1, 2, 3], "q2": [1.5, 2.5, 3.5]})


def _part(path: str | Path, part: str) -> str:
    """One part of the written package, as text."""
    with zipfile.ZipFile(path) as package:
        return package.read(part).decode("utf-8")


def _parts(path: str | Path) -> list[str]:
    """The names of every part of the package."""
    with zipfile.ZipFile(path) as package:
        return package.namelist()


def _write(tmp_path: Path, name: str = "t.xlsx", **kwargs: Any) -> Path:
    """Write the three-row frame as a Medium2 table with the given options."""
    path = tmp_path / name
    xlsxturbo.df_to_xlsx(_frame(), path, table_style="Medium2", **kwargs)
    return path


def _cell(path: str | Path, ref: str) -> str:
    """The ``<c>`` element of one cell of the first sheet."""
    match = re.search(rf'<c r="{ref}"[^>]*?(?:/>|>.*?</c>)', _part(path, SHEET))
    assert match, ref
    return match.group(0)


def _widths(path: str | Path) -> dict[int, float]:
    """Column widths of the first sheet, by zero-based column."""
    return {
        int(m.group(1)) - 1: float(m.group(2))
        for m in re.finditer(r'<col min="(\d+)" max="\d+" width="([\d.]+)"', _part(path, SHEET))
    }


# key -> (value, fragment of the table part written with it, absent without it)
TABLE_KEYS: dict[str, tuple[Any, str]] = {
    "total_row": (True, 'ref="A1:C5" totalsRowCount="1"'),
    "banded_rows": (False, 'showRowStripes="0"'),
    "banded_columns": (True, 'showColumnStripes="1"'),
    "first_column": (True, 'showFirstColumn="1"'),
    "last_column": (True, 'showLastColumn="1"'),
    "alt_text": ("Sales by name", 'altTextSummary="Sales by name"'),
    "alt_text_title": ("Sales", 'altText="Sales"'),
}


class TestTableKeys:
    """Each table-wide key reaches the table part; the same call without it does not."""

    @pytest.mark.parametrize("key", sorted(TABLE_KEYS))
    def test_key_is_written(self, key: str, tmp_path: Path) -> None:
        """Each key's fragment is in the table part, and not in the control's."""
        value, fragment = TABLE_KEYS[key]
        assert fragment in _part(_write(tmp_path, table_options={key: value}), TABLE)
        assert fragment not in _part(_write(tmp_path, "control.xlsx"), TABLE)

    def test_autofilter_false_drops_the_filter_buttons(self, tmp_path: Path) -> None:
        """Without buttons the table part has no ``<autoFilter>``; Excel's default has one."""
        assert "<autoFilter" not in _part(_write(tmp_path, table_options={"autofilter": False}), TABLE)
        assert '<autoFilter ref="A1:C4"/>' in _part(_write(tmp_path, "control.xlsx"), TABLE)

    def test_every_key_is_covered(self) -> None:
        """The table above and the columns tests below cover every key the option takes."""
        assert set(TABLE_KEYS) | {"autofilter", "columns"} == set(TableOptions.__annotations__)

    def test_defaults_given_explicitly_write_the_same_part(self, tmp_path: Path) -> None:
        """Excel's defaults, set explicitly, change nothing in the table part."""
        defaults = {
            "total_row": False,
            "banded_rows": True,
            "banded_columns": False,
            "first_column": False,
            "last_column": False,
            "autofilter": True,
        }
        written = _part(_write(tmp_path, table_options=defaults), TABLE)
        assert written == _part(_write(tmp_path, "control.xlsx"), TABLE)

    def test_empty_dict_and_none_change_nothing(self, tmp_path: Path) -> None:
        """Empty dict and none change nothing."""
        control = _part(_write(tmp_path, "control.xlsx"), TABLE)
        assert _part(_write(tmp_path, "empty.xlsx", table_options={}), TABLE) == control
        assert _part(_write(tmp_path, "none.xlsx", table_options=None), TABLE) == control

    def test_numpy_bool_is_a_bool(self, tmp_path: Path) -> None:
        """Numpy bool is a bool."""
        path = _write(tmp_path, table_options={"banded_columns": np.bool_(True)})
        assert 'showColumnStripes="1"' in _part(path, TABLE)

    def test_any_mapping_is_accepted(self, tmp_path: Path) -> None:
        """Any mapping is accepted."""
        options = MappingProxyType({"total_row": True, "columns": MappingProxyType({"q1": {"total_function": "sum"}})})
        path = _write(tmp_path, table_options=_untyped(options))
        assert 'totalsRowFunction="sum"' in _part(path, TABLE)

    def test_the_return_value_counts_the_frame_rows(self, tmp_path: Path) -> None:
        """The total row is the table's, not the frame's: (header + 3 rows, 3 columns)."""
        options: TableOptions = {"total_row": True}
        written = xlsxturbo.df_to_xlsx(_frame(), tmp_path / "r.xlsx", table_style="Medium2", table_options=options)
        assert written == (4, 3)


# function name -> (SUBTOTAL code, the totalsRowFunction the table part names)
FUNCTIONS: dict[str, tuple[int, str]] = {
    "average": (101, "average"),
    "count_nums": (102, "countNums"),
    "count": (103, "count"),
    "max": (104, "max"),
    "min": (105, "min"),
    "std_dev": (107, "stdDev"),
    "sum": (109, "sum"),
    "var": (110, "var"),
}


class TestTotalRow:
    """The total row: one function or label per column, written by the table."""

    @pytest.mark.parametrize("function", sorted(FUNCTIONS))
    def test_function_is_written(self, function: str, tmp_path: Path) -> None:
        """The function reaches the table part and the cell, as a SUBTOTAL formula with a cached 0."""
        code, xml_name = FUNCTIONS[function]
        options: TableOptions = {"total_row": True, "columns": {"q1": {"total_function": function}}}
        path = _write(tmp_path, table_options=options)
        assert f'<tableColumn id="2" name="q1" totalsRowFunction="{xml_name}"/>' in _part(path, TABLE)
        # The cached result is 0: Excel recalculates it when the file opens.
        assert _cell(path, "B5") == f'<c r="B5"><f>SUBTOTAL({code},[q1])</f><v>0</v></c>'
        control = _write(tmp_path, "control.xlsx", table_options={"total_row": True})
        assert "totalsRowFunction" not in _part(control, TABLE)
        assert "SUBTOTAL" not in _part(control, SHEET)

    def test_every_function_name_is_covered(self) -> None:
        """Every function name is covered."""
        assert set(FUNCTIONS) == {"average", "count", "count_nums", "max", "min", "std_dev", "sum", "var"}

    def test_label_is_written_to_the_table_and_the_cell(self, tmp_path: Path) -> None:
        """Label is written to the table and the cell."""
        options: TableOptions = {"total_row": True, "columns": {"Name": {"total_label": "Total"}}}
        path = _write(tmp_path, table_options=options)
        assert '<tableColumn id="1" name="Name" totalsRowLabel="Total"/>' in _part(path, TABLE)
        assert 't="s"' in _cell(path, "A5")
        assert "Total" in _part(path, "xl/sharedStrings.xml")
        assert "totalsRowLabel" not in _part(_write(tmp_path, "control.xlsx", table_options={"total_row": True}), TABLE)

    def test_custom_formula_is_written_whole(self, tmp_path: Path) -> None:
        """A formula ending in '}' keeps it (upstream #233); the '=' is dropped as everywhere."""
        options: TableOptions = {"total_row": True, "columns": {"q2": {"total_function": '=SUM([q2])&"}"'}}}
        path = _write(tmp_path, table_options=options)
        table = _part(path, TABLE)
        assert 'totalsRowFunction="custom"><totalsRowFormula>SUM([q2])&amp;"}"</totalsRowFormula>' in table
        assert '<f>SUM([q2])&amp;"}"</f>' in _cell(path, "C5")

    def test_a_total_row_without_columns_is_empty(self, tmp_path: Path) -> None:
        """A total row without columns is empty."""
        path = _write(tmp_path, table_options={"total_row": True})
        assert 'ref="A1:C5" totalsRowCount="1"' in _part(path, TABLE)
        assert '<row r="5"' not in _part(path, SHEET)

    def test_a_pattern_sets_every_column_it_matches(self, tmp_path: Path) -> None:
        """A pattern sets every column it matches."""
        options: TableOptions = {"total_row": True, "columns": {"q*": {"total_function": "max"}}}
        table = _part(_write(tmp_path, table_options=options), TABLE)
        assert 'name="q1" totalsRowFunction="max"' in table
        assert 'name="q2" totalsRowFunction="max"' in table
        assert 'name="Name" totalsRowFunction' not in table

    def test_the_first_matching_key_wins(self, tmp_path: Path) -> None:
        """As in column_formats: dict order decides, the exact name does not take precedence."""
        options: TableOptions = {
            "total_row": True,
            "columns": {"q*": {"total_function": "max"}, "q1": {"total_function": "sum"}},
        }
        table = _part(_write(tmp_path, table_options=options), TABLE)
        assert 'name="q1" totalsRowFunction="max"' in table

    def test_a_none_entry_sets_nothing(self, tmp_path: Path) -> None:
        """A none entry sets nothing."""
        options = {"total_row": True, "columns": {"q1": None}}
        assert "totalsRowFunction" not in _part(_write(tmp_path, table_options=_untyped(options)), TABLE)

    @pytest.mark.parametrize(
        ("column", "reference"),
        [("it's", "[it''s]"), ("no#", "[no'#]"), ("a[b]", "[a'[b']]")],
    )
    def test_special_characters_are_escaped_in_the_formula(self, column: str, reference: str, tmp_path: Path) -> None:
        """Special characters are escaped in the formula."""
        path = tmp_path / "e.xlsx"
        df = pd.DataFrame({column: [1, 2]})
        options: TableOptions = {"total_row": True, "columns": {column: {"total_function": "sum"}}}
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        assert f"<f>SUBTOTAL(109,{reference})</f>" in _cell(path, "A4")

    @pytest.mark.parametrize("column", ["cost@site", "@When", "@", "a@@b", "test@"])
    def test_named_total_on_at_header(self, column: str, tmp_path: Path) -> None:
        """Excel resolves a named function against its table column, even beside When."""
        df = pd.DataFrame({"When": [1, 2], column: [35, 7]})
        options: TableOptions = {"total_row": True, "columns": {column: {"total_function": "sum"}}}
        path = tmp_path / "total.xlsx"
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        assert f'name="{column}" totalsRowFunction="sum"' in _part(path, TABLE)
        assert f"<f>SUBTOTAL(109,[{column}])</f>" in _cell(path, "B4")

    def test_header_format_and_totals_share_the_columns(self, tmp_path: Path) -> None:
        """Header format and totals share the columns."""
        options: TableOptions = {"total_row": True, "columns": {"q1": {"total_function": "sum"}}}
        path = _write(tmp_path, table_options=options, header_format={"bold": True})
        assert 'totalsRowFunction="sum"' in _part(path, TABLE)
        assert "<b/>" in _part(path, "xl/styles.xml")

    def test_formula_columns_stay_outside_the_table(self, tmp_path: Path) -> None:
        """The table spans the frame's columns; a formula column is beside it, without a total."""
        options: TableOptions = {"total_row": True, "columns": {"q1": {"total_function": "sum"}}}
        path = _write(tmp_path, table_options=options, formula_columns={"Both": "=B{row}+C{row}"})
        assert 'ref="A1:C5"' in _part(path, TABLE)
        assert '<c r="D5"' not in _part(path, SHEET)


class TestNoTable:
    """table_options is refused where the options write no table."""

    def test_without_table_style(self, tmp_path: Path) -> None:
        """Without table style."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "t.xlsx", table_options={"total_row": True})
        assert str(caught.value) == (
            "table_options sets up the Excel table of the frame, and table_style is not set, so no table is "
            "written. Set table_style, or leave out table_options"
        )

    def test_with_header_false(self, tmp_path: Path) -> None:
        """With header false."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            _write(tmp_path, header=False, table_options={"total_row": True})
        assert str(caught.value) == (
            "table_options sets up the Excel table of the frame, and header=False writes no table. Set "
            "header=True, or leave out table_options"
        )

    def test_control_table_name_without_table_style_is_still_ignored(self, tmp_path: Path) -> None:
        """The older option keeps its behaviour: no table and no error."""
        path = tmp_path / "t.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, table_name="Sales")
        assert not [p for p in _parts(path) if p.startswith("xl/tables/")]

    def test_an_empty_dict_without_table_style_is_not_refused(self, tmp_path: Path) -> None:
        """An empty dict without table style is not refused."""
        xlsxturbo.df_to_xlsx(_frame(), tmp_path / "t.xlsx", table_options={})

    def test_an_empty_frame_follows_table_style(self, tmp_path: Path) -> None:
        """No data rows, no table, and no error: that depends on the data, not the options."""
        path = tmp_path / "t.xlsx"
        empty = pd.DataFrame({"a": pd.Series([], dtype=int)})
        xlsxturbo.df_to_xlsx(empty, path, table_style="Medium2", table_options={"total_row": True})
        assert not [p for p in _parts(path) if p.startswith("xl/tables/")]

    def test_constant_memory_skips_it_with_the_table(self, tmp_path: Path) -> None:
        """Constant memory skips it with the table."""
        path = tmp_path / "t.xlsx"
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            xlsxturbo.df_to_xlsx(
                _frame(), path, table_style="Medium2", table_options={"total_row": True}, constant_memory=True
            )
        messages = [str(w.message) for w in caught]
        assert messages == ["sheet 'Sheet1': constant_memory=True disables these features: table_style, table_options"]
        assert not [p for p in _parts(path) if p.startswith("xl/tables/")]

    def test_constant_memory_still_refuses_options_without_a_table(self, tmp_path: Path) -> None:
        """Constant memory still refuses options without a table."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="table_style is not set"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "t.xlsx", table_options={"total_row": True}, constant_memory=True)


# (table_options, exception, the message after "sheet 'Sheet1': table_options")
REFUSED: list[tuple[Any, type[Exception], str]] = [
    (
        {"zoom": 1},
        xlsxturbo.ConfigurationError,
        ": unknown option 'zoom'. Valid: total_row, columns, banded_rows, banded_columns, first_column, "
        "last_column, autofilter, alt_text, alt_text_title",
    ),
    ({"total_row": "yes"}, xlsxturbo.ConfigurationTypeError, ": 'total_row' must be a bool, got str"),
    ({"banded_rows": 1}, xlsxturbo.ConfigurationTypeError, ": 'banded_rows' must be a bool, got int"),
    ({"banded_columns": "x"}, xlsxturbo.ConfigurationTypeError, ": 'banded_columns' must be a bool, got str"),
    ({"first_column": 1.0}, xlsxturbo.ConfigurationTypeError, ": 'first_column' must be a bool, got float"),
    ({"last_column": []}, xlsxturbo.ConfigurationTypeError, ": 'last_column' must be a bool, got list"),
    ({"autofilter": "no"}, xlsxturbo.ConfigurationTypeError, ": 'autofilter' must be a bool, got str"),
    ({"alt_text": 5}, xlsxturbo.ConfigurationTypeError, ": 'alt_text' must be a string, got int"),
    ({"alt_text_title": b"x"}, xlsxturbo.ConfigurationTypeError, ": 'alt_text_title' must be a string, got bytes"),
    (
        {"alt_text": "a\nb"},
        xlsxturbo.ConfigurationError,
        ": 'alt_text' contains the control character U+000A, which a table cannot hold",
    ),
    (
        {"alt_text_title": "x" * 256},
        xlsxturbo.ConfigurationError,
        ": 'alt_text_title' is 256 characters long, counting a character outside the Basic Multilingual "
        "Plane, such as an emoji, as two, and a table takes at most 255",
    ),
    (
        {"alt_text": "a_x000D_b"},
        xlsxturbo.ConfigurationError,
        ": 'alt_text' holds '_x' with four hex digits and '_', which Excel reads as an escaped character",
    ),
    (
        {"alt_text": "a\ud800"},
        xlsxturbo.ConfigurationError,
        ": 'alt_text' holds a lone surrogate, one half of a UTF-16 pair on its own, which is a character "
        "that cannot be encoded",
    ),
    ({"columns": ["q1"]}, xlsxturbo.ConfigurationTypeError, ": 'columns' must be a dict, got list"),
    (
        {"total_row": True, "columns": {1: {"total_function": "sum"}}},
        xlsxturbo.ConfigurationTypeError,
        ": 'columns' keys must be column names (strings), got int",
    ),
    (
        {"total_row": True, "columns": {"q1": "sum"}},
        xlsxturbo.ConfigurationTypeError,
        "['columns']['q1'] must be a dict, got str",
    ),
    (
        {"total_row": True, "columns": {"q1": {"function": "sum"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: unknown option 'function'. Valid: total_function, total_label",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": "summ"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' must be one of 'average', 'count', 'count_nums', 'max', 'min', "
        "'std_dev', 'sum', 'var' or a formula starting with '=', got 'summ'",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": "SUM"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' must be one of 'average', 'count', 'count_nums', 'max', 'min', "
        "'std_dev', 'sum', 'var' or a formula starting with '=', got 'SUM'",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": 9}}},
        xlsxturbo.ConfigurationTypeError,
        "['columns']['q1']: 'total_function' must be a string, got int",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": "=  "}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' is a formula with nothing after the '='",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": "=" + "1+" * 4096 + "1"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' is a formula 8194 characters long, counting a character outside "
        "the Basic Multilingual Plane, such as an emoji, as two, and Excel takes at most 8192",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": "=SUM(Table1[@q1])"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' holds '@' outside a string and a quoted sheet name, which Excel "
        "does not store in a formula; write '@ for an '@' in a column name",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_function": "sum", "total_label": "x"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' and 'total_label' are both set, and a total-row cell shows one "
        "of them. Set one",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_label": 3}}},
        xlsxturbo.ConfigurationTypeError,
        "['columns']['q1']: 'total_label' must be a string, got int",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_label": "a\tb"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_label' contains the control character U+0009, which a table cannot hold",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_label": "y" * 256}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_label' is 256 characters long, counting a character outside the Basic "
        "Multilingual Plane, such as an emoji, as two, and a table takes at most 255",
    ),
    (
        {"columns": {"q1": {"total_function": "sum"}}},
        xlsxturbo.ConfigurationError,
        ": 'columns' sets a 'total_function' for the total row, and 'total_row' is not True, so there is no "
        "total row to show it. Set 'total_row': True",
    ),
    (
        {"total_row": False, "columns": {"Name": {"total_label": "Total"}}},
        xlsxturbo.ConfigurationError,
        ": 'columns' sets a 'total_label' for the total row, and 'total_row' is not True, so there is no "
        "total row to show it. Set 'total_row': True",
    ),
    # An empty text writes nothing; the key left out says the same, and stays open.
    (
        {"alt_text": ""},
        xlsxturbo.ConfigurationError,
        ": 'alt_text' is an empty string, which writes nothing: leave the key out",
    ),
    (
        {"alt_text_title": ""},
        xlsxturbo.ConfigurationError,
        ": 'alt_text_title' is an empty string, which writes nothing: leave the key out",
    ),
    (
        {"total_row": True, "columns": {"q1": {"total_label": ""}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_label' is an empty string, which writes nothing: leave the key out",
    ),
    # 128 emoji are 256 UTF-16 units, as Excel counts them; 127 fit.
    (
        {"alt_text": "\U0001f600" * 128},
        xlsxturbo.ConfigurationError,
        ": 'alt_text' is 256 characters long, counting a character outside the Basic Multilingual Plane, "
        "such as an emoji, as two, and a table takes at most 255",
    ),
    # An escaped quote inside brackets does not escape the '@' after it.
    (
        {"total_row": True, "columns": {"q1": {"total_function": "=SUBTOTAL(109,[it''@s])"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' holds '@' outside a string and a quoted sheet name, which Excel "
        "does not store in a formula; write '@ for an '@' in a column name",
    ),
    # A quoted sheet name ends at its closing quote; an '@' after it is an operator.
    (
        {"total_row": True, "columns": {"q1": {"total_function": "='a''b'!A1+@B1"}}},
        xlsxturbo.ConfigurationError,
        "['columns']['q1']: 'total_function' holds '@' outside a string and a quoted sheet name, which Excel "
        "does not store in a formula; write '@ for an '@' in a column name",
    ),
]


class TestRefused:
    """Every key is checked before the workbook exists, with the option, sheet and key named."""

    @pytest.mark.parametrize(("options", "error", "message"), REFUSED)
    def test_df_to_xlsx_names_the_sheet_option_and_key(
        self, options: Any, error: type[Exception], message: str, tmp_path: Path
    ) -> None:
        """Df to xlsx names the sheet option and key."""
        with pytest.raises(error) as caught:
            _write(tmp_path, table_options=options)
        assert str(caught.value) == "sheet 'Sheet1': table_options" + message

    def test_a_per_sheet_dict_names_the_entry(self, tmp_path: Path) -> None:
        """A per sheet dict names the entry."""
        sheets: list[Any] = [(_frame(), "Data", {"table_style": "Medium2", "table_options": {"total_row": 1}})]
        with pytest.raises(xlsxturbo.ConfigurationTypeError) as caught:
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")
        assert str(caught.value) == "sheets[0] ('Data'): table_options: 'total_row' must be a bool, got int"

    def test_a_workbook_wide_failure_names_the_option(self, tmp_path: Path) -> None:
        """A workbook wide failure names the option."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError) as caught:
            xlsxturbo.dfs_to_xlsx([(_frame(), "Data")], tmp_path / "t.xlsx", table_options=_untyped({"total_row": 1}))
        assert str(caught.value) == "table_options: 'total_row' must be a bool, got int"

    def test_a_non_dict_is_refused(self, tmp_path: Path) -> None:
        """A non dict is refused."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="table_options"):
            _write(tmp_path, table_options=_untyped(True))
        sheets: list[Any] = [(_frame(), "Data", {"table_style": "Medium2", "table_options": True})]
        with pytest.raises(xlsxturbo.ConfigurationTypeError) as caught:
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")
        assert str(caught.value) == "sheets[0] ('Data'): table_options must be a dict, got bool"

    def test_a_key_matching_no_column_is_refused(self, tmp_path: Path) -> None:
        """A key matching no column is refused."""
        options: TableOptions = {"total_row": True, "columns": {"q9": {"total_function": "sum"}}}
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            _write(tmp_path, table_options=options)
        assert str(caught.value) == "table_options['columns']['q9']: pattern matched no column of the table"

    def test_a_formula_column_is_not_a_column_of_the_table(self, tmp_path: Path) -> None:
        """A formula column is not a column of the table."""
        options: TableOptions = {"total_row": True, "columns": {"Both": {"total_function": "sum"}}}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"\['Both'\]: pattern matched no column"):
            _write(tmp_path, table_options=options, formula_columns={"Both": "=B{row}+C{row}"})

    def test_column_names_are_matched_exactly(self, tmp_path: Path) -> None:
        """Column names are matched exactly."""
        options: TableOptions = {"total_row": True, "columns": {"Q1": {"total_function": "sum"}}}
        with pytest.raises(xlsxturbo.ConfigurationError, match="pattern matched no column"):
            _write(tmp_path, table_options=options)

    def test_no_message_reaches_stderr(self, tmp_path: Path, capfd: pytest.CaptureFixture[str]) -> None:
        """No message reaches stderr."""
        options: TableOptions = {"total_row": True, "columns": {"Name": {"total_label": "Total"}}}
        _write(tmp_path, table_options=options, autofit=True)
        assert capfd.readouterr().err == ""


class TestTheTotalRowOccupiesARow:
    """Everything that reads a frame's extent counts the total row."""

    def test_startrow_leaves_room_for_it(self, tmp_path: Path) -> None:
        """Startrow leaves room for it."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            _write(tmp_path, startrow=1048572, table_options={"total_row": True})
        assert str(caught.value) == (
            "startrow=1048572 leaves room for 4 rows, but the frame needs 5 (3 data rows plus the header and "
            "the total row)"
        )
        # The last row that fits: the total row on row 1048576.
        assert 'ref="A1048572:C1048576"' in _part(
            _write(tmp_path, "fits.xlsx", startrow=1048571, table_options={"total_row": True}), TABLE
        )

    def test_control_the_same_startrow_fits_without_it(self, tmp_path: Path) -> None:
        """Control the same startrow fits without it."""
        _write(tmp_path, startrow=1048572)

    def test_the_next_frame_may_not_start_on_it(self, tmp_path: Path) -> None:
        """The next frame may not start on it."""
        sheets: list[Any] = [
            (_frame(), "S", {"table_style": "Medium2", "table_options": {"total_row": True}}),
            (_frame(), "S", {"startrow": 4}),
        ]
        with pytest.raises(xlsxturbo.FrameOverlapError) as caught:
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")
        assert str(caught.value) == (
            "sheets[0] and sheets[1] overlap on sheet 'S': rows 1-5 and rows 5-8. Move one of them with startrow."
        )

    def test_control_the_row_after_it_is_free(self, tmp_path: Path) -> None:
        """Control the row after it is free."""
        sheets: list[Any] = [
            (_frame(), "S", {"table_style": "Medium2", "table_options": {"total_row": True}}),
            (_frame(), "S", {"startrow": 5}),
        ]
        xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")

    def test_control_without_it_the_frame_ends_a_row_earlier(self, tmp_path: Path) -> None:
        """Control without it the frame ends a row earlier."""
        sheets: list[Any] = [(_frame(), "S", {"table_style": "Medium2"}), (_frame(), "S", {"startrow": 4})]
        xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")

    def test_a_workbook_wide_total_row_counts_too(self, tmp_path: Path) -> None:
        """A workbook wide total row counts too."""
        sheets: list[Any] = [(_frame(), "S"), (_frame(), "S", {"startrow": 4})]
        with pytest.raises(xlsxturbo.FrameOverlapError):
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx", table_style="Medium2", table_options={"total_row": True})

    @pytest.mark.parametrize(
        ("option", "message"),
        [
            ({"cells": {"B5": 1}}, "cells['B5'] writes cell B5"),
            ({"merged_ranges": [("A5:B5", "x")]}, "merged_ranges['A5:B5'] writes cell A5"),
            ({"hyperlinks": [("C5", "https://example.com")]}, "hyperlinks['C5'] writes cell C5"),
        ],
    )
    def test_a_cell_write_into_it_is_refused(self, option: dict[str, Any], message: str, tmp_path: Path) -> None:
        """A cell write into it is refused."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            _write(tmp_path, table_options={"total_row": True}, **option)
        assert str(caught.value) == (
            f"{message}, in the total row of the table that table_options adds (A5:C5); the table writes that "
            "row itself, so keep the write out of it"
        )

    def test_control_cell_writes_beside_it_are_taken(self, tmp_path: Path) -> None:
        """Control cell writes beside it are taken."""
        path = _write(tmp_path, table_options={"total_row": True}, cells={"D5": "beside", "B6": "below"})
        assert "beside" in _part(path, "xl/sharedStrings.xml")

    def test_control_the_same_cell_write_without_a_total_row(self, tmp_path: Path) -> None:
        """Control the same cell write without a total row."""
        _write(tmp_path, cells={"B5": 1})

    def test_a_later_entrys_cell_write_into_it_is_refused(self, tmp_path: Path) -> None:
        """A later entrys cell write into it is refused."""
        sheets: list[Any] = [
            (_frame(), "S", {"table_style": "Medium2", "table_options": {"total_row": True}}),
            (_frame(), "S", {"startrow": 6, "cells": {"A5": "x"}}),
        ]
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"^sheet 'S': cells\['A5'\] writes cell A5"):
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")

    def test_a_pivot_source_stops_above_it(self, tmp_path: Path) -> None:
        """A pivot source stops above it."""
        path = _write(
            tmp_path,
            table_options={"total_row": True, "columns": {"q1": {"total_function": "sum"}}},
            pivot_tables={"Pivot!A3": {"rows": ["Name"], "values": ["q1"]}},
        )
        cache = _part(path, "xl/pivotCache/pivotCacheDefinition1.xml")
        assert '<worksheetSource ref="A1:C4" sheet="Sheet1"/>' in cache

    def test_a_pivot_table_may_not_be_placed_on_it(self, tmp_path: Path) -> None:
        """Refused before the writer is called, naming the frame with its total row."""
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            _write(
                tmp_path,
                table_options={"total_row": True},
                pivot_tables={"A5": {"rows": ["Name"], "values": ["q1"]}},
            )
        assert str(caught.value) == (
            "sheet 'Sheet1': pivot_tables['A5']: cell A5 on sheet 'Sheet1' is inside the frame written at "
            "A1:C5; place the pivot table outside every frame"
        )

    def test_control_a_pivot_table_one_row_lower_is_placed(self, tmp_path: Path) -> None:
        """Control a pivot table one row lower is placed."""
        path = _write(
            tmp_path,
            table_options={"total_row": True},
            pivot_tables={"A7": {"rows": ["Name"], "values": ["q1"]}},
        )
        assert "xl/pivotTables/pivotTable1.xml" in _parts(path)

    def test_the_capped_autofit_makes_room_for_a_label(self, tmp_path: Path) -> None:
        """The capped autofit makes room for a label."""
        label = "Grand total of everything"
        options: TableOptions = {"total_row": True, "columns": {"Name": {"total_label": label}}}
        path = _write(tmp_path, table_options=options, autofit=True, column_widths={"_all": 60})
        # The width a data cell holding the label gets, without a table.
        same_text = tmp_path / "same.xlsx"
        xlsxturbo.df_to_xlsx(pd.DataFrame({"Name": [label]}), same_text, autofit=True, column_widths={"_all": 60})
        assert _widths(path)[0] == _widths(same_text)[0]
        control = _write(
            tmp_path, "control.xlsx", table_options={"total_row": True}, autofit=True, column_widths={"_all": 60}
        )
        assert _widths(control)[0] < len(label)

    def test_the_writers_autofit_counts_a_label_too(self, tmp_path: Path) -> None:
        """The writers autofit counts a label too."""
        label = "Grand total of everything"
        options: TableOptions = {"total_row": True, "columns": {"Name": {"total_label": label}}}
        wide = _widths(_write(tmp_path, table_options=options, autofit=True))[0]
        narrow = _widths(_write(tmp_path, "control.xlsx", table_options={"total_row": True}, autofit=True))[0]
        assert wide > narrow


class TestFilterButtonAllowance:
    """The capped autofit adds room for a filter button only where the table shows one."""

    def test_no_buttons_no_allowance(self, tmp_path: Path) -> None:
        """No buttons no allowance."""
        df = pd.DataFrame({"A long header name": [1]})
        kwargs: dict[str, Any] = {"table_style": "Medium2", "autofit": True, "column_widths": {"_all": 60}}
        with_buttons = tmp_path / "b.xlsx"
        xlsxturbo.df_to_xlsx(df, with_buttons, **kwargs)
        without = tmp_path / "n.xlsx"
        xlsxturbo.df_to_xlsx(df, without, table_options={"autofilter": False}, **kwargs)
        # The two references: a plain-range filter has buttons, a plain export has none.
        filtered = tmp_path / "f.xlsx"
        xlsxturbo.df_to_xlsx(df, filtered, autofilter=True, autofit=True, column_widths={"_all": 60})
        plain = tmp_path / "p.xlsx"
        xlsxturbo.df_to_xlsx(df, plain, autofit=True, column_widths={"_all": 60})
        assert _widths(with_buttons)[0] == _widths(filtered)[0]
        assert _widths(without)[0] == _widths(plain)[0]
        assert _widths(without)[0] < _widths(with_buttons)[0]


class TestSeveralFramesAndEntryPoints:
    """Frame-bound: each frame has its own table and its own table_options."""

    def test_two_tables_on_one_sheet_each_get_a_total_row(self, tmp_path: Path) -> None:
        """Two tables on one sheet each get a total row."""
        path = tmp_path / "t.xlsx"
        sheets: list[Any] = [
            (_frame(), "S", {"table_options": {"total_row": True, "columns": {"q1": {"total_function": "sum"}}}}),
            (
                _frame(),
                "S",
                {"startrow": 6, "table_options": {"total_row": True, "columns": {"q2": {"total_function": "min"}}}},
            ),
        ]
        xlsxturbo.dfs_to_xlsx(sheets, path, table_style="Medium2")
        first, second = _part(path, "xl/tables/table1.xml"), _part(path, "xl/tables/table2.xml")
        assert 'ref="A1:C5" totalsRowCount="1"' in first
        assert 'name="q1" totalsRowFunction="sum"' in first
        assert 'ref="A7:C11" totalsRowCount="1"' in second
        assert 'name="q2" totalsRowFunction="min"' in second
        assert "<f>SUBTOTAL(105,[q2])</f>" in _cell(path, "C11")

    def test_the_workbook_wide_keyword_reaches_every_frame(self, tmp_path: Path) -> None:
        """The workbook wide keyword reaches every frame."""
        path = tmp_path / "t.xlsx"
        sheets: list[Any] = [(_frame(), "A"), (_frame(), "S"), (_frame(), "S", {"startrow": 6})]
        xlsxturbo.dfs_to_xlsx(sheets, path, table_style="Medium2", table_options={"banded_columns": True})
        for n in (1, 2, 3):
            assert 'showColumnStripes="1"' in _part(path, f"xl/tables/table{n}.xml")

    def test_a_per_sheet_dict_overrides_the_keyword(self, tmp_path: Path) -> None:
        """A per sheet dict overrides the keyword."""
        path = tmp_path / "t.xlsx"
        sheets: list[Any] = [(_frame(), "A", {"table_options": {"first_column": True}}), (_frame(), "B")]
        xlsxturbo.dfs_to_xlsx(sheets, path, table_style="Medium2", table_options={"banded_columns": True})
        first, second = _part(path, "xl/tables/table1.xml"), _part(path, "xl/tables/table2.xml")
        assert 'showFirstColumn="1"' in first
        assert 'showColumnStripes="0"' in first
        assert 'showColumnStripes="1"' in second

    def test_an_empty_per_sheet_dict_switches_the_keyword_off(self, tmp_path: Path) -> None:
        """An empty per sheet dict switches the keyword off."""
        path = tmp_path / "t.xlsx"
        sheets: list[Any] = [(_frame(), "A", {"table_options": {}}), (_frame(), "B")]
        xlsxturbo.dfs_to_xlsx(sheets, path, table_style="Medium2", table_options={"banded_columns": True})
        assert 'showColumnStripes="0"' in _part(path, "xl/tables/table1.xml")
        assert 'showColumnStripes="1"' in _part(path, "xl/tables/table2.xml")

    def test_an_empty_per_sheet_dict_lets_a_sheet_without_table_style_through(self, tmp_path: Path) -> None:
        """An empty per sheet dict lets a sheet without table style through."""
        sheets: list[Any] = [(_frame(), "A", {"table_style": None, "table_options": {}}), (_frame(), "B")]
        xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx", table_style="Medium2", table_options={"total_row": True})

    def test_a_workbook_wide_keyword_on_a_sheet_without_a_table_is_refused(self, tmp_path: Path) -> None:
        """A workbook wide keyword on a sheet without a table is refused."""
        sheets: list[Any] = [(_frame(), "A", {"table_style": None}), (_frame(), "B")]
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx", table_style="Medium2", table_options={"total_row": True})
        assert str(caught.value) == (
            "sheet 'A': table_options sets up the Excel table of the frame, and table_style is not set, so no "
            "table is written. Set table_style, or leave out table_options, or pass 'table_options': {} in this "
            "sheet's options to switch the workbook-wide table_options off for it"
        )

    def test_a_workbook_wide_keyword_on_a_sheet_without_a_header_is_refused(self, tmp_path: Path) -> None:
        """The same switch for a sheet that writes no header row."""
        sheets: list[Any] = [(_frame(), "A", {"header": False}), (_frame(), "B")]
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx", table_style="Medium2", table_options={"total_row": True})
        assert str(caught.value) == (
            "sheet 'A': table_options sets up the Excel table of the frame, and header=False writes no table. "
            "Set header=True, or leave out table_options, or pass 'table_options': {} in this sheet's options "
            "to switch the workbook-wide table_options off for it"
        )

    def test_a_sheets_own_table_options_without_table_style_get_no_switch(self, tmp_path: Path) -> None:
        """A sheet's own table_options can simply be left out: the message says only that."""
        sheets: list[Any] = [(_frame(), "A", {"table_options": {"total_row": True}})]
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx")
        assert str(caught.value) == (
            "sheet 'A': table_options sets up the Excel table of the frame, and table_style is not set, so no "
            "table is written. Set table_style, or leave out table_options"
        )

    def test_none_per_sheet_inherits_the_keyword(self, tmp_path: Path) -> None:
        """None per sheet inherits the keyword."""
        path = tmp_path / "t.xlsx"
        sheets: list[Any] = [(_frame(), "A", {"table_options": None})]
        xlsxturbo.dfs_to_xlsx(sheets, path, table_style="Medium2", table_options={"banded_columns": True})
        assert 'showColumnStripes="1"' in _part(path, "xl/tables/table1.xml")

    def test_a_per_sheet_dict_type_checks(self, tmp_path: Path) -> None:
        """A list of totals in a TypedDict passes the type checker without an ignore comment."""
        options: SheetOptions = {
            "table_style": "Medium2",
            "table_options": {
                "total_row": True,
                "columns": {"q1": {"total_function": "sum"}, "Name": {"total_label": "T"}},
            },
        }
        path = tmp_path / "t.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A", options)], path)
        assert 'totalsRowLabel="T"' in _part(path, TABLE)

    def test_export_options_lowers_it(self, tmp_path: Path) -> None:
        """Export options lowers it."""
        bundle = ExportOptions(table_style="Medium2", table_options={"total_row": True})
        assert bundle.as_kwargs()["table_options"] == {"total_row": True}
        assert bundle.as_sheet_options().get("table_options") == {"total_row": True}
        path = tmp_path / "t.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, **bundle.as_kwargs())
        assert 'totalsRowCount="1"' in _part(path, TABLE)
        sheet_path = tmp_path / "s.xlsx"
        xlsxturbo.dfs_to_xlsx([(_frame(), "A", bundle.as_sheet_options())], sheet_path)
        assert 'totalsRowCount="1"' in _part(sheet_path, TABLE)


class TestOtherTableOptionsUnchanged:
    """table_options adds to table_style and table_name; neither changes meaning."""

    def test_table_name_and_style_still_apply(self, tmp_path: Path) -> None:
        """Table name and style still apply."""
        table = _part(_write(tmp_path, table_name="Sales", table_options={"total_row": True}), TABLE)
        assert 'name="Sales" displayName="Sales"' in table
        assert 'name="TableStyleMedium2"' in table

    def test_sheet_autofilter_with_a_table_is_still_refused(self, tmp_path: Path) -> None:
        """Sheet autofilter with a table is still refused."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="autofilter=True cannot be combined with table_style"):
            _write(tmp_path, autofilter=True, table_options={"autofilter": False})


def _style(cell: str) -> str | None:
    """The ``s`` attribute of a ``<c>`` element: its cell format, or None for none."""
    match = re.match(r'<c r="[A-Z]+\d+"(?: [^>]*?)?(?: s="(\d+)")', cell)
    return match.group(1) if match else None


def _rows_above(path: str | Path, last_row: int) -> list[str]:
    """Every ``<c>`` element of the first sheet above a row: the header and data cells."""
    return [
        m.group(0)
        for m in re.finditer(r'<c r="[A-Z]+(\d+)"[^>]*?(?:/>|>.*?</c>)', _part(path, SHEET))
        if int(m.group(1)) < last_row
    ]


# The functions whose result is in the column's unit, and so takes the column's format.
FORMATTED_FUNCTIONS = {"sum", "average", "max", "min"}


def _dated() -> pd.DataFrame:
    """A datetime column, a currency column and a plain integer column; the total row is row 5."""
    return pd.DataFrame(
        {
            "d": pd.to_datetime(["2024-01-01", "2024-02-01", "2024-03-01"]),
            "cost": [1.5, 2.25, 3.0],
            "n": [1, 2, 3],
        }
    )


CURRENCY: dict[str, Any] = {"cost": {"num_format": "#,##0.00 [$EUR]"}}


class TestTotalCellFormat:
    """A total in the unit of its column shows in the column's format, or a total of dates is a serial."""

    @pytest.mark.parametrize("function", sorted(FUNCTIONS))
    def test_pandas_datetime_and_currency_columns(self, function: str, tmp_path: Path) -> None:
        """Sum, average, max and min take the data cells' format; a count, std_dev and var do not."""
        path = tmp_path / "t.xlsx"
        totals: dict[str, Any] = {c: {"total_function": function} for c in ("d", "cost", "n")}
        options: TableOptions = {"total_row": True, "columns": totals}
        xlsxturbo.df_to_xlsx(_dated(), path, table_style="Medium2", table_options=options, column_formats=CURRENCY)
        date_style, money_style = _style(_cell(path, "A2")), _style(_cell(path, "B2"))
        assert date_style is not None
        assert money_style is not None
        assert date_style != money_style
        expected = (date_style, money_style) if function in FORMATTED_FUNCTIONS else (None, None)
        assert (_style(_cell(path, "A5")), _style(_cell(path, "B5"))) == expected
        # An integer column without column_formats has no format to give.
        assert _style(_cell(path, "C5")) is None
        assert "SUBTOTAL" in _cell(path, "A5")

    @pytest.mark.parametrize("function", sorted(FUNCTIONS))
    def test_polars_datetime_and_date_columns(self, function: str, tmp_path: Path) -> None:
        """A polars datetime keeps the datetime format and a date the date format."""
        pl = pytest.importorskip("polars")
        from datetime import date, datetime

        df = pl.DataFrame(
            {"at": [datetime(2024, 1, 1, 8), datetime(2024, 2, 1, 9)], "day": [date(2024, 1, 1), date(2024, 2, 1)]}
        )
        path = tmp_path / "t.xlsx"
        options: TableOptions = {
            "total_row": True,
            "columns": {"at": {"total_function": function}, "day": {"total_function": function}},
        }
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        at_style, day_style = _style(_cell(path, "A2")), _style(_cell(path, "B2"))
        assert at_style is not None
        assert day_style is not None
        assert at_style != day_style
        expected = (at_style, day_style) if function in FORMATTED_FUNCTIONS else (None, None)
        assert (_style(_cell(path, "A4")), _style(_cell(path, "B4"))) == expected

    def test_the_formats_are_the_date_and_currency_formats(self, tmp_path: Path) -> None:
        """The total cells point at the library's datetime format and the caller's currency format."""
        path = tmp_path / "t.xlsx"
        options: TableOptions = {
            "total_row": True,
            "columns": {"d": {"total_function": "max"}, "cost": {"total_function": "sum"}},
        }
        xlsxturbo.df_to_xlsx(_dated(), path, table_style="Medium2", table_options=options, column_formats=CURRENCY)
        styles = _part(path, "xl/styles.xml")
        num_formats = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/>', styles))
        xfs = re.findall(r"<xf numFmtId=\"(\d+)\"", styles.split("<cellXfs", 1)[1])
        date_xf, money_xf = _style(_cell(path, "A5")), _style(_cell(path, "B5"))
        assert date_xf is not None
        assert money_xf is not None
        assert num_formats[xfs[int(date_xf)]] == "yyyy-mm-dd hh:mm:ss"
        assert num_formats[xfs[int(money_xf)]] == "#,##0.00 [$EUR]"

    def test_control_the_data_cells_and_the_table_part_are_unchanged(self, tmp_path: Path) -> None:
        """Only the total cells gain a format: the header, the data, the styles and the table part stay."""
        totals: dict[str, Any] = {c: {"total_function": "sum"} for c in ("d", "cost", "n")}
        formatted = tmp_path / "f.xlsx"
        xlsxturbo.df_to_xlsx(
            _dated(),
            formatted,
            table_style="Medium2",
            table_options={"total_row": True, "columns": totals},
            column_formats=CURRENCY,
        )
        counted = tmp_path / "c.xlsx"
        counts: dict[str, Any] = {c: {"total_function": "count"} for c in ("d", "cost", "n")}
        xlsxturbo.df_to_xlsx(
            _dated(),
            counted,
            table_style="Medium2",
            table_options={"total_row": True, "columns": counts},
            column_formats=CURRENCY,
        )
        plain = tmp_path / "p.xlsx"
        xlsxturbo.df_to_xlsx(_dated(), plain, table_style="Medium2", column_formats=CURRENCY)
        assert _rows_above(formatted, 5) == _rows_above(plain, 5) == _rows_above(counted, 5)
        assert _part(formatted, "xl/styles.xml") == _part(plain, "xl/styles.xml")
        assert _part(formatted, TABLE).replace("sum", "count") == _part(counted, TABLE)

    def test_a_label_and_a_formula_stay_unformatted(self, tmp_path: Path) -> None:
        """Neither a label nor the caller's own formula says what unit it is in."""
        path = tmp_path / "t.xlsx"
        options: TableOptions = {
            "total_row": True,
            "columns": {"d": {"total_label": "Total"}, "cost": {"total_function": "=SUM([cost])"}},
        }
        xlsxturbo.df_to_xlsx(_dated(), path, table_style="Medium2", table_options=options, column_formats=CURRENCY)
        assert _style(_cell(path, "A5")) is None
        assert _style(_cell(path, "B5")) is None

    def test_a_column_of_dates_and_numbers_stays_unformatted(self, tmp_path: Path) -> None:
        """A column whose values carry two formats has no one format for its total."""
        from datetime import datetime

        df = pd.DataFrame({"mixed": [datetime(2024, 1, 1), 5]}, dtype=object)
        path = tmp_path / "t.xlsx"
        options: TableOptions = {"total_row": True, "columns": {"mixed": {"total_function": "max"}}}
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        assert _style(_cell(path, "A2")) is not None
        assert _style(_cell(path, "A3")) is None
        assert _style(_cell(path, "A4")) is None

    def test_empty_cells_do_not_decide_the_format(self, tmp_path: Path) -> None:
        """A missing date is an empty cell; the dates around it still decide."""
        df = pd.DataFrame({"d": [pd.Timestamp("2024-01-01"), pd.NaT, pd.Timestamp("2024-03-01")]})
        path = tmp_path / "t.xlsx"
        options: TableOptions = {"total_row": True, "columns": {"d": {"total_function": "min"}}}
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        assert _style(_cell(path, "A5")) == _style(_cell(path, "A2")) is not None

    @pytest.mark.parametrize(
        "value",
        [float("nan"), float("inf"), np.float32("-inf"), 2**53 + 1, np.int64(-(2**53 + 1)), np.uint64(2**63)],
    )
    def test_numbers_written_as_text_or_blank_do_not_decide_the_format(self, value: Any, tmp_path: Path) -> None:
        """SUBTOTAL ignores the text or blank, leaving a datetime as the only unit."""
        df = pd.DataFrame({"d": [pd.Timestamp("2024-01-01"), value]}, dtype=object)
        path = tmp_path / "t.xlsx"
        options: TableOptions = {"total_row": True, "columns": {"d": {"total_function": "max"}}}
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        assert _style(_cell(path, "A4")) == _style(_cell(path, "A2")) is not None


class TestQuotedSheetNameInAFormula:
    """An '@' inside a quoted sheet name is part of the name, and the formula is written unchanged."""

    @pytest.mark.parametrize(
        ("sheet", "formula"),
        [("my@sheet", "='my@sheet'!A1"), ("it's@x", "='it''s@x'!A1+'it''s@x'!A2")],
    )
    def test_an_at_sign_in_a_quoted_sheet_name_is_taken(self, sheet: str, formula: str, tmp_path: Path) -> None:
        """The cell and the table part carry the formula as given, without the '='."""
        path = tmp_path / "t.xlsx"
        options: TableOptions = {"total_row": True, "columns": {"q1": {"total_function": formula}}}
        sheets: list[Any] = [
            (_frame(), "Data", {"table_style": "Medium2", "table_options": options}),
            (pd.DataFrame({"v": [1]}), sheet),
        ]
        xlsxturbo.dfs_to_xlsx(sheets, path)
        written = formula[1:].replace("&", "&amp;")
        assert _cell(path, "B5") == f'<c r="B5"><f>{written}</f><v>0</v></c>'
        assert f"<totalsRowFormula>{written}</totalsRowFormula>" in _part(path, TABLE)

    def test_control_an_at_sign_escaped_in_a_column_name_is_taken(self, tmp_path: Path) -> None:
        """The column-name case keeps its rule: "'@" inside the brackets."""
        path = tmp_path / "t.xlsx"
        df = pd.DataFrame({"a@b": [1, 2]})
        options: TableOptions = {"total_row": True, "columns": {"a@b": {"total_function": "=SUBTOTAL(109,[a'@b])"}}}
        xlsxturbo.df_to_xlsx(df, path, table_style="Medium2", table_options=options)
        assert "<f>SUBTOTAL(109,[a'@b])</f>" in _cell(path, "A4")

    def test_an_at_sign_in_a_string_is_taken(self, tmp_path: Path) -> None:
        """A string literal is text, '@' included."""
        options: TableOptions = {"total_row": True, "columns": {"Name": {"total_function": '="a@b"'}}}
        assert '<f>"a@b"</f>' in _cell(_write(tmp_path, table_options=options), "A5")


class TestLimitsAndEmptyFrames:
    """The length limit counts as Excel counts, and a frame without rows still validates."""

    def test_127_emoji_fit(self, tmp_path: Path) -> None:
        """127 emoji are 254 UTF-16 units, inside the 255 a table takes."""
        path = _write(tmp_path, table_options={"alt_text": "\U0001f600" * 127})
        assert "altTextSummary=" in _part(path, TABLE)

    def test_an_empty_frame_still_validates_the_option(self, tmp_path: Path) -> None:
        """No data rows write no table, but a key matching no column is still refused."""
        empty = pd.DataFrame({"a": pd.Series([], dtype=int)})
        options: TableOptions = {"total_row": True, "columns": {"zz": {"total_function": "sum"}}}
        with pytest.raises(xlsxturbo.ConfigurationError) as caught:
            xlsxturbo.df_to_xlsx(empty, tmp_path / "t.xlsx", table_style="Medium2", table_options=options)
        assert str(caught.value) == "table_options['columns']['zz']: pattern matched no column of the table"


class TestTheReturnValue:
    """(rows, columns): the header and data rows, the frame's and the formula columns; no total row."""

    def test_header_data_and_formula_columns_are_counted(self, tmp_path: Path) -> None:
        """Startrow is not counted, a formula column is, the total row is not."""
        path = tmp_path / "t.xlsx"
        options: TableOptions = {"total_row": True, "columns": {"q1": {"total_function": "sum"}}}
        written = xlsxturbo.df_to_xlsx(
            _frame(),
            path,
            table_style="Medium2",
            table_options=options,
            startrow=2,
            formula_columns={"Both": "=B{row}+C{row}"},
        )
        assert written == (4, 4)
        assert 'ref="A3:C7" totalsRowCount="1"' in _part(path, TABLE)

    def test_without_a_header_only_the_data_rows(self, tmp_path: Path) -> None:
        """header=False counts the data rows alone."""
        assert xlsxturbo.df_to_xlsx(_frame(), tmp_path / "t.xlsx", header=False) == (3, 3)

    def test_dfs_to_xlsx_gives_one_tuple_per_entry(self, tmp_path: Path) -> None:
        """Two entries on one sheet give two tuples, each without its total row."""
        sheets: list[Any] = [
            (_frame(), "S", {"table_options": {"total_row": True}}),
            (_frame(), "S", {"startrow": 6}),
        ]
        assert xlsxturbo.dfs_to_xlsx(sheets, tmp_path / "t.xlsx", table_style="Medium2") == [(4, 3), (4, 3)]
