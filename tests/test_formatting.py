"""Tests for formatting features: column widths, tables, headers, borders, alignment, rich text."""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook


def _stored_width(ws: Any, letter: str) -> float:
    """Resolve grouped dimensions without creating openpyxl's default width."""
    index = ord(letter) - ord("A") + 1
    for dimension in ws.column_dimensions.values():
        if dimension.min <= index <= dimension.max:
            return dimension.width
    pytest.fail(f"No stored width for column {letter}")


class TestColumnWidthCap:
    """Tests for column_widths={'_all': value} feature."""

    def test_all_columns_capped(self, tmp_xlsx: str) -> None:
        """Set width for all columns via the '_all' key."""
        df = pd.DataFrame({"A": ["x" * 100], "B": ["y" * 100], "C": ["z" * 100]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={"_all": 20})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        for col in ["A", "B", "C"]:
            assert 20 <= _stored_width(ws, col) < 21
        wb.close()

    def test_specific_overrides_all(self, tmp_xlsx: str) -> None:
        """Override '_all' with a specific column width."""
        df = pd.DataFrame({"A": ["x"], "B": ["y"], "C": ["z"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={0: 30, "_all": 10})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws.column_dimensions["A"].width > 25
        assert 10 <= _stored_width(ws, "B") < 11
        wb.close()

    def test_all_with_autofit(self, tmp_xlsx: str) -> None:
        """Use '_all' as a cap when combined with autofit."""
        df = pd.DataFrame({"Short": ["x"], "VeryLongColumnName": ["y" * 100]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, autofit=True, column_widths={"_all": 25})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Long column should be capped at ~25
        assert 25 <= _stored_width(ws, "B") < 26
        wb.close()

    def test_dfs_to_xlsx_per_sheet_all(self, tmp_xlsx: str) -> None:
        """Apply per-sheet '_all' override in dfs_to_xlsx."""
        df1 = pd.DataFrame({"A": ["x" * 50]})
        df2 = pd.DataFrame({"B": ["y" * 50]})
        xlsxturbo.dfs_to_xlsx(
            [
                (df1, "Sheet1", {"column_widths": {"_all": 20}}),
                (df2, "Sheet2", {"column_widths": {"_all": 40}}),
            ],
            tmp_xlsx,
        )
        wb = load_workbook(tmp_xlsx)
        # Sheet1 should have narrower column than Sheet2
        w1 = wb["Sheet1"].column_dimensions["A"].width or 0
        w2 = wb["Sheet2"].column_dimensions["A"].width or 0
        assert 20 <= w1 < 21
        assert 40 <= w2 < 41
        wb.close()

    def test_autofit_with_all_cap(self, tmp_xlsx: str) -> None:
        """Cap autofit widths with _all instead of overriding."""
        df = pd.DataFrame({
            "Short": ["ab", "cd"],
            "VeryLong": ["A" * 100, "B" * 80],
            "Medium": ["hello world", "test data"],
        })
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, autofit=True, column_widths={"_all": 25})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        w_short = _stored_width(ws, "A")
        w_long = _stored_width(ws, "B")
        w_med = _stored_width(ws, "C")
        # Short column should be narrow (content-fitted, not inflated to 25)
        assert w_short < 15, f"Short col width {w_short} should be < 15"
        # VeryLong column should be capped at ~25
        assert 25 <= w_long < 26, f"VeryLong col width {w_long} should be <= 26"
        # Medium column should be content-fitted (< 25)
        assert w_med < 20, f"Medium col width {w_med} should be < 20"
        wb.close()

    def test_autofit_with_all_cap_polars(self, tmp_xlsx: str) -> None:
        """Apply autofit + _all cap with polars DataFrames."""
        df = pl.DataFrame({"Short": ["x"], "Long": ["A" * 80]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, autofit=True, column_widths={"_all": 20})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        w_short = _stored_width(ws, "A")
        w_long = _stored_width(ws, "B")
        assert w_short < 15, f"Short col width {w_short} should be < 15"
        assert 20 <= w_long < 21, f"Long col width {w_long} should be <= 21"
        wb.close()

    @pytest.mark.parametrize("frame_type", [pd.DataFrame, pl.DataFrame])
    @pytest.mark.parametrize(
        ("options", "low", "high"),
        [
            # 24 characters + 1, then the padding the writer stores with a width.
            ({"autofit": True, "column_widths": {"_all": 50}}, 25, 26),
            ({"autofit": True, "column_widths": {"_all": 12}}, 12, 13),
            ({"autofit": True, "column_widths": {"_all": 50, 2: 30}}, 30, 31),
            ({"column_widths": {"_all": 50}}, 50, 51),
            # The filter spans the formula columns, a table stops before them.
            ({"autofit": True, "autofilter": True, "column_widths": {"_all": 50}}, 27, 28.5),
            ({"autofit": True, "table_style": "Medium2", "column_widths": {"_all": 50}}, 25, 26),
            ({"autofit": True, "header": False, "column_widths": {"_all": 50}}, 8.43, 9.5),
        ],
    )
    def test_all_covers_formula_columns(
        self, tmp_xlsx: str, frame_type: Any, options: dict[str, Any], low: float, high: float
    ) -> None:
        """Size a formula column by '_all' like the columns of the frame (#93)."""
        df = frame_type({"Item": ["Chair", "Desk"], "Net": [100, 250]})
        formulas = {"Total including shipping": "=B{row}+20"}
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, formula_columns=formulas, **options)
        wb = load_workbook(tmp_xlsx)
        assert low <= _stored_width(active_ws(wb), "C") < high
        wb.close()

    @pytest.mark.parametrize(("autofit", "low", "high"), [(True, 25, 26), (False, 50, 51)])
    def test_all_covers_formula_columns_of_every_frame(
        self, tmp_xlsx: str, autofit: bool, low: float, high: float
    ) -> None:
        """The widest header counts when two frames on one sheet add formula columns."""
        df = pd.DataFrame({"Item": ["Chair"], "Net": [100]})
        xlsxturbo.dfs_to_xlsx(
            [
                (df, "S", {"formula_columns": {"Sum": "=B{row}"}}),
                (df, "S", {"startrow": 5, "formula_columns": {"Total including shipping": "=B{row}"}}),
            ],
            tmp_xlsx,
            autofit=autofit,
            column_widths={"_all": 50},
        )
        wb = load_workbook(tmp_xlsx)
        assert low <= _stored_width(wb["S"], "C") < high
        wb.close()

    def test_empty_column_widths_does_not_suppress_autofit_per_sheet(self, tmp_xlsx: str) -> None:
        """A per-sheet column_widths={} combined with autofit=True no longer suppresses autofit.

        `column_widths` (even present-but-empty) used to select the plain
        `apply_column_widths` branch instead of calling `worksheet.autofit()`,
        silently turning autofit off for that sheet. With no explicit widths
        to apply, an empty dict is now equivalent to omitting `column_widths`
        entirely: the sheet is still autofitted.
        """
        df = pd.DataFrame({"VeryLongColumnName": ["y" * 100]})
        xlsxturbo.dfs_to_xlsx(
            [(df, "S1", {"column_widths": {}})],
            tmp_xlsx,
            autofit=True,
        )
        wb = load_workbook(tmp_xlsx)
        width = wb["S1"].column_dimensions["A"].width
        assert width is not None
        assert width > 15, f"Autofitted column A width {width} should exceed the Excel default"
        wb.close()

    def test_autofit_with_explicit_width_for_one_column(self, tmp_xlsx: str) -> None:
        """autofit=True with a column_widths override for one column still autofits the rest.

        Regression test: `column_widths={0: 25}` with no '_all' key used to
        drop autofit for every other column entirely (W1). Column A keeps the
        explicit width; column B is autofitted to its (longer) content.
        """
        df = pd.DataFrame({
            "A": ["x"],
            "B": ["y" * 60],
        })
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, autofit=True, column_widths={0: 25})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        w_a = ws.column_dimensions["A"].width
        w_b = ws.column_dimensions["B"].width
        assert w_a is not None
        assert abs(w_a - 25) < 1, f"Explicit column A width {w_a} should be ~25"
        assert w_b is not None
        assert w_b > w_a, f"Autofitted column B width {w_b} should exceed column A's explicit width"
        wb.close()

    def test_explicit_width_smaller_than_autofit_wins(self, tmp_xlsx: str) -> None:
        """An explicit width narrower than the autofit width is kept, not enlarged.

        Pins the apply order in `finish_sheet` (convert.rs):
        `worksheet.autofit()` runs first and the explicit `column_widths` are
        applied on top. rust_xlsxwriter lets an autofit width override a user
        width when the autofit width is greater, so applying autofit *after*
        the explicit widths would silently widen this column to ~60 and only
        this ordering (explicit-last) keeps it at 10. The sibling test above
        passes under either order; this one fails if the calls are swapped.
        """
        df = pd.DataFrame({
            "A": ["y" * 60],
            "B": ["x"],
        })
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, autofit=True, column_widths={0: 10})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        w_a = ws.column_dimensions["A"].width
        assert w_a is not None
        assert abs(w_a - 10) < 1, f"Explicit column A width {w_a} should stay ~10 despite wide content"
        wb.close()

    def test_column_widths_negative_key_raises(self, tmp_xlsx: str) -> None:
        """A negative column_widths key raises with a clear message."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(ValueError, match="must be a non-negative column index"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={-1: 20.0})

    def test_column_widths_key_exceeds_max_column_raises(self, tmp_xlsx: str) -> None:
        """A column_widths key beyond Excel's maximum column index (16383) raises."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(ValueError, match="exceeds Excel's maximum column index"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={16384: 20.0})

    def test_column_widths_non_integer_key_raises(self, tmp_xlsx: str) -> None:
        """A non-integer, non-'_all' column_widths key raises TypeError."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(TypeError, match="must be an integer column index or the string '_all'"):
            # Intentionally invalid: a float key is neither an int index nor '_all'.
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={1.5: 20.0})  # type: ignore[dict-item]

    def test_column_widths_key_beyond_data_range_is_applied(self, tmp_xlsx: str) -> None:
        """A column_widths key beyond the DataFrame's column count is now applied, not ignored."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={5: 30.0})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Column index 5 (0-based) is column F, beyond the 2-column data range.
        assert ws.column_dimensions["F"].width is not None
        assert ws.column_dimensions["F"].width > 25
        wb.close()

    def test_column_widths_string_key_exceeds_max_column_raises(self, tmp_xlsx: str) -> None:
        """A string column_widths key must pass the same max-column-index validation as an int key."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(ValueError, match="exceeds Excel's maximum column index"):
            # Intentionally invalid: "20000" is beyond Excel's max column index (16383).
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={"20000": 5.0})  # type: ignore[dict-item]

    def test_column_widths_non_numeric_string_key_raises(self, tmp_xlsx: str) -> None:
        """A non-numeric, non-'_all' string column_widths key raises, not silently ignored."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(TypeError, match="must be an integer column index or the string '_all'"):
            # Intentionally invalid: "banana" is neither a numeric string nor '_all'.
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={"banana": 5.0})  # type: ignore[dict-item]

    def test_column_widths_negative_string_key_raises(self, tmp_xlsx: str) -> None:
        """A negative string column_widths key must pass the same validation as an int key."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(ValueError, match="must be a non-negative column index"):
            # Intentionally invalid: "-5" is a negative column index.
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={"-5": 5.0})  # type: ignore[dict-item]

    def test_column_widths_valid_string_key_beyond_data_range_is_applied(self, tmp_xlsx: str) -> None:
        """A valid numeric-string column_widths key beyond the DataFrame's column count is applied."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={"5": 30.0})  # type: ignore[dict-item]
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Column index 5 (0-based) is column F, beyond the 2-column data range.
        assert ws.column_dimensions["F"].width is not None
        assert ws.column_dimensions["F"].width > 25
        wb.close()


class TestTableName:
    """Tests for table_name parameter."""

    def test_explicit_table_name(self, tmp_xlsx: str) -> None:
        """Apply an explicit table name."""
        df = pd.DataFrame({"A": [1, 2, 3]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_style="Medium2", table_name="MyTable")
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        tables = list(ws.tables.keys())
        assert "MyTable" in tables
        wb.close()

    def test_table_name_sanitization(self, tmp_xlsx: str) -> None:
        """Sanitize invalid characters in table names."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, table_style="Medium2", table_name="My Table-2024!"
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        tables = list(ws.tables.keys())
        assert len(tables) == 1
        assert "_" in tables[0]  # Some characters replaced with underscore
        wb.close()

    def test_table_name_starts_with_digit(self, tmp_xlsx: str) -> None:
        """Prefix table names starting with a digit with an underscore."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_style="Medium2", table_name="123Data")
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        tables = list(ws.tables.keys())
        assert tables[0].startswith("_")
        wb.close()

    def test_per_sheet_table_names(self, tmp_xlsx: str) -> None:
        """Apply different table names per sheet."""
        df1 = pd.DataFrame({"A": [1]})
        df2 = pd.DataFrame({"B": [2]})
        xlsxturbo.dfs_to_xlsx(
            [
                (df1, "Sheet1", {"table_style": "Medium2", "table_name": "Table1"}),
                (df2, "Sheet2", {"table_style": "Medium2", "table_name": "Table2"}),
            ],
            tmp_xlsx,
        )
        wb = load_workbook(tmp_xlsx)
        assert "Table1" in wb["Sheet1"].tables
        assert "Table2" in wb["Sheet2"].tables
        wb.close()

    def test_no_table_name_without_table_style(self, tmp_xlsx: str) -> None:
        """Ignore table_name when table_style is None."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_name="Ignored")
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert len(ws.tables) == 0
        wb.close()

    def test_duplicate_global_table_name_raises_before_save(self, tmp_xlsx: str) -> None:
        """Reject a global table name reused by multiple table-bearing sheets."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match=r"Duplicate table name.*Sheet1.*Sheet2"):
            xlsxturbo.dfs_to_xlsx(
                [(df, "Sheet1"), (df, "Sheet2")],
                tmp_xlsx,
                table_style="Medium2",
                table_name="Shared Table",
            )

    def test_duplicate_table_names_differing_only_by_non_ascii_case(self, tmp_xlsx: str) -> None:
        """Fold table names with full Unicode case rules, not ASCII-only ones.

        Sanitization keeps every alphanumeric codepoint, so both spellings reach
        the workbook intact and Excel rejects the pair. An ASCII-only fold lets
        them past the pre-check, and the conflict then arrives from the save as a
        ``FileError`` that names neither sheet -- so the class and the two sheet
        names are what this asserts.
        """
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=r"Duplicate table name.*Sheet1.*Sheet2"):
            xlsxturbo.dfs_to_xlsx(
                [
                    (df, "Sheet1", {"table_name": "TÄBLE"}),
                    (df, "Sheet2", {"table_name": "täble"}),
                ],
                tmp_xlsx,
                table_style="Medium2",
            )


class TestTableNameCollidesWithDefinedName:
    """A table name and a defined name may not be the same string.

    Excel requires the two kinds to be unique against each other, not only
    within their own kind, and repairs a workbook carrying a table ``Sales``
    beside a defined name ``Sales`` in any scope (measured, Excel 16.112 —
    rust_xlsxwriter#189). rust_xlsxwriter 0.99.0 enforces it, but from inside
    ``Workbook::save``, where this library classifies a failure as a
    ``FileError``: the caller would be told their *file* was the problem. The
    pre-flight raises before anything is written, which is what the empty output
    file asserts.
    """

    @pytest.mark.parametrize("defined", ["Sales", "sales", "Sheet1!Sales"])
    def test_collision_raises_before_anything_is_written(
        self, defined: str, tmp_xlsx: str
    ) -> None:
        """Case-folded, and a sheet-scoped name collides as much as a global one."""
        df = pd.DataFrame({"A": [1, 2]})
        with pytest.raises(
            xlsxturbo.WorkbookValidationError, match=r"collides with the table name"
        ) as excinfo:
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                table_style="Medium2",
                table_name="Sales",
                defined_names={defined: "=Sheet1!$A$1"},
            )
        message = str(excinfo.value)
        assert f"defined_names['{defined}']" in message
        assert "'Sales'" in message
        assert "Sheet1" in message
        assert Path(tmp_xlsx).stat().st_size == 0

    def test_the_sanitized_name_is_what_collides(self, tmp_xlsx: str) -> None:
        """``"My Sales"`` reaches the workbook as ``My_Sales``, so that is the collision.

        Comparing the name as given would miss this one, and comparing it after
        sanitization is also what makes the check agree with the writer.
        """
        df = pd.DataFrame({"A": [1, 2]})
        with pytest.raises(
            xlsxturbo.WorkbookValidationError, match=r"My_Sales"
        ):
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                table_style="Medium2",
                table_name="My Sales",
                defined_names={"My_Sales": "=Sheet1!$A$1"},
            )

    def test_collision_raises_in_multi_sheet_mode(self, tmp_xlsx: str) -> None:
        """The message names the sheet that carries the table."""
        df = pd.DataFrame({"A": [1, 2]})
        with pytest.raises(
            xlsxturbo.WorkbookValidationError, match=r"on sheet 'Second'"
        ):
            xlsxturbo.dfs_to_xlsx(
                [(df, "First"), (df, "Second", {"table_name": "Totals"})],
                tmp_xlsx,
                table_style="Medium2",
                defined_names={"Totals": "=First!$A$1"},
            )

    def test_a_different_defined_name_still_works(self, tmp_xlsx: str) -> None:
        """The control: without it the check is satisfied by refusing every workbook."""
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            table_style="Medium2",
            table_name="Sales",
            defined_names={"Revenue": "=Sheet1!$A$1"},
        )
        wb = load_workbook(tmp_xlsx)
        assert "Sales" in active_ws(wb).tables
        assert "Revenue" in {dn.name for dn in wb.defined_names.values()}
        wb.close()

    @pytest.mark.parametrize(
        ("label", "kwargs"),
        [
            ("no table_style, so no table", {"table_name": "Sales"}),
            (
                "a style but no data rows",
                {"table_style": "Medium2", "table_name": "Sales"},
            ),
        ],
    )
    def test_a_sheet_that_creates_no_table_claims_no_name(
        self, label: str, kwargs: dict[str, Any], tmp_xlsx: str
    ) -> None:
        """The gate controls: a name only collides once a table actually carries it.

        ``table_name`` without ``table_style`` is ignored, and an empty frame
        creates no table however it is configured — so ``Sales`` is free in both
        cases, and refusing them would reject workbooks that save cleanly.
        """
        df = pd.DataFrame({"A": [1, 2]})
        if "no data rows" in label:
            df = df.iloc[:0]
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, defined_names={"Sales": "=Sheet1!$A$1"}, **kwargs
        )
        wb = load_workbook(tmp_xlsx)
        assert len(active_ws(wb).tables) == 0
        assert "Sales" in {dn.name for dn in wb.defined_names.values()}
        wb.close()


class TestAutoAssignedTableNames:
    """The pre-checks see the ``TableN`` names the writer assigns itself.

    ``claimed_table_name`` used to return ``None`` for a sheet that asked for a
    ``table_style`` and gave no ``table_name``, so both name pre-checks were
    blind to it -- while rust_xlsxwriter names every unnamed table ``Table{id}``
    from a workbook-wide counter during the save. The collision the pre-checks
    exist to catch therefore still arrived as
    ``FileError: Failed to save workbook to '...': Name 'Table1' has already
    been used in this workbook``, naming neither the sheet nor the option.

    The counter was measured rather than reasoned about, by writing workbooks
    and reading ``xl/tables/table*.xml`` back: three auto sheets give
    ``Table1, Table2, Table3``; naming the first sheet's table ``Zed`` gives
    ``Zed, Table2, Table3``, so an explicit name still *consumes* an id; and a
    sheet that creates no table consumes none.
    """

    def test_auto_name_colliding_with_a_defined_name_is_a_validation_error(
        self, tmp_xlsx: str
    ) -> None:
        """The single-sheet case: one table, so the writer would call it ``Table1``.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1, 2]})
        with pytest.raises(xlsxturbo.WorkbookValidationError) as excinfo:
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                table_style="Medium9",
                defined_names={"Table1": "=Sheet1!$A$1"},
            )
        message = str(excinfo.value)
        assert "defined_names['Table1']" in message
        assert "'Table1'" in message
        assert "Sheet1" in message
        assert "table_name" in message, (
            "a caller who never wrote 'Table1' needs to be told where it came from"
        )

    def test_an_explicit_name_still_consumes_an_id(self, tmp_xlsx: str) -> None:
        """Naming sheet A's table ``Table2`` makes sheet B's auto name ``Table2`` too.

        The counter runs over tables, not over *unnamed* tables, which is the
        half of the numbering that is easy to get wrong by reading.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1, 2]})
        with pytest.raises(xlsxturbo.WorkbookValidationError) as excinfo:
            xlsxturbo.dfs_to_xlsx(
                [(df, "A", {"table_name": "Table2"}), (df, "B")],
                tmp_xlsx,
                table_style="Medium9",
            )
        message = str(excinfo.value)
        assert "Duplicate table name 'Table2'" in message
        assert "'A'" in message
        assert "'B'" in message

    def test_the_counter_skips_a_sheet_that_creates_no_table(self, tmp_xlsx: str) -> None:
        """An empty sheet claims nothing, so the next real table is still ``Table1``.

        The direction that matters: if the counter advanced per *sheet* the
        second sheet would claim ``Table2`` and this workbook would be accepted,
        then fail in the save.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1, 2]})
        with pytest.raises(xlsxturbo.WorkbookValidationError, match=r"on sheet 'B'"):
            xlsxturbo.dfs_to_xlsx(
                [(pd.DataFrame({"A": []}), "A"), (df, "B")],
                tmp_xlsx,
                table_style="Medium9",
                defined_names={"Table1": "=B!$A$1"},
            )

    def test_auto_named_tables_do_not_collide_with_each_other(self, tmp_xlsx: str) -> None:
        """The control: three auto-named sheets are an ordinary workbook.

        Without it a pre-check that claimed one constant name for every sheet
        would pass every case above.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.dfs_to_xlsx(
            [(df, "A"), (df, "B"), (df, "C")], tmp_xlsx, table_style="Medium9"
        )
        wb = load_workbook(tmp_xlsx)
        assert "Table1" in wb["A"].tables
        assert "Table2" in wb["B"].tables
        assert "Table3" in wb["C"].tables
        wb.close()

    def test_an_unrelated_defined_name_still_works(self, tmp_xlsx: str) -> None:
        """The second control: claiming a name must not refuse every defined name.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, table_style="Medium9", defined_names={"Sales": "=Sheet1!$A$1"}
        )
        wb = load_workbook(tmp_xlsx)
        assert "Table1" in active_ws(wb).tables
        wb.close()


class TestZeroColumnFrameCreatesNoTable:
    """A frame with rows and no columns must not get a phantom table.

    ``pd.DataFrame(index=range(3))`` with a ``table_style`` produced a
    one-column table over ``A1:A4`` carrying the crate-generated header
    ``Column1`` -- a column the caller never asked for, in a sheet that
    otherwise holds nothing. The table gate checked the row count and not the
    column count.
    """

    def test_no_table_is_written(self, tmp_xlsx: str) -> None:
        """Read the archive, not openpyxl: the question is whether the part exists.

        Args:
            tmp_xlsx: Output path fixture.
        """
        rows, cols = xlsxturbo.df_to_xlsx(
            pd.DataFrame(index=range(3)), tmp_xlsx, table_style="Medium2"
        )
        assert (rows, cols) == (4, 0)
        with zipfile.ZipFile(tmp_xlsx) as archive:
            tables = [name for name in archive.namelist() if name.startswith("xl/tables/")]
        assert tables == [], f"a zero-column frame wrote {tables}"

    def test_an_ordinary_frame_still_gets_its_table(self, tmp_xlsx: str) -> None:
        """The control: the new gate must not suppress every table.

        Args:
            tmp_xlsx: Output path fixture.
        """
        xlsxturbo.df_to_xlsx(pd.DataFrame({"A": [1, 2]}), tmp_xlsx, table_style="Medium2")
        with zipfile.ZipFile(tmp_xlsx) as archive:
            tables = [name for name in archive.namelist() if name.startswith("xl/tables/")]
        assert tables == ["xl/tables/table1.xml"]


class TestTableNameCellReferenceCollision:
    """A table name Excel would read as a cell address gets an underscore.

    ``rust_xlsxwriter`` 0.98.2 stores the name verbatim, so before this these
    workbooks reached Excel with a name it refuses. Sanitizing rather than
    raising follows the contract ``table_name`` has always had: invalid
    characters and a leading digit are already fixed up silently.
    """

    @pytest.mark.parametrize(
        ("given", "expected"),
        [
            ("Q1", "_Q1"),
            ("A1", "_A1"),
            ("abc123", "_abc123"),
            ("XFD1048576", "_XFD1048576"),  # the last cell of the grid
            ("A01", "_A01"),  # zero-padded row: Excel repairs it like "Q1" (measured)
            ("R", "_R"),
            ("C", "_C"),
            ("R1C1", "_R1C1"),
            # Excel stops reading at the end of the index and ignores the rest,
            # so these are references with trailing text: each drew the recovery
            # prompt when written verbatim (measured, rust_xlsxwriter#189).
            ("R2D2", "_R2D2"),
            ("C3PO", "_C3PO"),
            ("R1_total", "_R1_total"),
            ("R1C16385", "_R1C16385"),
            # Excel's logical constants, which it reserves the same way.
            ("TRUE", "_TRUE"),
            ("true", "_true"),
            ("False", "_False"),
        ],
    )
    def test_reference_shaped_name_is_prefixed(
        self, given: str, expected: str, tmp_xlsx: str
    ) -> None:
        """The table is written, under the prefixed name."""
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_style="Medium2", table_name=given)
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert list(ws.tables.keys()) == [expected]
        wb.close()

    @pytest.mark.parametrize(
        ("given", "expected"),
        [
            pytest.param("\U00010400" * 127 + "x", "\U00010400" * 127 + "x", id="255-utf16-units"),
            pytest.param("\U00010400" * 128, "\U00010400" * 127, id="256-utf16-units"),
            pytest.param("A" + "0" * 253 + "1x", "_A" + "0" * 253, id="truncated-reference-at-cap"),
            pytest.param("A" + "0" * 252 + "1\U00010400", "_A" + "0" * 252 + "1", id="truncated-reference-below-cap"),
        ],
    )
    def test_truncation_yields_a_writable_name(self, given: str, expected: str, tmp_xlsx: str) -> None:
        """The final name fits Excel's UTF-16 limit and does not address a cell."""
        xlsxturbo.df_to_xlsx(pd.DataFrame({"n": [1]}), tmp_xlsx, table_style="Medium2", table_name=given)
        wb = load_workbook(tmp_xlsx)
        assert list(active_ws(wb).tables) == [expected]
        wb.close()

    @pytest.mark.parametrize(
        "name", ["Sales", "Q1_Sales", "Table1x", "RCx", "Rate1", "TRUEX"]
    )
    def test_ordinary_names_pass_through(self, name: str, tmp_xlsx: str) -> None:
        """A name that is not a reference passes through untouched.

        The control: without it the parametrization above is satisfied by a
        function that prefixes everything. ``RCx`` carries no index and
        ``TRUEX`` is not the constant; Excel opens both without a prompt.
        """
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_style="Medium2", table_name=name)
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert list(ws.tables.keys()) == [name]
        wb.close()

    @pytest.mark.parametrize("name", ["AAAA1", "A1048577", "A0"])
    def test_shapes_beyond_the_grid_stay_legal_names(
        self, name: str, tmp_xlsx: str
    ) -> None:
        """Letters-then-digits is not enough — the cell has to exist.

        The grid ends at XFD1048576, so ``AAAA1`` (four column letters) and
        ``A1048577`` (one row too far) address nothing and Excel accepts them as
        ordinary names. Prefixing them would refuse input Excel takes, which is
        why the check is bounded by the grid rather than by a regex.
        """
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_style="Medium2", table_name=name)
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert list(ws.tables.keys()) == [name]
        wb.close()


class TestBoolRejectedWhereANumberIsExpected:
    """Python ``bool`` subclasses ``int``, so ``True`` used to extract as 1.

    A width, index or size given as ``True`` was silently taken as one unit —
    a wrong number rather than a rejected option.
    """

    def test_bool_column_widths_key_raises(self, tmp_xlsx: str) -> None:
        """``{True: 20}`` used to size column B."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        # Built dynamically, so it cannot be a valid key type at check time.
        widths: Any = {True: 20}
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="got bool") as excinfo:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths=widths)
        assert isinstance(excinfo.value, TypeError)
        assert "column_widths" in str(excinfo.value)

    def test_integer_column_widths_key_still_works(self, tmp_xlsx: str) -> None:
        """The control: an ordinary integer key is untouched."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={1: 30})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws.column_dimensions["B"].width > 25
        wb.close()

    def test_bool_numeric_option_value_raises(self, tmp_xlsx: str) -> None:
        """A size given as ``True`` names its own key.

        ``font_size`` goes through the shared ``OptionMap`` numeric accessor, so
        this covers every option that reads a number through it (chart width,
        textbox height, sparkline weight, ...).
        """
        df = pd.DataFrame({"A": [1]})
        fmt: Any = {"font_size": True}
        with pytest.raises(xlsxturbo.ConfigurationError, match="got bool") as excinfo:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format=fmt)
        assert isinstance(excinfo.value, ValueError)
        assert "font_size" in str(excinfo.value)

    def test_real_number_option_value_still_works(self, tmp_xlsx: str) -> None:
        """The control: a genuine number is accepted."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"font_size": 14})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].font.size == 14
        wb.close()

    def test_genuine_bool_options_are_unaffected(self, tmp_xlsx: str) -> None:
        """The control that bounds the change: flags still take ``True``."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, header_format={"bold": True, "italic": True, "wrap_text": True}
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].font.bold is True
        wb.close()


class TestFontNameAndQuotePrefix:
    """Font family and quote markers survive every supported format scope."""

    @pytest.mark.parametrize("multi_sheet", [False, True])
    @pytest.mark.parametrize("quote_prefix", [False, True])
    def test_cell_format_scopes(self, tmp_xlsx: str, multi_sheet: bool, quote_prefix: bool) -> None:
        """Header, column and merged formats preserve text and their own font."""
        df = pd.DataFrame({"Code": ["000123"]})
        options: Any = {
            "header_format": {"font_name": "Arial", "quote_prefix": quote_prefix},
            "column_formats": {
                "Code": {"font_name": "Verdana", "quote_prefix": quote_prefix, "num_format": "@"}
            },
            "merged_ranges": [("C1:D1", "Example title", {"font_name": "Courier New", "quote_prefix": quote_prefix})],
        }
        if multi_sheet:
            xlsxturbo.dfs_to_xlsx([(df, "Example", options)], tmp_xlsx)
        else:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, **options)
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        for address, font_name in [("A1", "Arial"), ("A2", "Verdana"), ("C1", "Courier New")]:
            assert ws[address].font.name == font_name
            assert ws[address].quotePrefix is quote_prefix
        assert ws["A2"].value == "000123"
        assert ws["A2"].data_type == "s"
        assert ws["A2"].number_format == "@"
        wb.close()

    def test_rich_text_font_name(self, tmp_xlsx: str) -> None:
        """Font names belong to individual rich-text runs."""
        df = pd.DataFrame({"Code": ["example"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, rich_text={
            "C1": [("First", {"font_name": "Arial"}), ("Second", {"font_name": "Courier New"})]
        })
        with zipfile.ZipFile(tmp_xlsx) as archive:
            shared = archive.read("xl/sharedStrings.xml").decode("utf-8")
        assert '<rFont val="Arial"/>' in shared
        assert '<rFont val="Courier New"/>' in shared

    @pytest.mark.parametrize(("field", "value"), [
        ("font_name", "Arial"), ("quote_prefix", True), ("font_size", 22),
        ("align_horizontal", "center"), ("align_vertical", "top"), ("wrap_text", True),
    ])
    def test_conditional_format_rejects_base_cell_properties(self, tmp_xlsx: str, field: str, value: Any) -> None:
        """Differential formats must not silently drop the new cell properties."""
        df = pd.DataFrame({"Score": [1]})
        options: Any = {"Score": {
            "type": "cell", "criteria": "greater_than", "value": 0, "format": {field: value}
        }}
        with pytest.raises(xlsxturbo.ConfigurationError, match="not supported in conditional formats") as error:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats=options)
        assert field in str(error.value)
        assert "Score" in str(error.value)

    @pytest.mark.parametrize("field", [
        "font_name", "quote_prefix", "font_size", "align_horizontal", "align_vertical", "wrap_text",
    ])
    def test_conditional_format_treats_none_as_absent(self, tmp_xlsx: str, field: str) -> None:
        """An explicit None is "not set" here too, as it is for every other key."""
        df = pd.DataFrame({"Score": [1]})
        options: Any = {"Score": {
            "type": "cell", "criteria": "greater_than", "value": 0, "format": {"bold": True, field: None}
        }}
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats=options)
        with zipfile.ZipFile(tmp_xlsx) as archive:
            assert "<b/>" in archive.read("xl/styles.xml").decode("utf-8")

    @pytest.mark.parametrize(
        "size", [float("nan"), float("inf"), -5.0], ids=["nan", "inf", "negative"]
    )
    @pytest.mark.parametrize("option", ["header_format", "rich_text"])
    def test_font_size_must_be_finite_and_non_negative(
        self, tmp_xlsx: str, option: str, size: float
    ) -> None:
        """rust_xlsxwriter wrote these verbatim, as ``<sz val="NaN"/>`` and ``<sz val="-5"/>``."""
        df = pd.DataFrame({"Code": ["example"]})
        kwargs: Any = (
            {"header_format": {"font_size": size}}
            if option == "header_format"
            else {"rich_text": {"C1": [("run", {"font_size": size})]}}
        )
        with pytest.raises(xlsxturbo.ConfigurationError, match="'font_size' must") as error:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, **kwargs)
        assert option in str(error.value)

    def test_a_large_font_size_is_written_through(self, tmp_xlsx: str) -> None:
        """No upper bound, on the precedent row_heights set: nothing measured Excel objecting."""
        df = pd.DataFrame({"Code": ["example"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"font_size": 500})
        with zipfile.ZipFile(tmp_xlsx) as archive:
            assert '<sz val="500"/>' in archive.read("xl/styles.xml").decode("utf-8")

    @pytest.mark.parametrize(("field", "value"), [("font_name", 123), ("quote_prefix", "yes"), ("quote_prefix", 1)])
    def test_invalid_format_types(self, tmp_xlsx: str, field: str, value: Any) -> None:
        """Shared formats reject mistyped options with the owning context."""
        df = pd.DataFrame({"Code": ["example"]})
        options: Any = {field: value}
        with pytest.raises(xlsxturbo.ConfigurationError, match=field) as error:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format=options)
        assert "header_format" in str(error.value)
        assert "must be" in str(error.value)


class TestHeaderFormat:
    """Tests for header_format parameter."""

    def test_bold_header(self, tmp_xlsx: str) -> None:
        """Apply a bold header."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"bold": True})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].font.bold is True
        assert ws["B1"].font.bold is True
        wb.close()

    def test_header_background_color(self, tmp_xlsx: str) -> None:
        """Apply a background color to the header."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"bg_color": "#4F81BD"})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # openpyxl uses ARGB format
        assert ws["A1"].fill.fgColor.rgb == "FF4F81BD"
        wb.close()

    def test_header_format_hex_color_with_sign_raises(self, tmp_xlsx: str) -> None:
        """A hex color with a sign character (e.g. '#+12345') is rejected, not parsed as a number."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="Invalid hex color"):
            # Intentionally invalid: '+' is not a hex digit, but
            # u32::from_str_radix would otherwise accept it as a sign.
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"bg_color": "#+12345"})

    def test_header_font_color(self, tmp_xlsx: str) -> None:
        """Apply a font color to the header."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={"font_color": "white"})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].font.color.rgb == "FFFFFFFF"
        wb.close()

    def test_combined_header_format(self, tmp_xlsx: str) -> None:
        """Combine multiple header format options."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            header_format={"bold": True, "bg_color": "#4F81BD", "font_color": "white"},
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].font.bold is True
        assert ws["A1"].fill.fgColor.rgb == "FF4F81BD"
        assert ws["A1"].font.color.rgb == "FFFFFFFF"
        wb.close()

    def test_header_format_no_header(self, tmp_xlsx: str) -> None:
        """Ignore header_format when header=False."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header=False, header_format={"bold": True})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # First row should be data, not header
        assert ws["A1"].value == 1
        # ... and the header format must not land on that data row instead.
        assert ws["A1"].font.bold is not True
        wb.close()

    def test_per_sheet_header_format(self, tmp_xlsx: str) -> None:
        """Apply different header formats per sheet."""
        df1 = pd.DataFrame({"A": [1]})
        df2 = pd.DataFrame({"B": [2]})
        xlsxturbo.dfs_to_xlsx(
            [
                (df1, "Sheet1", {"header_format": {"bold": True}}),
                (df2, "Sheet2", {"header_format": {"bg_color": "#FF0000"}}),
            ],
            tmp_xlsx,
        )
        wb = load_workbook(tmp_xlsx)
        assert wb["Sheet1"]["A1"].font.bold is True
        assert wb["Sheet2"]["A1"].fill.fgColor.rgb == "FFFF0000"
        wb.close()


class TestHeaderFormatOnATable:
    """``header_format`` survives ``add_table`` rewriting the header row (issue #66)."""

    @pytest.mark.parametrize("style", ["None", "Medium9"])
    @pytest.mark.parametrize("startrow", [0, 2])
    def test_table_header_keeps_the_format(self, tmp_xlsx: str, style: str, startrow: int) -> None:
        """Every header cell of the table carries the format and its column name."""
        df = pd.DataFrame({"a long header name": [1], "b": [2]})
        xlsxturbo.dfs_to_xlsx(
            [
                (
                    df,
                    "S",
                    {
                        "table_style": style,
                        "startrow": startrow,
                        "header_format": {
                            "bold": True,
                            "wrap_text": True,
                            "bg_color": "#595959",
                            "font_color": "#FFFFFF",
                        },
                    },
                )
            ],
            tmp_xlsx,
        )
        wb = load_workbook(tmp_xlsx)
        ws = wb["S"]
        for col, name in enumerate(df.columns, start=1):
            cell = ws.cell(startrow + 1, col)
            assert cell.value == name
            assert cell.fill.fgColor.rgb == "FF595959"
            assert cell.font.bold is True
            assert cell.alignment.wrap_text is True
        table = next(iter(ws.tables.values()))
        assert [c.name for c in table.tableColumns] == list(df.columns)
        wb.close()

    def test_table_without_header_format_is_unchanged(self, tmp_xlsx: str) -> None:
        """No header format: header cells stay plain and keep their names."""
        df = pd.DataFrame({"x": [1], "y": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, table_style="Medium9")
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert [ws["A1"].value, ws["B1"].value] == ["x", "y"]
        assert ws["A1"].font.bold is not True
        wb.close()


class TestRichText:
    """Tests for rich text feature (v0.10.0)."""

    @pytest.mark.parametrize(
        ("key", "value"),
        [
            ("align_horizontal", "center"),
            ("align_vertical", "top"),
            ("wrap_text", True),
            ("quote_prefix", True),
            # A fill belongs to the cell; a segment's bg_color was accepted and
            # written nowhere until 1.6.0.
            ("bg_color", "#00FF00"),
            ("border", True),
            ("border_left", "thin"),
            ("border_color", "#FF0000"),
        ],
    )
    def test_rich_text_rejects_cell_level_keys(self, key: str, value: object, tmp_xlsx: str) -> None:
        """Cell-level format keys are rejected on an inline text run.

        A rich text segment is a run inside one cell, so Excel honours only
        font properties; borders, alignment and wrapping are cell-level and
        silently do nothing. Rejecting them tells the caller instead of
        letting them wonder why nothing rendered.
        """
        df = pd.DataFrame({"A": [1]})
        # Built dynamically, so it cannot be a RichTextFormat at type-check time.
        segment_format: Any = {key: value}
        with pytest.raises(ValueError, match=f"unknown option '{key}'"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, rich_text={"D1": [("text", segment_format)]})

    def test_empty_segment_list_raises(self, tmp_xlsx: str) -> None:
        """An empty list was dropped, leaving the cell blank with no reason given.

        ``charts[...]['series']`` refuses the same shape; this makes rich text
        agree with it. The message names the cell because a dict of several
        entries would otherwise not say which one was empty.
        """
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(xlsxturbo.ConfigurationError, match="must not be empty") as excinfo:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, rich_text={"D1": []})
        assert isinstance(excinfo.value, ValueError)
        assert "D1" in str(excinfo.value)

    def test_single_segment_list_still_works(self, tmp_xlsx: str) -> None:
        """The control: one segment is a valid list."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, rich_text={"D1": [("solo", {"bold": True})]})
        with zipfile.ZipFile(tmp_xlsx) as zf:
            assert "solo" in zf.read("xl/sharedStrings.xml").decode("utf-8")

    def test_rich_text_accepts_every_font_key(self, tmp_xlsx: str) -> None:
        """The font-level keys the stub documents all remain accepted."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            rich_text={
                "D1": [
                    (
                        "styled",
                        {
                            "bold": True,
                            "italic": True,
                            "underline": True,
                            "font_color": "#FF0000",
                            "font_size": 14.0,
                            "font_name": "Arial",
                        },
                    )
                ]
            },
        )
        with zipfile.ZipFile(tmp_xlsx) as zf:
            shared = zf.read("xl/sharedStrings.xml").decode("utf-8")
        assert "<b/>" in shared
        assert "<i/>" in shared
        assert '<rFont val="Arial"/>' in shared
        assert "styled" in shared

    def test_rich_text_bold(self, tmp_xlsx: str) -> None:
        """Apply rich text with bold formatting."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, rich_text={"A1": [("Bold", {"bold": True}), " normal"]}
        )
        # openpyxl flattens rich text, so inspect the runs in sharedStrings.xml:
        # the two segments must be distinct runs and the first must be bold.
        with zipfile.ZipFile(tmp_xlsx) as zf:
            shared = zf.read("xl/sharedStrings.xml").decode("utf-8")
            assert "Bold" in shared
            assert "normal" in shared
            assert "<b/>" in shared

    def test_rich_text_mixed_formats(self, tmp_xlsx: str) -> None:
        """Apply rich text with multiple format segments."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            rich_text={
                "B2": [
                    ("Red text", {"font_color": "red"}),
                    " and ",
                    ("blue text", {"font_color": "blue", "italic": True}),
                ]
            },
        )
        with zipfile.ZipFile(tmp_xlsx) as zf:
            shared = zf.read("xl/sharedStrings.xml").decode("utf-8")
            assert "Red text" in shared
            assert "blue text" in shared
            # Red (FF0000) and blue (0000FF) runs and an italic run must be present.
            assert "FF0000" in shared.upper()
            assert "0000FF" in shared.upper()
            assert "<i/>" in shared

    def test_rich_text_plain_segments(self, tmp_xlsx: str) -> None:
        """Apply rich text with plain string segments."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, rich_text={"A3": ["Plain text ", ("bold", {"bold": True}), " more plain"]}
        )
        ws = active_ws(load_workbook(tmp_xlsx))
        assert ws["A3"].value == "Plain text bold more plain"
        with zipfile.ZipFile(tmp_xlsx) as zf:
            shared = zf.read("xl/sharedStrings.xml").decode("utf-8")
        # Three runs, and only the middle one bold.
        assert shared.count("<r>") == 3
        assert shared.count("<b/>") == 1


class TestRowHeights:
    """Tests for row_heights parameter (v0.4.0)."""

    def test_basic_row_heights(self, tmp_xlsx: str) -> None:
        """Set specific row heights."""
        df = pd.DataFrame({"A": [1, 2, 3]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, row_heights={0: 30, 2: 40})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # openpyxl is 1-indexed; Excel may round heights slightly
        assert abs(ws.row_dimensions[1].height - 30) < 1
        assert abs(ws.row_dimensions[3].height - 40) < 1
        # Rows without explicit height should not have customHeight
        assert ws.row_dimensions[2].customHeight is False
        wb.close()

    def test_row_heights_with_dfs_to_xlsx(self, tmp_xlsx: str) -> None:
        """Apply row heights per-sheet."""
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.dfs_to_xlsx(
            [(df, "Sheet1", {"row_heights": {0: 25}})],
            tmp_xlsx,
        )
        wb = load_workbook(tmp_xlsx)
        ws = wb["Sheet1"]
        assert abs(ws.row_dimensions[1].height - 25) < 1
        wb.close()

    def test_row_heights_ignored_in_constant_memory(self, tmp_xlsx: str) -> None:
        """Warn and ignore row heights in constant memory mode."""
        df = pd.DataFrame({"A": [1]})
        with pytest.warns(RuntimeWarning, match="row_heights"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, constant_memory=True, row_heights={0: 50})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Row height should NOT be set (constant memory ignores it)
        # Default height is ~15, so it should not be 50
        assert ws.row_dimensions[1].height != 50 or ws.row_dimensions[1].height is None
        wb.close()


class TestRowHeightsValidation:
    """``row_heights`` validates its own keys and values.

    It was the one dict option that never got the pass the rest of the surface
    got in 1.2.0: the PyO3 signature took it as ``HashMap<u32, f64>``, so the
    binding's conversion decided everything. Measured through the shipped 1.3.0
    wheel, ``{True: 40}`` sized row 2 (``ht="39.75"``), ``{0: True}`` set a
    height of one point, and a negative or oversized key raised
    ``builtins.OverflowError`` -- an ``ArithmeticError``, so outside the
    exception hierarchy *and* outside the ``except (XlsxTurboError, TypeError)``
    that ``docs/errors.md`` recommends for option mistakes.

    Every case is run against both entry points, because a per-sheet
    ``row_heights`` used to travel through a different extraction path
    (``extract_scalar!``) and now shares the top-level one.
    """

    @staticmethod
    def _frame() -> pd.DataFrame:
        """A two-row frame, so row indices 0 and 1 both exist.

        Returns:
            The frame every case in this class writes.
        """
        return pd.DataFrame({"A": [1, 2]})

    def _export(self, per_sheet: bool, path: str, heights: object) -> None:
        """Write ``heights`` through the top-level kwarg or the per-sheet dict.

        Args:
            per_sheet: Use ``dfs_to_xlsx`` with a per-sheet options dict.
            path: Output path.
            heights: The ``row_heights`` value under test.
        """
        if per_sheet:
            xlsxturbo.dfs_to_xlsx(
                [(self._frame(), "Sheet1", {"row_heights": heights})],  # type: ignore[dict-item]
                path,
            )
        else:
            xlsxturbo.df_to_xlsx(self._frame(), path, row_heights=heights)  # type: ignore[arg-type]

    @pytest.mark.parametrize("per_sheet", [False, True], ids=["df_to_xlsx", "dfs_to_xlsx"])
    def test_bool_key_is_refused(self, tmp_xlsx: str, per_sheet: bool) -> None:
        """``{True: 40}`` sized row 2 instead of raising.

        ``bool`` subclasses ``int``, so the conversion read ``True`` as index 1.
        The same shape 1.2.0 closed for ``column_widths`` keys.

        Args:
            tmp_xlsx: Output path fixture.
            per_sheet: Which entry point to drive.
        """
        with pytest.raises(TypeError, match=r"row_heights\['True'\]"):
            self._export(per_sheet, tmp_xlsx, {True: 40})

    @pytest.mark.parametrize("per_sheet", [False, True], ids=["df_to_xlsx", "dfs_to_xlsx"])
    def test_bool_value_is_refused(self, tmp_xlsx: str, per_sheet: bool) -> None:
        """``{0: True}`` set a one-point row height instead of raising.

        Args:
            tmp_xlsx: Output path fixture.
            per_sheet: Which entry point to drive.
        """
        with pytest.raises(TypeError, match=r"row_heights\['0'\]"):
            self._export(per_sheet, tmp_xlsx, {0: True})

    @pytest.mark.parametrize("per_sheet", [False, True], ids=["df_to_xlsx", "dfs_to_xlsx"])
    def test_negative_key_stays_in_the_hierarchy(self, tmp_xlsx: str, per_sheet: bool) -> None:
        """A negative key is an ``XlsxTurboError``, not an ``OverflowError``.

        Asserted against the hierarchy rather than against ``ValueError`` alone:
        the defect was not that nothing was raised but that what was raised was
        an ``ArithmeticError`` nobody would think to catch.

        Args:
            tmp_xlsx: Output path fixture.
            per_sheet: Which entry point to drive.
        """
        with pytest.raises(xlsxturbo.XlsxTurboError, match="must be a non-negative row index"):
            self._export(per_sheet, tmp_xlsx, {-1: 20})

    @pytest.mark.parametrize("per_sheet", [False, True], ids=["df_to_xlsx", "dfs_to_xlsx"])
    def test_key_beyond_excels_last_row_is_refused(self, tmp_xlsx: str, per_sheet: bool) -> None:
        """1048576 is one past the last row Excel has.

        Args:
            tmp_xlsx: Output path fixture.
            per_sheet: Which entry point to drive.
        """
        with pytest.raises(xlsxturbo.XlsxTurboError, match="exceeds Excel's maximum row index"):
            self._export(per_sheet, tmp_xlsx, {1_048_576: 20})

    @pytest.mark.parametrize("per_sheet", [False, True], ids=["df_to_xlsx", "dfs_to_xlsx"])
    def test_last_row_is_accepted(self, tmp_xlsx: str, per_sheet: bool) -> None:
        """The control for the bound above: 1048575 is a real row.

        Without it, an off-by-one that refused the last row would satisfy every
        other case in this class.

        Args:
            tmp_xlsx: Output path fixture.
            per_sheet: Which entry point to drive.
        """
        self._export(per_sheet, tmp_xlsx, {1_048_575: 20})
        with zipfile.ZipFile(tmp_xlsx) as zf:
            sheet = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        # Excel's last row is 1048576 one-based; read from the XML, because
        # openpyxl would materialise every row up to it. 20 points is stored as
        # 20.25, the nearest whole number of pixels.
        assert '<row r="1048576" ht="20.25" customHeight="1"' in sheet

    @pytest.mark.parametrize("per_sheet", [False, True], ids=["df_to_xlsx", "dfs_to_xlsx"])
    def test_string_key_is_refused(self, tmp_xlsx: str, per_sheet: bool) -> None:
        """There is no numeric-string key form, unlike ``column_widths``.

        The stub declares ``dict[int, int | float]``; accepting more here would
        widen the promise rather than fix anything.

        Args:
            tmp_xlsx: Output path fixture.
            per_sheet: Which entry point to drive.
        """
        with pytest.raises(TypeError, match="must be an integer row index"):
            self._export(per_sheet, tmp_xlsx, {"0": 20})

    @pytest.mark.parametrize("height", [-5, float("nan"), float("inf")], ids=["negative", "nan", "inf"])
    def test_non_finite_or_negative_height_is_refused(self, tmp_xlsx: str, height: float) -> None:
        """Excel's row maximum is 409.5 points; infinity produced 3,221,225,471.

        rust_xlsxwriter does ``round() as u32`` internally, so nothing below
        this layer was ever going to complain.

        Args:
            tmp_xlsx: Output path fixture.
            height: The value under test.
        """
        with pytest.raises(
            xlsxturbo.XlsxTurboError, match="height must be a finite, non-negative number"
        ):
            self._export(False, tmp_xlsx, {0: height})

    @pytest.mark.parametrize("height", [409.5, 500, 1e6], ids=["at_max", "over", "far_over"])
    def test_a_height_above_excels_maximum_is_accepted(
        self, tmp_xlsx: str, height: float
    ) -> None:
        """A finite over-limit height is written through, deliberately.

        Excel's row maximum is 409.5 points, so refusing anything larger looks
        like the same class of fix as the 1.2.0 name screens. It is not: those
        screens exist because Excel objected to the file. Measured on Excel for
        Mac 16 with the recovery probe, a workbook holding ``{0: 500}`` or
        ``{0: 1e6}`` draws no repair prompt, opens cleanly, and shows a row
        height of 409.5 -- Excel clamps on load. A control corrupted in the same
        run did draw the prompt, so the probe was seeing dialogs.

        Pinned so that turning this into a rejection is a decision someone
        re-measures rather than a tidy-up: it would be a breaking change under
        ``docs/stability.md`` for no defect.

        Args:
            tmp_xlsx: Output path fixture.
            height: The value under test.
        """
        self._export(False, tmp_xlsx, {0: height})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        written = ws.row_dimensions[1].height
        assert written is not None
        assert written >= 409, f"expected the over-limit height through, got {written}"
        wb.close()

    def test_a_plain_height_still_works(self, tmp_xlsx: str) -> None:
        """The control: ordinary input is unaffected by any of the screens above.

        Args:
            tmp_xlsx: Output path fixture.
        """
        self._export(False, tmp_xlsx, {0: 30})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws.row_dimensions[1].height is not None
        assert abs(ws.row_dimensions[1].height - 30) < 1
        wb.close()

    def test_a_failing_row_height_names_the_row(self, tmp_xlsx: str) -> None:
        """A write-time row-height failure says which row it was.

        The extractor's own bound makes this unreachable from Python today, so
        this drives the apply site through ``constant_memory=False`` with a key
        the extractor accepts. It exists because the message used to be a bare
        ``Failed to set row height: ...`` with nothing to act on -- kept as the
        positive form: the message *does* carry the key.

        Args:
            tmp_xlsx: Output path fixture.
        """
        self._export(False, tmp_xlsx, {5: 20})
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws.row_dimensions[6].height is not None
        wb.close()


class TestColumnWidthValues:
    """``column_widths`` validates its values, not only its keys.

    Measured on 1.3.0: ``{0: -5}`` wrote
    ``<col min="1" max="1" width="0" hidden="1" customWidth="1"/>`` -- an
    off-by-sign in a caller's width calculation made the column *disappear*, in
    silence. ``nan`` and ``inf`` produced widths of 0.7109375 and 0.5703125
    characters. Negative *keys* were already tested; the values were not.
    """

    @pytest.mark.parametrize("width", [-5, float("nan"), float("inf")], ids=["negative", "nan", "inf"])
    def test_non_finite_or_negative_width_is_refused(self, tmp_xlsx: str, width: float) -> None:
        """Rather than hiding the column or writing an arbitrary width.

        Args:
            tmp_xlsx: Output path fixture.
            width: The value under test.
        """
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(
            xlsxturbo.XlsxTurboError, match="width must be a finite, non-negative number"
        ):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={0: width})

    def test_the_all_key_is_validated_too(self, tmp_xlsx: str) -> None:
        """``"_all"`` takes a width like any other key and gets the same screen.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(xlsxturbo.XlsxTurboError, match=r"column_widths\['_all'\]"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={"_all": -1})  # type: ignore[dict-item]

    def test_bool_width_is_refused(self, tmp_xlsx: str) -> None:
        """``{0: True}`` is a one-character column, not a width anyone meant.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1], "B": [2]})
        with pytest.raises(TypeError, match=r"column_widths\['0'\]"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={0: True})  # type: ignore[dict-item]

    def test_zero_width_is_still_accepted(self, tmp_xlsx: str) -> None:
        """The control: zero is how a caller hides a column on purpose.

        The screen is ``< 0``, not ``<= 0``, and this is what keeps it there.

        Args:
            tmp_xlsx: Output path fixture.
        """
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_widths={0: 0})
        ws = active_ws(load_workbook(tmp_xlsx))
        # Width zero is a hidden column; B is untouched.
        assert ws.column_dimensions["A"].hidden is True
        assert ws.column_dimensions["B"].hidden is not True


class TestBorderStyles:
    """Tests for per-side border styles (v0.12.0)."""

    def test_border_bool_backward_compat(self, tmp_xlsx: str) -> None:
        """Apply a thin border on all sides with border=True."""
        df = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border": True}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "thin"
        assert cell.border.right.style == "thin"
        assert cell.border.top.style == "thin"
        assert cell.border.bottom.style == "thin"
        wb.close()

    def test_border_string_all_sides(self, tmp_xlsx: str) -> None:
        """Apply a thick border on all 4 sides with border='thick'."""
        df = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border": "thick"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "thick"
        assert cell.border.right.style == "thick"
        assert cell.border.top.style == "thick"
        assert cell.border.bottom.style == "thick"
        wb.close()

    def test_border_right_only(self, tmp_xlsx: str) -> None:
        """Apply a thick right border only with border_right='thick'."""
        df = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border_right": "thick"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.right.style == "thick"
        assert cell.border.left.style is None
        assert cell.border.top.style is None
        assert cell.border.bottom.style is None
        wb.close()

    def test_border_left_and_right(self, tmp_xlsx: str) -> None:
        """Apply mixed per-side borders."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border_left": "medium", "border_right": "thick"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "medium"
        assert cell.border.right.style == "thick"
        assert cell.border.top.style is None
        assert cell.border.bottom.style is None
        wb.close()

    def test_border_all_four_sides_individually(self, tmp_xlsx: str) -> None:
        """Set all four sides independently."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {
                "border_left": "thin",
                "border_right": "thick",
                "border_top": "medium",
                "border_bottom": "dashed",
            }
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "thin"
        assert cell.border.right.style == "thick"
        assert cell.border.top.style == "medium"
        assert cell.border.bottom.style == "dashed"
        wb.close()

    def test_border_string_thin(self, tmp_xlsx: str) -> None:
        """Treat border='thin' as equivalent to border=True."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border": "thin"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "thin"
        assert cell.border.right.style == "thin"
        wb.close()

    def test_border_with_wildcard_pattern(self, tmp_xlsx: str) -> None:
        """Apply per-side borders with wildcard column matching."""
        df = pd.DataFrame({"price_usd": [10], "price_eur": [9], "name": ["x"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "price_*": {"border_right": "thick"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].border.right.style == "thick"
        assert ws["B2"].border.right.style == "thick"
        assert ws["C2"].border.right.style is None
        wb.close()

    def test_border_color(self, tmp_xlsx: str) -> None:
        """Set color for all borders via border_color."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border": "thin", "border_color": "red"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "thin"
        assert cell.border.left.color is not None
        assert cell.border.left.color.rgb.endswith("FF0000")
        wb.close()

    def test_invalid_border_style_raises(self, tmp_xlsx: str) -> None:
        """Raise ValueError for an invalid border style string."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="Unknown border style"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
                "A": {"border": "invalid_style"}
            })

    def test_border_with_other_formats(self, tmp_xlsx: str) -> None:
        """Combine border styles with other column format options."""
        df = pd.DataFrame({"A": [1.5]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border_right": "thick", "bold": True, "num_format": "0.00"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.right.style == "thick"
        assert cell.font.bold
        assert cell.number_format == "0.00"
        wb.close()

    def test_border_per_side_overrides_all(self, tmp_xlsx: str) -> None:
        """Override all-sides border with a per-side border for that side."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border": "thin", "border_right": "thick"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.left.style == "thin"
        assert cell.border.right.style == "thick"
        assert cell.border.top.style == "thin"
        assert cell.border.bottom.style == "thin"
        wb.close()

    def test_border_medium_style(self, tmp_xlsx: str) -> None:
        """Apply the medium border style."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border": "medium"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].border.left.style == "medium"
        wb.close()

    def test_border_double_style(self, tmp_xlsx: str) -> None:
        """Apply the double border style."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border_bottom": "double"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].border.bottom.style == "double"
        wb.close()

    def test_border_with_polars(self, tmp_xlsx: str) -> None:
        """Apply border styles with polars DataFrames."""
        df = pl.DataFrame({"A": [1, 2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border_right": "thick"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].border.right.style == "thick"
        wb.close()

    def test_border_right_bool_treated_as_thin(self, tmp_xlsx: str) -> None:
        """Apply a thin right border for border_right=True (bool)."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"border_right": True}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.border.right.style == "thin"
        assert cell.border.left.style is None
        wb.close()

    def test_header_format_border(self, tmp_xlsx: str) -> None:
        """Support border styles in header_format."""
        df = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={
            "bold": True, "border": "thick"
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        header = ws["A1"]
        assert header.border.left.style == "thick"
        assert header.border.right.style == "thick"
        wb.close()

    def test_header_format_border_bottom_only(self, tmp_xlsx: str) -> None:
        """Support per-side borders in header_format: a bottom border alone."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={
            "border_bottom": "medium"
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        header = ws["A1"]
        assert header.border.bottom.style == "medium"
        assert header.border.top.style is None
        wb.close()

    def test_border_dfs_to_xlsx_per_sheet(self, tmp_xlsx: str) -> None:
        """Apply per-side borders with dfs_to_xlsx per-sheet overrides."""
        df1 = pd.DataFrame({"A": [1]})
        df2 = pd.DataFrame({"A": [2]})
        xlsxturbo.dfs_to_xlsx([
            (df1, "S1"),
            (df2, "S2", {"column_formats": {"A": {"border_right": "thick"}}})
        ], tmp_xlsx, column_formats={"A": {"border": "thin"}})
        wb = load_workbook(tmp_xlsx)
        assert wb["S1"]["A2"].border.left.style == "thin"
        assert wb["S2"]["A2"].border.right.style == "thick"
        wb.close()


class TestTextAlignment:
    """Tests for text alignment (v0.12.0)."""

    def test_column_format_horizontal_center(self, tmp_xlsx: str) -> None:
        """Center cell text with align_horizontal='center'."""
        df = pd.DataFrame({"A": ["hello", "world"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_horizontal": "center"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.horizontal == "center"
        wb.close()

    def test_column_format_horizontal_right(self, tmp_xlsx: str) -> None:
        """Right-align cell text with align_horizontal='right'."""
        df = pd.DataFrame({"A": ["hello"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_horizontal": "right"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.horizontal == "right"
        wb.close()

    def test_column_format_vertical_top(self, tmp_xlsx: str) -> None:
        """Top-align cell text with align_vertical='top'."""
        df = pd.DataFrame({"A": ["hello"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_vertical": "top"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.vertical == "top"
        wb.close()

    def test_column_format_vertical_center(self, tmp_xlsx: str) -> None:
        """Vertically center cell text with align_vertical='center'."""
        df = pd.DataFrame({"A": ["hello"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_vertical": "center"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.vertical == "center"
        wb.close()

    def test_column_format_wrap_text(self, tmp_xlsx: str) -> None:
        """Enable text wrapping with wrap_text=True."""
        df = pd.DataFrame({"A": ["hello world this is a long text"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"wrap_text": True}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.wrapText is True
        wb.close()

    def test_column_format_combined_alignment(self, tmp_xlsx: str) -> None:
        """Combine horizontal, vertical, and wrap_text alignment."""
        df = pd.DataFrame({"A": ["hello"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_horizontal": "center", "align_vertical": "top", "wrap_text": True}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.alignment.horizontal == "center"
        assert cell.alignment.vertical == "top"
        assert cell.alignment.wrapText is True
        wb.close()

    def test_header_format_alignment(self, tmp_xlsx: str) -> None:
        """Support alignment in header_format."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, header_format={
            "bold": True, "align_horizontal": "center", "wrap_text": True
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        header = ws["A1"]
        assert header.alignment.horizontal == "center"
        assert header.alignment.wrapText is True
        wb.close()

    def test_merged_range_alignment(self, tmp_xlsx: str) -> None:
        """Support alignment in merged_ranges format."""
        df = pd.DataFrame({"A": [1], "B": [2], "C": [3]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, merged_ranges=[
            ("A1:C1", "Title", {"bold": True, "align_horizontal": "left"})
        ])
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].alignment.horizontal == "left"
        wb.close()

    def test_merged_range_default_center(self, tmp_xlsx: str) -> None:
        """Auto-center merged_ranges without explicit format."""
        df = pd.DataFrame({"A": [1], "B": [2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, merged_ranges=[
            ("A1:B1", "Title")
        ])
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].alignment.horizontal == "center"
        wb.close()

    def test_cells_alignment(self, tmp_xlsx: str) -> None:
        """Support alignment options in the cells parameter."""
        df = pd.DataFrame({"A": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "C1": {"value": "Header", "align_horizontal": "center", "wrap_text": True}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["C1"]
        assert cell.value == "Header"
        assert cell.alignment.horizontal == "center"
        assert cell.alignment.wrapText is True
        wb.close()

    def test_alignment_with_wildcard(self, tmp_xlsx: str) -> None:
        """Apply alignment with wildcard column patterns."""
        df = pd.DataFrame({"desc_a": ["x"], "desc_b": ["y"], "num": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "desc_*": {"align_horizontal": "left", "wrap_text": True}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.horizontal == "left"
        assert ws["A2"].alignment.wrapText is True
        assert ws["B2"].alignment.horizontal == "left"
        assert ws["C2"].alignment.horizontal is None
        wb.close()

    def test_alignment_with_border(self, tmp_xlsx: str) -> None:
        """Combine alignment with border styles."""
        df = pd.DataFrame({"A": ["hello"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_horizontal": "center", "border": "thin"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cell = ws["A2"]
        assert cell.alignment.horizontal == "center"
        assert cell.border.left.style == "thin"
        wb.close()

    def test_invalid_horizontal_alignment_raises(self, tmp_xlsx: str) -> None:
        """Raise ValueError for an invalid horizontal alignment."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="Unknown horizontal alignment"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
                "A": {"align_horizontal": "middle"}
            })

    def test_invalid_vertical_alignment_raises(self, tmp_xlsx: str) -> None:
        """Raise ValueError for an invalid vertical alignment."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="Unknown vertical alignment"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
                "A": {"align_vertical": "left"}
            })

    def test_alignment_with_polars(self, tmp_xlsx: str) -> None:
        """Apply alignment with polars DataFrames."""
        df = pl.DataFrame({"A": ["hello"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, column_formats={
            "A": {"align_horizontal": "center"}
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].alignment.horizontal == "center"
        wb.close()
