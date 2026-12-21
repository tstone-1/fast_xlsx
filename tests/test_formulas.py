"""Tests for the formula_columns feature."""

from __future__ import annotations

import zipfile

import pandas as pd
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook


class TestFormulaColumns:
    """Tests for formula_columns feature (v0.9.0)."""

    def test_basic_formula(self, tmp_xlsx: str) -> None:
        """Formula column appended after data columns."""
        df = pd.DataFrame({"price": [100, 200], "quantity": [5, 3]})
        _rows, cols = xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, formula_columns={"Total": "=A{row}*B{row}"}
        )
        assert cols == 3  # price, quantity, Total
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Header should be "Total"
        assert ws["C1"].value == "Total"
        # Data rows should have formulas (openpyxl shows them as =formula)
        assert ws["C2"].value == "=A2*B2"
        assert ws["C3"].value == "=A3*B3"
        wb.close()

    def test_multiple_formula_columns(self, tmp_xlsx: str) -> None:
        """Multiple formula columns in order."""
        df = pd.DataFrame({"price": [100], "qty": [5], "tax": [0.1]})
        _rows, cols = xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            formula_columns={
                "Subtotal": "=A{row}*B{row}",
                "TaxAmt": "=D{row}*C{row}",
            },
        )
        assert cols == 5  # price, qty, tax, Subtotal, TaxAmt
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["D1"].value == "Subtotal"
        assert ws["E1"].value == "TaxAmt"
        assert ws["D2"].value == "=A2*B2"
        assert ws["E2"].value == "=D2*C2"
        wb.close()

    def test_formula_row_placeholder(self, tmp_xlsx: str) -> None:
        """The {row} placeholder is correctly replaced per row."""
        df = pd.DataFrame({"A": [10, 20, 30]})
        xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, formula_columns={"Double": "=A{row}*2"}
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["B2"].value == "=A2*2"
        assert ws["B3"].value == "=A3*2"
        assert ws["B4"].value == "=A4*2"
        wb.close()

    def test_formula_columns_empty_dataframe(self, tmp_xlsx: str) -> None:
        """An empty DataFrame writes cleanly, skipping the formula column when there are no data rows."""
        df = pd.DataFrame({"A": []})
        _rows, cols = xlsxturbo.df_to_xlsx(
            df, tmp_xlsx, formula_columns={"Total": "=A{row}*2"}
        )
        # No data rows -> the formula column is not appended.
        assert cols == 1
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A1"].value == "A"  # header still written
        assert ws["B1"].value is None  # no formula column emitted
        wb.close()

    def test_formula_with_dfs_to_xlsx(self, tmp_xlsx: str) -> None:
        """Formula columns work in multi-sheet mode."""
        df = pd.DataFrame({"A": [1, 2]})
        xlsxturbo.dfs_to_xlsx(
            [(df, "Sheet1", {"formula_columns": {"Sum": "=A{row}+10"}})],
            tmp_xlsx,
        )
        wb = load_workbook(tmp_xlsx)
        ws = wb["Sheet1"]
        assert ws["B1"].value == "Sum"
        assert ws["B2"].value == "=A2+10"
        wb.close()


class TestFormulaColumnsHeaderFalse:
    """Regression tests for formula_columns with header=False (v0.10.5 fix)."""

    def test_formula_columns_header_false(self, tmp_xlsx: str) -> None:
        """Formula columns work correctly when header=False."""
        df = pd.DataFrame({"A": [10, 20], "B": [1, 2]})
        _rows, cols = xlsxturbo.df_to_xlsx(
            df, tmp_xlsx,
            header=False,
            formula_columns={"Sum": "=A{row}+B{row}"},
        )
        assert cols == 3  # 2 data + 1 formula
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Row 1 should have data, not headers
        assert ws["A1"].value == 10
        # Formula column should be in C (0-indexed col 2)
        assert ws["C1"].value is not None
        wb.close()

    def test_formula_columns_header_true(self, tmp_xlsx: str) -> None:
        """Formula columns still work correctly when header=True."""
        df = pd.DataFrame({"A": [10, 20], "B": [1, 2]})
        _rows, cols = xlsxturbo.df_to_xlsx(
            df, tmp_xlsx,
            header=True,
            formula_columns={"Sum": "=A{row}+B{row}"},
        )
        assert cols == 3
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        # Row 1 should have headers
        assert ws["A1"].value == "A"
        assert ws["C1"].value == "Sum"
        # Row 2 should have data
        assert ws["A2"].value == 10
        wb.close()


class TestFormulaColumnHeaderFormat:
    """``header_format`` reaches a formula column's header, not only the frame's."""

    def test_header_format_reaches_the_formula_header(self, tmp_xlsx: str) -> None:
        """The formula header is written by ``apply_formula_columns``, a separate site.

        The frame's own header cells are formatted while the frame is written;
        the formula column's header is written later, and the format has to be
        handed to it. The frame header is asserted too, as the control.
        """
        df = pd.DataFrame({"A": [10, 20], "B": [1, 2]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            header_format={"bold": True},
            formula_columns={"Sum": "=A{row}+B{row}"},
        )
        ws = active_ws(load_workbook(tmp_xlsx))
        assert ws["C1"].value == "Sum"
        assert ws["A1"].font.bold is True
        assert ws["C1"].font.bold is True, "the formula column header lost header_format"
        assert ws["C2"].font.bold is not True, "header_format leaked into the formula cells"


class TestFunctionNameInASheetName:
    """A quoted sheet name that looks like a function call is left alone.

    rust_xlsxwriter before 0.107.0 wrote ``'_xlfn.GROUPBY(2026)'!A2``, which names no sheet.
    """

    @pytest.mark.parametrize(
        ("template", "written"),
        [
            ("='GROUPBY(2026)'!A{row}", "'GROUPBY(2026)'!A2"),
            ("='it''s XLOOKUP(1)'!A{row}", "'it''s XLOOKUP(1)'!A2"),
            ("=XLOOKUP(1,A1:A2,A1:A2)", "_xlfn.XLOOKUP(1,A1:A2,A1:A2)"),
        ],
        ids=["dynamic", "doubled-quote", "control-prefixed"],
    )
    def test_prefix(self, tmp_xlsx: str, template: str, written: str) -> None:
        """Only a real function call gets the ``_xlfn.`` prefix."""
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1]}), tmp_xlsx, formula_columns={"t": template})
        with zipfile.ZipFile(tmp_xlsx) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert f">{written}</f>" in sheet


class TestFormulaEndingInAnArrayConstant:
    """An array constant keeps exactly one closing brace (#233)."""

    @pytest.mark.parametrize(
        ("template", "written"),
        [
            ("=SUM({1,2})*{2}", "SUM({1,2})*{2}"),
            ("=A{row}+{1}", "A2+{1}"),
            ("=SUM({1,2})", "SUM({1,2})"),
            ("=A{row}*2", "A2*2"),
        ],
    )
    def test_formula_column_is_written_whole(self, tmp_xlsx: str, template: str, written: str) -> None:
        """A template ending in a brace keeps it; one that does not is unchanged."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, formula_columns={"t": template})
        with zipfile.ZipFile(tmp_xlsx) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert f"<f>{written}</f>" in sheet

    def test_conditional_format_formula_is_refused(self, tmp_xlsx: str) -> None:
        """An array constant in a conditional format formula is refused, not written.

        Excel refuses it there; test_conditional_formats.py covers the other cases.
        """
        df = pd.DataFrame({"a": [1, 2]})
        with pytest.raises(xlsxturbo.ConfigurationError, match="does not allow array constants"):
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                conditional_formats={"a": {"type": "formula", "formula": "=A2={1}", "format": {"bold": True}}},
            )
