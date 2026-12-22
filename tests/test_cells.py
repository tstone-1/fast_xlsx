"""Tests for arbitrary cell writes and per-cell formatting."""

from __future__ import annotations

from typing import Any

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook


class TestCells:
    """Tests for arbitrary cell writes (v0.11.0)."""

    def test_simple_string_cell(self, tmp_xlsx: str) -> None:
        """Write a string to a specific cell."""
        df = pd.DataFrame({"a": [1, 2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"C1": "hello"})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb)["C1"].value == "hello"
        wb.close()

    def test_numeric_cells(self, tmp_xlsx: str) -> None:
        """Write int and float to cells."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"B5": 42, "C5": 3.14})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb)["B5"].value == 42
        assert abs(active_ws(wb)["C5"].value - 3.14) < 0.001
        wb.close()

    def test_bool_cell(self, tmp_xlsx: str) -> None:
        """Write a boolean to a cell."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"B2": True})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb)["B2"].value is True
        wb.close()

    def test_cell_with_num_format(self, tmp_xlsx: str) -> None:
        """Dict-style cell with num_format preserves text format."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "D6": {"value": "000123456789", "num_format": "@"}
        })
        wb = load_workbook(tmp_xlsx)
        cell = active_ws(wb)["D6"]
        assert cell.value == "000123456789"
        assert cell.number_format == "@"
        wb.close()

    def test_cell_overwrites_dataframe_data(self, tmp_xlsx: str) -> None:
        """Cells parameter overwrites existing DataFrame values."""
        df = pd.DataFrame({"a": ["original"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"A2": "overwritten"})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb)["A2"].value == "overwritten"
        wb.close()

    @pytest.mark.parametrize("polars", [False, True])
    @pytest.mark.parametrize("multi_sheet", [False, True])
    @pytest.mark.parametrize("value", [None, "", float("nan"), pd.NA, pd.NaT])
    @pytest.mark.parametrize("form", ["bare", "dict", "empty_format", "formatted"])
    def test_blank_cells_override_existing_data(
        self, tmp_xlsx: str, polars: bool, multi_sheet: bool, value: Any, form: str,
    ) -> None:
        """Explicit blanks remove existing data, independently of engine or styling."""
        data = {"a": ["synthetic original"], "b": ["keep"]}
        df = pl.DataFrame(data) if polars else pd.DataFrame(data)
        item: Any = value if form == "bare" else {"value": value}
        if form in ("empty_format", "formatted"):
            item["format"] = {} if form == "empty_format" else {"bold": True}
        cells = {"A2": item}
        if multi_sheet:
            xlsxturbo.dfs_to_xlsx([(df, "Sheet1", {"cells": cells})], tmp_xlsx)
        else:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells=cells)
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["A2"].value is None
        assert ws["B2"].value == "keep"
        assert ws["A1"].value == "a"
        assert ws["A2"].font.bold is (form == "formatted")
        wb.close()

    def test_cell_dict_missing_value_key(self, tmp_xlsx: str) -> None:
        """A dict with neither 'value' nor a format key that is set raises ValueError."""
        df = pd.DataFrame({"a": [1]})
        entries: list[Any] = [{}, {"format": {}}, {"format": None}, {"num_format": None}, {"format": {"bold": None}}]
        for entry in entries:
            with pytest.raises(ValueError, match=r"cells\['A1'\] dict missing 'value' key"):
                xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"A1": entry})

    def test_cell_dict_unknown_key_raises(self, tmp_xlsx: str) -> None:
        """A stray key like 'bold' (a format concern, not a cell key) is rejected, not silently dropped."""
        df = pd.DataFrame({"a": [1]})
        with pytest.raises(ValueError, match="unknown option 'bold'"):
            # Intentionally invalid: 'bold' is not a recognized cells dict key.
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"B1": {"value": "x", "bold": True}})  # type: ignore[typeddict-unknown-key]

    def test_invalid_cell_ref(self, tmp_xlsx: str) -> None:
        """Invalid cell reference raises ValueError."""
        df = pd.DataFrame({"a": [1]})
        with pytest.raises(ValueError):  # noqa: PT011
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"ZZZZ1": "x"})

    def test_signed_row_cannot_overwrite_a_data_cell(self, tmp_xlsx: str) -> None:
        """A+2 is not A2; a zero-padded A02 is."""
        df = pd.DataFrame({"a": [1]})
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"cells\['A\+2'\]: Invalid row number"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"A+2": "override"})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={" a02 ": "override"})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb)["A2"].value == "override"
        wb.close()

    def test_cells_per_sheet_override(self, tmp_xlsx: str) -> None:
        """Per-sheet cells override global cells in dfs_to_xlsx."""
        df1 = pd.DataFrame({"a": [1]})
        df2 = pd.DataFrame({"b": [2]})
        xlsxturbo.dfs_to_xlsx(
            [(df1, "S1"), (df2, "S2", {"cells": {"C1": "per-sheet"}})],
            tmp_xlsx, cells={"C1": "global"})
        wb = load_workbook(tmp_xlsx)
        assert wb["S1"]["C1"].value == "global"
        assert wb["S2"]["C1"].value == "per-sheet"
        wb.close()

    def test_num_format_wrong_type_raises(self, tmp_xlsx: str) -> None:
        """Non-string num_format raises TypeError."""
        df = pd.DataFrame({"a": [1]})
        with pytest.raises(TypeError):
            # num_format must be str; int is intentionally invalid to trigger TypeError
            xlsxturbo.df_to_xlsx(df, tmp_xlsx,
                cells={"A1": {"value": "x", "num_format": 123}})  # type: ignore[dict-item]

    def test_cells_with_polars(self, tmp_xlsx: str) -> None:
        """Cells work with polars DataFrames."""
        df = pl.DataFrame({"a": [1, 2]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={"C1": "extra"})
        wb = load_workbook(tmp_xlsx)
        assert active_ws(wb)["C1"].value == "extra"
        wb.close()


class TestCellsPerSheet:
    """Tests for cells with per-sheet SheetOptions in dfs_to_xlsx (item 6)."""

    def test_cells_per_sheet_3tuple(self, tmp_xlsx: str) -> None:
        """Per-sheet cells override via 3-tuple SheetOptions."""
        df1 = pd.DataFrame({"a": [1, 2]})
        df2 = pd.DataFrame({"b": [3, 4]})
        xlsxturbo.dfs_to_xlsx([
            (df1, "Sheet1", {"cells": {"C1": "note1", "C2": 100}}),
            (df2, "Sheet2", {"cells": {"C1": "note2"}}),
        ], tmp_xlsx)
        wb = load_workbook(tmp_xlsx)
        assert wb["Sheet1"]["C1"].value == "note1"
        assert wb["Sheet1"]["C2"].value == 100
        assert wb["Sheet2"]["C1"].value == "note2"
        assert wb["Sheet2"]["C2"].value is None
        wb.close()

    def test_cells_per_sheet_overrides_global(self, tmp_xlsx: str) -> None:
        """Per-sheet cells replace (not merge with) global cells."""
        df1 = pd.DataFrame({"a": [1]})
        df2 = pd.DataFrame({"a": [2]})
        xlsxturbo.dfs_to_xlsx([
            (df1, "S1"),
            (df2, "S2", {"cells": {"D1": "override"}}),
        ], tmp_xlsx, cells={"C1": "global"})
        wb = load_workbook(tmp_xlsx)
        # S1 gets global cells
        assert wb["S1"]["C1"].value == "global"
        # S2 gets per-sheet cells (override replaces global)
        assert wb["S2"]["D1"].value == "override"
        assert wb["S2"]["C1"].value is None
        wb.close()

    def test_cells_per_sheet_with_num_format(self, tmp_xlsx: str) -> None:
        """Per-sheet cells with num_format via SheetOptions."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.dfs_to_xlsx([
            (df, "S1", {"cells": {
                "C1": {"value": "12345", "num_format": "@"}
            }}),
        ], tmp_xlsx)
        wb = load_workbook(tmp_xlsx)
        cell = wb["S1"]["C1"]
        assert str(cell.value) == "12345"
        assert cell.number_format == "@"
        wb.close()

    def test_cells_per_sheet_with_alignment(self, tmp_xlsx: str) -> None:
        """Per-sheet cells with alignment via SheetOptions."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.dfs_to_xlsx([
            (df, "S1", {"cells": {
                "C1": {"value": "centered", "align_horizontal": "center"}
            }}),
        ], tmp_xlsx)
        wb = load_workbook(tmp_xlsx)
        cell = wb["S1"]["C1"]
        assert cell.value == "centered"
        assert cell.alignment.horizontal == "center"
        wb.close()


class TestCellsFormatting:
    """Tests for cells with formatting options beyond num_format (item 7)."""

    @pytest.mark.parametrize("multi_sheet", [False, True])
    def test_reusable_full_format(self, tmp_xlsx: str, multi_sheet: bool) -> None:
        """Full cell styles survive writing, including borders and blank cells."""
        style: Any = {
            "font_name": "Arial", "font_size": 14, "bold": True,
            "italic": True, "underline": True, "font_color": "#FFFFFF",
            "bg_color": "#336699", "border": "thin", "border_top": "thick",
            "border_bottom": "double", "border_left": "dashed", "border_color": "#FF0000",
            "align_horizontal": "right", "align_vertical": "top",
            "wrap_text": True, "quote_prefix": True, "num_format": "@",
        }
        before = style.copy()
        cells: Any = {
            "C1": {"value": "000123", "format": style},
            "C2": {"value": None, "format": style},
            "C3": {"value": "override", "format": style, "font_name": "Courier New",
                   "quote_prefix": False, "wrap_text": False, "num_format": "General",
                   "align_horizontal": "left", "align_vertical": "center"},
            "C4": {"value": "defaults", "format": None, "font_name": "Arial"},
            "C5": {"value": "inherit", "format": style, "font_name": None,
                   "quote_prefix": None, "wrap_text": None},
        }
        df = pl.DataFrame({"Example": [1]})
        if multi_sheet:
            xlsxturbo.dfs_to_xlsx([(df, "Example", {"cells": cells})], tmp_xlsx)
        else:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells=cells)
        assert style == before
        wb = load_workbook(tmp_xlsx)
        try:
            ws = active_ws(wb)
            for ref in ("C1", "C2", "C5"):
                cell = ws[ref]
                assert cell.font.name == "Arial"
                assert cell.font.sz == 14
                assert cell.font.b
                assert cell.font.i
                assert cell.font.u == "single"
                assert cell.font.color is not None
                assert cell.font.color.rgb == "FFFFFFFF"
                assert cell.fill.patternType == "solid"
                assert cell.fill.fgColor.rgb == "FF336699"
                for side, expected in (("top", "thick"), ("bottom", "double"),
                                       ("left", "dashed"), ("right", "thin")):
                    border = getattr(cell.border, side)
                    assert border.style == expected
                    assert border.color.rgb == "FFFF0000"
                assert cell.alignment.horizontal == "right"
                assert cell.alignment.vertical == "top"
                assert cell.alignment.wrap_text
                assert cell.quotePrefix
                assert cell.number_format == "@"
            assert ws["C1"].value == "000123"
            assert ws["C1"].data_type == "s"
            assert ws["C2"].value is None
            override = ws["C3"]
            assert override.font.name == "Courier New"
            assert override.font.b
            assert not override.quotePrefix
            assert not override.alignment.wrap_text
            assert override.number_format == "General"
            assert override.alignment.horizontal == "left"
            assert override.alignment.vertical == "center"
            assert ws["C4"].font.name == "Arial"
            assert not ws["C4"].font.b
        finally:
            wb.close()

    @pytest.mark.parametrize(("style", "error_class", "field"), [
        ("bold", xlsxturbo.ConfigurationTypeError, "format"),
        ({1: True}, xlsxturbo.ConfigurationTypeError, "keys"),
        ({"typo": True}, xlsxturbo.ConfigurationError, "typo"),
        ({"bold": "yes"}, xlsxturbo.ConfigurationError, "bold"),
        ({"font_color": "not-a-color"}, xlsxturbo.ConfigurationError, "font_color"),
        ({"border_bottom": "not-a-border"}, xlsxturbo.ConfigurationError, "border_bottom"),
    ])
    def test_invalid_full_format(self, tmp_xlsx: str, style: Any,
                                 error_class: type[Exception], field: str) -> None:
        """Invalid nested formats identify the cell and the failing field."""
        cells: Any = {"C7": {"value": "example", "format": style}}
        with pytest.raises(error_class, match=field) as error:
            xlsxturbo.df_to_xlsx(pl.DataFrame({"Example": [1]}), tmp_xlsx, cells=cells)
        assert "C7" in str(error.value)

    @pytest.mark.parametrize("multi_sheet", [False, True])
    def test_font_name_and_quote_prefix(self, tmp_xlsx: str, multi_sheet: bool) -> None:
        """Cell formatting preserves leading zeros without inserting an apostrophe."""
        df = pd.DataFrame({"Example": [1]})
        cells: Any = {
            "C1": {"value": "000123", "num_format": "@", "font_name": "Verdana", "quote_prefix": True},
            "C2": {"value": "font only", "font_name": "Courier New"},
            "C3": {"value": "quote only", "quote_prefix": True},
            "C4": {"value": "no quote", "quote_prefix": False},
            "C5": {"value": "defaults", "font_name": None, "quote_prefix": None},
            "C6": {"value": 123, "quote_prefix": True},
        }
        if multi_sheet:
            xlsxturbo.dfs_to_xlsx([(df, "Example", {"cells": cells})], tmp_xlsx)
        else:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells=cells)
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        assert ws["C1"].value == "000123"
        assert ws["C1"].data_type == "s"
        assert ws["C1"].number_format == "@"
        assert ws["C1"].font.name == "Verdana"
        assert ws["C1"].quotePrefix is True
        assert ws["C2"].font.name == "Courier New"
        assert ws["C2"].quotePrefix is False
        assert ws["C3"].quotePrefix is True
        assert ws["C4"].quotePrefix is False
        assert ws["C5"].quotePrefix is False
        assert ws["C6"].value == 123
        assert ws["C6"].data_type == "n"
        assert ws["C6"].quotePrefix is True
        wb.close()

    @pytest.mark.parametrize(("field", "value"), [("font_name", 123), ("quote_prefix", "yes"), ("quote_prefix", 1)])
    def test_invalid_font_and_quote_types(self, tmp_xlsx: str, field: str, value: Any) -> None:
        """Mistyped new cell options retain the cell-specific type error category."""
        df = pd.DataFrame({"Example": [1]})
        cells: Any = {"C1": {"value": "example", field: value}}
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match=field) as error:
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells=cells)
        assert "C1" in str(error.value)
        assert "must be" in str(error.value)

    def test_cells_with_horizontal_alignment(self, tmp_xlsx: str) -> None:
        """Write cells with align_horizontal."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "C1": {"value": "right-aligned", "align_horizontal": "right"}
        })
        wb = load_workbook(tmp_xlsx)
        cell = active_ws(wb)["C1"]
        assert cell.value == "right-aligned"
        assert cell.alignment.horizontal == "right"
        wb.close()

    def test_cells_with_vertical_alignment(self, tmp_xlsx: str) -> None:
        """Write cells with align_vertical."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "C1": {"value": "top", "align_vertical": "top"}
        })
        wb = load_workbook(tmp_xlsx)
        cell = active_ws(wb)["C1"]
        assert cell.value == "top"
        assert cell.alignment.vertical == "top"
        wb.close()

    def test_cells_with_wrap_text(self, tmp_xlsx: str) -> None:
        """Write cells with wrap_text."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "C1": {"value": "long text here", "wrap_text": True}
        })
        wb = load_workbook(tmp_xlsx)
        cell = active_ws(wb)["C1"]
        assert cell.value == "long text here"
        assert cell.alignment.wrapText is True
        wb.close()

    def test_cells_with_combined_formatting(self, tmp_xlsx: str) -> None:
        """Write cells with num_format + alignment + wrap_text together."""
        df = pd.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "C1": {
                "value": 0.15,
                "num_format": "0.00%",
                "align_horizontal": "center",
                "align_vertical": "top",
                "wrap_text": True
            }
        })
        wb = load_workbook(tmp_xlsx)
        cell = active_ws(wb)["C1"]
        assert cell.number_format == "0.00%"
        assert cell.alignment.horizontal == "center"
        assert cell.alignment.vertical == "top"
        assert cell.alignment.wrapText is True
        wb.close()

    def test_cells_formatting_with_polars(self, tmp_xlsx: str) -> None:
        """Cells formatting works with polars DataFrames."""
        df = pl.DataFrame({"a": [1]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, cells={
            "C1": {"value": "test", "align_horizontal": "center"}
        })
        wb = load_workbook(tmp_xlsx)
        cell = active_ws(wb)["C1"]
        assert cell.value == "test"
        assert cell.alignment.horizontal == "center"
        wb.close()
