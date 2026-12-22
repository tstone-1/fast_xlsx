"""Tests for `cells` entries without a `value`: a format on top of what the cell has."""

from __future__ import annotations

import datetime as dt
import warnings
from typing import Any

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook

YELLOW = "FFFFFF00"
MARK: Any = {"format": {"bg_color": "#FFFF00"}}


def _frame(frame_type: Any = pl.DataFrame) -> Any:
    return frame_type(
        {
            "due": [dt.date(2026, 1, 31), dt.date(2026, 2, 28)],
            "at": [dt.datetime(2026, 1, 31, 8, 30), dt.datetime(2026, 2, 28, 9, 0)],
            "amount": [1234.5, 99.0],
            "name": ["x", None],
        }
    )


def _seen(cell: Any) -> tuple[Any, str, str, str | None]:
    """Value, data type, number format and fill colour."""
    fill = cell.fill.fgColor.rgb if cell.fill.fill_type else None
    return (cell.value, cell.data_type, cell.number_format, fill)


@pytest.mark.parametrize("multi", [False, True])
@pytest.mark.parametrize("frame_type", [pd.DataFrame, pl.DataFrame])
def test_keeps_value_and_format(tmp_xlsx: str, frame_type: Any, multi: bool) -> None:
    """Every marked cell differs from the unmarked export in its fill only."""
    refs = ["A1", "A2", "B2", "C2", "D2", "D3", "E1", "E2"]
    options: dict[str, Any] = {
        "column_formats": {"amount": {"num_format": "#,##0.00"}},
        "formula_columns": {"double": "=C{row}*2"},
    }

    def export(cells: Any) -> Any:
        if multi:
            xlsxturbo.dfs_to_xlsx([(_frame(frame_type), "S", {"cells": cells})], tmp_xlsx, **options)
        else:
            xlsxturbo.df_to_xlsx(_frame(frame_type), tmp_xlsx, cells=cells, **options)
        return active_ws(load_workbook(tmp_xlsx))

    plain = export({})
    marked = export(dict.fromkeys(refs, MARK))
    for row in plain.iter_rows():
        for cell in row:
            value, kind, number_format, _ = _seen(cell)
            expected = (value, kind, number_format, YELLOW if cell.coordinate in refs else None)
            assert _seen(marked[cell.coordinate]) == expected, cell.coordinate
    assert marked["A2"].number_format == "yyyy-mm-dd"
    assert marked["B2"].number_format == "yyyy-mm-dd hh:mm:ss"
    assert marked["C2"].number_format == "#,##0.00"
    assert (marked["E2"].value, marked["E2"].data_type) == ("=C2*2", "f")


def test_date_column_format_and_own_number_format(tmp_xlsx: str) -> None:
    """A date keeps its column's format, and an own num_format wins, as a shorthand too."""
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx,
        column_formats={"due": {"num_format": "dd.mm.yyyy", "bold": True}},
        cells={"A2": MARK, "A3": {"num_format": "mmm yy"}, "B2": {"format": {"num_format": "yyyy"}}},
    )
    ws = active_ws(load_workbook(tmp_xlsx))
    assert (ws["A2"].number_format, ws["A2"].font.b, _seen(ws["A2"])[3]) == ("dd.mm.yyyy", True, YELLOW)
    assert (ws["A3"].number_format, ws["A3"].font.b) == ("mmm yy", True)
    assert ws["B2"].number_format == "yyyy"


def test_header_takes_header_format_and_header_formats(tmp_xlsx: str) -> None:
    """The base of a header is the merged one; False switches a key off, None keeps it."""
    entry: Any = {"format": {"bg_color": "#FFFF00", "italic": False, "bold": None}}
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx,
        header_format={"bold": True}, header_formats={"am*": {"italic": True}, "double": {"italic": True}},
        formula_columns={"double": "=C{row}*2"}, cells={"C1": entry, "E1": MARK, "D1": MARK},
    )
    ws = active_ws(load_workbook(tmp_xlsx))
    got = [(c.value, bool(c.font.b), bool(c.font.i), _seen(c)[3]) for c in (ws["C1"], ws["D1"], ws["E1"])]
    assert got == [
        ("amount", True, False, YELLOW), ("name", True, False, YELLOW), ("double", True, True, YELLOW),
    ]


def test_table_header_keeps_its_text(tmp_xlsx: str) -> None:
    """A format does not rename a table column."""
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx, table_style="Medium2", header_format={"bold": True}, cells={"C1": MARK},
    )
    ws = active_ws(load_workbook(tmp_xlsx))
    assert (ws["C1"].value, ws["C1"].font.b, _seen(ws["C1"])[3]) == ("amount", True, YELLOW)
    (table,) = ws.tables.values()
    assert table.column_names == ["due", "at", "amount", "name"]


def test_pivot_source_header(tmp_xlsx: str) -> None:
    """A pivot source refuses a new header text, not a format."""
    options: Any = {"pivot_tables": {"Pivot!A3": {"rows": ["name"], "values": [{"field": "amount"}]}}}
    xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, cells={"C1": MARK}, **options)
    assert _seen(load_workbook(tmp_xlsx).worksheets[0]["C1"])[3] == YELLOW
    rewrite: Any = {"C1": {"value": "amount", **MARK}}
    with pytest.raises(xlsxturbo.ConfigurationError, match="header row"):
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, cells=rewrite, **options)


def test_empty_cells(tmp_xlsx: str) -> None:
    """A cell outside the frame stays empty; `'value': None` still clears."""
    cells: Any = {"H9": MARK, "C2": {"value": None, **MARK}}
    xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, cells=cells)
    ws = active_ws(load_workbook(tmp_xlsx))
    for ref in ("H9", "C2"):
        assert (ws[ref].value, _seen(ws[ref])[3]) == (None, YELLOW)


def test_several_frames(tmp_xlsx: str) -> None:
    """An entry may format another frame's cells, and builds on earlier entries."""
    small = pl.DataFrame({"n": [dt.date(2026, 3, 1)], "m": [5]})
    first: Any = {
        "column_formats": {"m": {"num_format": "0.0"}},
        "cells": {"B7": MARK, "A2": {"format": {"bold": True}}, "D1": {"value": dt.date(2026, 4, 1)}},
    }
    second: Any = {
        "startrow": 5,
        "column_formats": {"m": {"num_format": "0.000"}},
        "header_format": {"bold": True},
        "cells": {"B2": MARK, "A2": MARK, "D1": MARK, "A6": MARK},
    }
    xlsxturbo.dfs_to_xlsx([(small, "S", first), (small, "s", second)], tmp_xlsx)
    ws = load_workbook(tmp_xlsx)["S"]
    assert _seen(ws["B2"]) == (5, "n", "0.0", YELLOW)
    assert _seen(ws["B7"]) == (5, "n", "0.000", YELLOW)
    assert _seen(ws["A2"])[2:] == ("yyyy-mm-dd", YELLOW)
    assert ws["A2"].font.b
    assert _seen(ws["D1"])[2:] == ("yyyy-mm-dd", YELLOW)
    assert ws["A6"].font.b


def test_global_cells_reach_every_sheet(tmp_xlsx: str) -> None:
    """The keyword's entries take each sheet's own formats as their base."""
    xlsxturbo.dfs_to_xlsx(
        [
            (_frame(), "A", {"column_formats": {"amount": {"num_format": "0.0"}}}),
            (_frame(), "B", {"column_formats": {"amount": {"num_format": "0.00"}}}),
        ],
        tmp_xlsx, cells={"C2": MARK},
    )
    wb = load_workbook(tmp_xlsx)
    assert [_seen(wb[name]["C2"])[2:] for name in "AB"] == [("0.0", YELLOW), ("0.00", YELLOW)]


def test_the_combined_format_is_checked(tmp_xlsx: str) -> None:
    """Keys that contradict the inherited format are refused, as in one dict."""
    for column, entry in (({"shrink": True}, {"wrap_text": True}), ({}, {"format": {"nope": 1}})):
        formats: Any = {"name": column}
        cells: Any = {"D2": entry}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"cells\['D2'\]"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, column_formats=formats, cells=cells)


@pytest.mark.parametrize(
    ("ref", "options", "other"),
    [
        ("H2", {"hyperlinks": [("H2", "https://example.com")]}, "hyperlinks"),
        ("H2", {"rich_text": {"H2": ["a", ("b", {"bold": True})]}}, "rich_text"),
        ("H2", {"checkboxes": {"H2": True}}, "checkboxes"),
        ("I2", {"merged_ranges": [("H2:J3", "x")]}, "merged_ranges"),
        ("H3", {"array_formulas": {"H2:H3": "=C2:C3*2"}}, "array_formulas"),
        ("A4", {"table_style": "Medium2", "table_options": {"total_row": True}}, "total row"),
    ],
)
@pytest.mark.parametrize("multi", [False, True])
def test_refused_on_cells_other_options_write(
    tmp_xlsx: str, ref: str, options: dict[str, Any], other: str, multi: bool
) -> None:
    """These cells have their format in the option that writes them."""
    cells = {ref: MARK}
    entries: Any = [(_frame(), "S", {**options, "cells": cells})]
    if multi:
        entries = [(_frame(), "S", options), (_frame(), "S", {"startrow": 9, "cells": cells})]
    with pytest.raises(xlsxturbo.ConfigurationError, match=other) as info:
        xlsxturbo.dfs_to_xlsx(entries, tmp_xlsx)
    assert f"cells['{ref}']" in str(info.value)
    if multi:
        return
    with pytest.raises(xlsxturbo.ConfigurationError, match=other) as info:
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, cells=cells, **options)
    assert f"cells['{ref}']" in str(info.value)


def test_constant_memory_skips_it_with_the_warning(tmp_xlsx: str) -> None:
    """`cells` is skipped as a whole there."""
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, constant_memory=True, cells={"C2": MARK})
    assert any("cells" in str(w.message) for w in caught)
    assert _seen(active_ws(load_workbook(tmp_xlsx))["C2"])[3] is None
