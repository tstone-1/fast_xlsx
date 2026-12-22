"""Tests for `header_formats`: header formats by column name or pattern."""

from __future__ import annotations

import warnings
from typing import Any

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook

BLUE = "FFDDEBF7"
GREEN = "FFE2EFDA"


def _frame(frame_type: Any = pl.DataFrame) -> Any:
    return frame_type({"in_qty": [2, 3], "in_price": [5.0, 6.0], "check": ["ok", "ok"]})


def _headers(ws: Any, row: int = 1) -> dict[str, tuple[bool, str | None]]:
    """Header text -> (bold, fill colour or None)."""
    return {
        c.value: (bool(c.font.b), c.fill.fgColor.rgb if c.fill.fill_type else None)
        for c in ws[row]
        if c.value is not None
    }


@pytest.mark.parametrize("frame_type", [pd.DataFrame, pl.DataFrame])
@pytest.mark.parametrize("extra", [{}, {"table_style": "Medium2"}, {"autofilter": True}])
def test_merges_over_header_format_and_reaches_formula_columns(
    tmp_xlsx: str, frame_type: Any, extra: dict[str, Any]
) -> None:
    """The base stays for every header; a match adds to it, formula columns included."""
    xlsxturbo.df_to_xlsx(
        _frame(frame_type),
        tmp_xlsx,
        header_format={"bold": True},
        header_formats={"in_*": {"bg_color": "#DDEBF7"}, "out_*": {"bg_color": "#E2EFDA"}},
        formula_columns={"out_total": "=A{row}*B{row}", "rest": "=A{row}"},
        **extra,
    )
    ws = active_ws(load_workbook(tmp_xlsx))
    assert _headers(ws) == {
        "in_qty": (True, BLUE),
        "in_price": (True, BLUE),
        "check": (True, None),
        "out_total": (True, GREEN),
        "rest": (True, None),
    }
    assert not any(c.font.b or c.fill.fill_type for c in ws[2])


@pytest.mark.parametrize("extra", [{}, {"table_style": "Medium2"}])
def test_without_header_format_only_matches_are_formatted(tmp_xlsx: str, extra: dict[str, Any]) -> None:
    """No base is needed, also when only one table column gets a format."""
    xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, header_formats={"check": {"bold": True}}, **extra)
    assert _headers(active_ws(load_workbook(tmp_xlsx))) == {
        "in_qty": (False, None), "in_price": (False, None), "check": (True, None),
    }


def test_first_match_wins(tmp_xlsx: str) -> None:
    """A later match does not add to or replace an earlier one."""
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx,
        header_formats={"in_qty": {"bg_color": "#DDEBF7"}, "*": {"bold": True, "bg_color": "#E2EFDA"}},
    )
    assert _headers(active_ws(load_workbook(tmp_xlsx))) == {
        "in_qty": (False, BLUE), "in_price": (True, GREEN), "check": (True, GREEN),
    }


def test_false_overrides_and_none_keeps(tmp_xlsx: str) -> None:
    """False switches a base key off, None leaves it."""
    formats: Any = {"in_qty": {"bold": False}, "in_price": {"bold": None, "bg_color": None}}
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx, header_format={"bold": True, "bg_color": "#DDEBF7"}, header_formats=formats
    )
    headers = _headers(active_ws(load_workbook(tmp_xlsx)))
    assert headers["in_qty"] == (False, BLUE)
    assert headers["in_price"] == (True, BLUE)


def test_a_key_may_rest_on_the_base(tmp_xlsx: str) -> None:
    """A side colour needs a border, which header_format may supply."""
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx,
        header_format={"border": "thin"}, header_formats={"check": {"border_left_color": "#FF0000"}},
    )
    side = active_ws(load_workbook(tmp_xlsx))["C1"].border.left
    assert (side.style, side.color.rgb) == ("thin", "FFFF0000")


def test_constant_memory(tmp_xlsx: str) -> None:
    """The header is formatted while streaming, without a warning."""
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        xlsxturbo.df_to_xlsx(
            _frame(), tmp_xlsx, constant_memory=True,
            header_format={"bold": True}, header_formats={"in_*": {"bg_color": "#DDEBF7"}},
        )
    assert _headers(active_ws(load_workbook(tmp_xlsx))) == {
        "in_qty": (True, BLUE), "in_price": (True, BLUE), "check": (True, None),
    }


def test_cells_still_replaces_a_header(tmp_xlsx: str) -> None:
    """A `cells` entry is written last, with its own format only."""
    xlsxturbo.df_to_xlsx(
        _frame(), tmp_xlsx, header_formats={"in_*": {"bg_color": "#DDEBF7"}},
        cells={"A1": {"value": "Quantity", "format": {"bold": True}}},
    )
    assert _headers(active_ws(load_workbook(tmp_xlsx)))["Quantity"] == (True, None)


def test_each_frame_has_its_own(tmp_xlsx: str) -> None:
    """The keyword is the default, an entry replaces it, and {} switches it off."""
    entries: list[Any] = [
        (_frame(), "S"),
        (_frame(), "S", {"startrow": 5, "header_formats": {"check": {"bg_color": "#E2EFDA"}}}),
        (_frame(), "S", {"startrow": 10, "header_formats": {}}),
    ]
    xlsxturbo.dfs_to_xlsx(entries, tmp_xlsx, header_formats={"in_qty": {"bg_color": "#DDEBF7"}})
    ws = load_workbook(tmp_xlsx)["S"]
    assert [[c[1] for c in _headers(ws, row).values()] for row in (1, 6, 11)] == [
        [BLUE, None, None], [None, None, GREEN], [None, None, None],
    ]


@pytest.mark.parametrize("extra", [{}, {"header": False}, {"constant_memory": True}])
@pytest.mark.parametrize(
    ("formats", "message"),
    [
        ({"nope_*": {"bold": True}}, r"header_formats\['nope_\*'\]: pattern matched no columns"),
        ({"in_*": {"colour": "red"}}, r"header_formats\['in_\*'\].*colour"),
        ({"in_*": {"colour": None}}, r"header_formats\['in_\*'\].*colour"),
        ({"in_*": {"num_format": "0.00"}}, r"header_formats\['in_\*'\].*num_format"),
        ({"in_*": {"shrink": True}}, r"header_formats\['in_\*'\].*shrink"),
    ],
)
def test_refusals(tmp_xlsx: str, formats: Any, message: str, extra: dict[str, Any]) -> None:
    """Wrong entries are refused in every mode; the merged format is what is checked."""
    with pytest.raises(xlsxturbo.ConfigurationError, match=message):
        xlsxturbo.df_to_xlsx(
            _frame(), tmp_xlsx, header_format={"wrap_text": True}, header_formats=formats, **extra
        )


def test_wrong_types(tmp_xlsx: str) -> None:
    """The option and each entry must be dicts, and keys strings."""
    bad: list[Any] = ["bold", {"in_*": "bold"}, {1: {"bold": True}}]
    for value in bad:
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="header_formats"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_xlsx, header_formats=value)


def test_formula_names_match_when_the_columns_are_not_written(tmp_xlsx: str) -> None:
    """An empty frame writes no formula column; the pattern is still a valid one."""
    xlsxturbo.df_to_xlsx(
        _frame().head(0), tmp_xlsx,
        formula_columns={"out": "=A{row}"}, header_formats={"out": {"bold": True}},
    )
    assert list(_headers(active_ws(load_workbook(tmp_xlsx)))) == ["in_qty", "in_price", "check"]
