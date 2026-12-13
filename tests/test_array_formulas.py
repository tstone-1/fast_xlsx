"""Array formula ranges and dynamic array metadata in the saved workbook."""

from __future__ import annotations

import zipfile
from pathlib import Path
from types import MappingProxyType
from typing import Any
from xml.etree import ElementTree as ET

import pandas as pd
import pytest
import xlsxturbo
from xlsxturbo.types import SheetOptions


def _frame() -> pd.DataFrame:
    return pd.DataFrame({"Amount": [2, 4]})


def _cells(path: Path, sheet: int = 1) -> dict[str, ET.Element]:
    with zipfile.ZipFile(path) as book:
        root = ET.fromstring(book.read(f"xl/worksheets/sheet{sheet}.xml"))  # noqa: S314 - test output
    return {cell.attrib["r"]: cell for cell in root.findall(".//{*}c")}


class TestArrayFormulas:
    """Check both entry points, the fixed range and the spill anchor."""

    def test_fixed(self, tmp_path: Path) -> None:
        """Write one formula and cache each result, preserving the closing brace."""
        path = tmp_path / "fixed.xlsx"
        result = xlsxturbo.df_to_xlsx(
            _frame(), path, array_formulas=MappingProxyType({"$c$2:d3": "=A2:A3*{1,2}", "F1": "=SUM(A2:A3*2)"})
        )
        assert result == (3, 1)
        cells = _cells(path)
        assert set(cells) == {"A1", "A2", "A3", "C2", "D2", "C3", "D3", "F1"}
        for address, area, expression in (("C2", "C2:D3", "A2:A3*{1,2}"), ("F1", "F1", "SUM(A2:A3*2)")):
            formula = cells[address].find("{*}f")
            assert formula is not None
            assert formula.attrib == {"t": "array", "ref": area}
            assert formula.text == expression
            assert "cm" not in cells[address].attrib
        for address in ("D2", "C3", "D3"):
            assert cells[address].find("{*}f") is None
            assert cells[address].findtext("{*}v") == "0"
        with zipfile.ZipFile(path) as book:
            assert "xl/metadata.xml" not in book.namelist()

    def test_dynamic(self, tmp_path: Path) -> None:
        """Force dynamic mode for an ordinary expression and check future function prefixes."""
        path = tmp_path / "spill.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, array_formulas={
            "C2": {"formula": "=A2:A3*2", "dynamic": True},
            "E2:E3": {"formula": "=UNIQUE(A2:A3)", "dynamic": True},
        })
        cells = _cells(path)
        assert "C3" not in cells
        for address, area, expression in (("C2", "C2", "A2:A3*2"), ("E2", "E2:E3", "_xlfn.UNIQUE(A2:A3)")):
            assert cells[address].get("cm") == "1"
            formula = cells[address].find("{*}f")
            assert formula is not None
            assert formula.attrib == {"t": "array", "ref": area}
            assert formula.text == expression
        with zipfile.ZipFile(path) as book:
            assert b"dynamicArrayProperties" in book.read("xl/metadata.xml")
            assert b"sheetMetadata" in book.read("xl/_rels/workbook.xml.rels")
            assert b"/xl/metadata.xml" in book.read("[Content_Types].xml")

    def test_multiple_frames(self, tmp_path: Path) -> None:
        """A keyword applies once per sheet and a later frame can supply its own range."""
        path = tmp_path / "frames.xlsx"
        xlsxturbo.dfs_to_xlsx([
            (_frame(), "Data"), (_frame(), "Off", {"array_formulas": {}}),
            (_frame(), "data", {"startrow": 4, "array_formulas": {"D6": "=SUM(A6:A7)"}}),
        ], path, array_formulas={"B2": "=SUM(A2:A3)"})
        cells = _cells(path)
        assert cells["B2"].findtext("{*}f") == "SUM(A2:A3)"
        assert cells["D6"].findtext("{*}f") == "SUM(A6:A7)"
        assert "B2" not in _cells(path, 2)

    def test_streaming(self, tmp_path: Path) -> None:
        """Streaming skips array writes and names the option."""
        path = tmp_path / "stream.xlsx"
        with pytest.warns(RuntimeWarning, match="array_formulas"):
            xlsxturbo.df_to_xlsx(_frame(), path, constant_memory=True, array_formulas={"B2": "=SUM(A2:A3)"})
        assert "B2" not in _cells(path)

    @pytest.mark.parametrize("rules", [
        {"C2": "A2:A3"}, {"C2": "= "}, {"C2": "{=A2:A3}"}, {"C2": "=1\x00"},
        {"C2": "=" + "1" * 8192}, {"XFE1": "=1"}, {"A1048577": "=1"}, {"C3:B2": "=1"},
        {"C2": {"formula": "=1", "typo": True}}, {"C2:D3": "=1", "D3:E4": "=2"},
        {"C2": "=1", "$c$2": "=2"}, {"B1:C524289": "=1"},
    ])
    def test_invalid(self, tmp_path: Path, rules: Any) -> None:
        """Invalid options fail before replacing the output."""
        path = tmp_path / "invalid.xlsx"
        path.write_bytes(b"existing")
        with pytest.raises(xlsxturbo.ConfigurationError, match="array_formulas"):
            xlsxturbo.df_to_xlsx(_frame(), path, array_formulas=rules)
        assert path.read_bytes() == b"existing"

    @pytest.mark.parametrize("rules", [[1], {2: "=1"}, {"C2": 1}, {"C2": {"formula": "=1", "dynamic": 1}}])
    def test_invalid_type(self, tmp_path: Path, rules: Any) -> None:
        """Nested type errors stay in the package hierarchy."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="array_formulas"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", array_formulas=rules)

    @pytest.mark.parametrize(("address", "options"), [
        ("A2:B3", {}), ("B2", {"formula_columns": {"Twice": "=A{row}*2"}}),
        ("A1", {"table_style": "Medium9"}),
        ("A4", {"table_style": "Medium9", "table_options": {"total_row": True}}),
        ("C2:D4", {"cells": {"D3": "x"}}), ("C2:D4", {"merged_ranges": [("B3:C3", "x")]}),
        ("C2:D4", {"hyperlinks": [("D4", "https://example.com")]}),
        ("C2:D4", {"pivot_tables": {"D4": {"rows": ["Amount"]}}}),
    ])
    def test_collision(self, tmp_path: Path, address: str, options: Any) -> None:
        """An array cannot replace data or share cells with other writers."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="array_formulas"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", array_formulas={address: "=1"}, **options)

    @pytest.mark.parametrize("later", [
        {"startrow": 6, "cells": {"C3": 3}}, {"startrow": 6, "array_formulas": {"C3": "=2"}},
    ])
    def test_cross_entry_collision(self, tmp_path: Path, later: SheetOptions) -> None:
        """A later entry on the same sheet cannot overwrite part of the array."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"array_formulas.*overlap"):
            xlsxturbo.dfs_to_xlsx([
                (_frame(), "A", {"array_formulas": {"B2:D4": "=1"}}),
                (_frame(), "a", later),
            ], tmp_path / "bad.xlsx")

    def test_later_frame_data(self, tmp_path: Path) -> None:
        """A keyword cannot reserve a range occupied by a later frame."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"array_formulas.*overlaps the frame"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "Data"), (_frame(), "Data", {"startrow": 5})],
                tmp_path / "later.xlsx", array_formulas={"A5:B7": "=1"},
            )

    def test_per_sheet_limit(self, tmp_path: Path) -> None:
        """The output budget covers all entries for the sheet and includes rectangle ends."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"array_formulas.*1048576"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A", {"array_formulas": {"B1:C524288": "=1"}}),
                 (_frame(), "A", {"startrow": 5, "array_formulas": {"D2": "=1"}})],
                tmp_path / "large.xlsx",
            )

    def test_dynamic_function_detection(self, tmp_path: Path) -> None:
        """The writer detects a dynamic function even without an explicit flag."""
        path = tmp_path / "automatic.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, array_formulas={"D2": "=UNIQUE(A2:A3)"})
        cell = _cells(path)["D2"]
        assert cell.get("cm") == "1"
        assert cell.findtext("{*}f") == "_xlfn.UNIQUE(A2:A3)"
