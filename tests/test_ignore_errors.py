"""Check Excel warning suppression in the saved sheet, including streaming exports."""

from __future__ import annotations

import zipfile
from pathlib import Path
from types import MappingProxyType
from typing import Any, get_args
from xml.etree import ElementTree as ET

import pandas as pd
import pytest
import xlsxturbo

RULES = {
    "number_stored_as_text": "numberStoredAsText",
    "formula_error": "evalError",
    "formula_differs": "formula",
    "formula_refers_to_empty_cells": "emptyCellReference",
    "formula_omits_cells": "formulaRange",
    "data_validation_error": "listDataValidation",
    "two_digit_text_year": "twoDigitTextYear",
    "unlocked_cells_with_formula": "unlockedFormula",
    "inconsistent_column_formula": "calculatedColumn",
}


def _sheet(path: Path, index: int = 1) -> ET.Element:
    with zipfile.ZipFile(path) as workbook:
        return ET.fromstring(workbook.read(f"xl/worksheets/sheet{index}.xml"))  # noqa: S314 - local test output


def _frame() -> pd.DataFrame:
    return pd.DataFrame({"ID": ["001", "002"]})


class TestIgnoreErrors:
    """The rule applies to an absolute worksheet range without changing the cells."""

    @pytest.mark.parametrize("stream", [False, True])
    def test_rules(self, tmp_path: Path, stream: bool) -> None:
        """Every rule reaches the expected cells and the control has no suppression."""
        path = tmp_path / "ids.xlsx"
        rules: dict[str, Any] = {f"B{i}": name for i, name in enumerate(RULES, 1)}
        rules["$a$2:a3"] = "number_stored_as_text"
        xlsxturbo.df_to_xlsx(_frame(), path, ignore_errors=MappingProxyType(rules), constant_memory=stream)
        sheet = _sheet(path)
        written = sheet.findall(".//{*}ignoredError")
        assert len(written) == len(RULES)
        for i, flag in enumerate(RULES.values(), 1):
            area = "B1 A2:A3" if i == 1 else f"B{i}"
            assert {"sqref": area, flag: "1"} in [node.attrib for node in written]
        control = tmp_path / "control.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), control, constant_memory=stream)
        baseline = _sheet(control)
        assert baseline.find("{*}ignoredErrors") is None
        data = sheet.find("{*}sheetData")
        original = baseline.find("{*}sheetData")
        assert data is not None
        assert original is not None
        assert ET.tostring(data) == ET.tostring(original)

    def test_disjoint_intervals(self, tmp_path: Path) -> None:
        """A new range can fill a gap between active ranges or follow one immediately."""
        path = tmp_path / "adjacent.xlsx"
        xlsxturbo.df_to_xlsx(_frame(), path, ignore_errors={
            "F1:G5": "formula_error", "A1:B5": "formula_error",
            "C2:E3": "formula_error", "C4:E5": "formula_error",
        })
        assert [node.attrib for node in _sheet(path).findall(".//{*}ignoredError")] == [
            {"sqref": "F1:G5 A1:B5 C2:E3 C4:E5", "evalError": "1"}
        ]

    def test_literal(self) -> None:
        """The runtime type exposes exactly the tested choices."""
        from xlsxturbo.types import IgnoreError

        assert set(get_args(IgnoreError)) == set(RULES)

    def test_sheet_overrides(self, tmp_path: Path) -> None:
        """Apply once per sheet, allow disabling the default and replacing it on a sheet."""
        path = tmp_path / "sheets.xlsx"
        xlsxturbo.dfs_to_xlsx(
            [(_frame(), "A"), (_frame(), "A", {"startrow": 4}),
             (_frame(), "B", {"ignore_errors": {}}),
             (_frame(), "C", {"ignore_errors": {"XFD1048576": "formula_error"}})],
            path, ignore_errors={"A2:A7": "number_stored_as_text"},
        )
        assert [node.attrib for node in _sheet(path).findall(".//{*}ignoredError")] == [
            {"sqref": "A2:A7", "numberStoredAsText": "1"}
        ]
        assert _sheet(path, 2).find("{*}ignoredErrors") is None
        assert [node.attrib for node in _sheet(path, 3).findall(".//{*}ignoredError")] == [
            {"sqref": "XFD1048576", "evalError": "1"}
        ]

    def test_later_frame(self, tmp_path: Path) -> None:
        """A later frame cannot silently replace the first entry's rules."""
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"ignore_errors.*whole sheet"):
            xlsxturbo.dfs_to_xlsx(
                [(_frame(), "A"), (_frame(), "A", {"startrow": 4, "ignore_errors": {"B5": "formula_error"}})],
                tmp_path / "later.xlsx",
            )

    @pytest.mark.parametrize("area", ["A0", "XFE1", "A1048577", "B2:A1", "Sheet1!A1", "A:B", ""])
    def test_bad_reference(self, tmp_path: Path, area: str) -> None:
        """Reject malformed, reversed and out-of-grid addresses."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="ignore_errors"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", ignore_errors={area: "formula_error"})

    @pytest.mark.parametrize(("a", "b"), [
        ("A1", "$a$1"), ("A1:C3", "C3:D5"), ("B2", "A1:C3"), ("B1:B5", "A2:C2"), ("A1:XFD1048576", "XFD1048576"),
    ])
    def test_overlap(self, tmp_path: Path, a: str, b: str) -> None:
        """Even a shared corner or an equivalent spelling conflicts."""
        path = tmp_path / "overlap.xlsx"
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"ignore_errors.*overlap") as exc:
            xlsxturbo.df_to_xlsx(_frame(), path, ignore_errors={a: "formula_error", b: "formula_differs"})
        assert a in str(exc.value)
        assert b in str(exc.value)
        assert not path.exists()

    @pytest.mark.parametrize("value", [[], {3: "formula_error"}, {"A1": 1}])
    def test_types(self, tmp_path: Path, value: Any) -> None:
        """Type errors stay in the package hierarchy."""
        with pytest.raises(xlsxturbo.ConfigurationTypeError, match="ignore_errors"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", ignore_errors=value)

    def test_unknown(self, tmp_path: Path) -> None:
        """Name the invalid rule and a valid alternative."""
        invalid: Any = {"A1": "numeric"}
        with pytest.raises(xlsxturbo.ConfigurationError, match=r"ignore_errors.*A1.*numeric.*number_stored_as_text"):
            xlsxturbo.df_to_xlsx(_frame(), tmp_path / "bad.xlsx", ignore_errors=invalid)
