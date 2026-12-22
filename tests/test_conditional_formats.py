"""Tests for conditional formatting features (color scales, data bars, icon sets, cell rules)."""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from typing import TYPE_CHECKING, Any, ClassVar

import pandas as pd
import polars as pl
import pytest
import xlsxturbo

from tests.helpers import active_ws, load_workbook

if TYPE_CHECKING:
    from xlsxturbo.types import ConditionalFormat


class TestConditionalFormatting:
    """Tests for conditional formatting feature (v0.8.0)."""

    @pytest.mark.parametrize("value", [float("nan"), float("inf"), -float("inf")])
    @pytest.mark.parametrize("field", ["value", "min_value", "max_value"])
    def test_numeric_thresholds_require_finite_values(self, tmp_xlsx: str, field: str, value: float) -> None:
        """Non-finite thresholds must not become formula identifiers."""
        rule: ConditionalFormat
        if field == "value":
            rule = {"type": "cell", "criteria": "greater_than", "value": value}
        else:
            rule = {"type": "cell", "criteria": "between", "min_value": 0, "max_value": 1}
            if field == "min_value":
                rule["min_value"] = value
            else:
                rule["max_value"] = value
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"conditional_formats\['a'\].*{field}.*finite"):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [0, 1]}), tmp_xlsx, conditional_formats={"a": rule})

    @pytest.mark.parametrize(("value", "expected"), [
        (0, "0"), (1, "1"), ("OPEN", '"OPEN"'), ('"OPEN"', '"""OPEN"""'),
        ('a"b', '"a""b"'), ("", '""'),
    ])
    def test_finite_and_string_comparisons_keep_their_formulas(
        self, tmp_xlsx: str, value: int | str, expected: str,
    ) -> None:
        """Excel must distinguish literal quotes and empty strings from formula syntax."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"a": ["OPEN", '"OPEN"']}), tmp_xlsx,
            conditional_formats={"a": {"type": "cell", "criteria": "equal_to", "value": value}},
        )
        ws = active_ws(load_workbook(tmp_xlsx))
        rules = list(ws.conditional_formatting)
        assert ws.conditional_formatting[rules[0]][0].formula == [expected]

    def test_2_color_scale(self, tmp_xlsx: str) -> None:
        """Verify 2-color scale conditional format."""
        df = pd.DataFrame({"Score": [10, 50, 90]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            conditional_formats={
                "Score": {"type": "2_color_scale", "min_color": "#FF0000", "max_color": "#00FF00"}
            },
        )
        with zipfile.ZipFile(tmp_xlsx) as zf:
            xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8").upper()
            # Assert it's actually a color scale with both configured colors.
            assert "<COLORSCALE>" in xml
            assert "FF0000" in xml
            assert "00FF00" in xml

    def test_3_color_scale(self, tmp_xlsx: str) -> None:
        """Verify 3-color scale conditional format."""
        df = pd.DataFrame({"Value": [1, 5, 10]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            conditional_formats={
                "Value": {
                    "type": "3_color_scale",
                    "min_color": "#F8696B",
                    "mid_color": "#FFEB84",
                    "max_color": "#63BE7B",
                }
            },
        )
        with zipfile.ZipFile(tmp_xlsx) as zf:
            xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8").upper()
            assert "<COLORSCALE>" in xml
            # All three configured colors must be present.
            assert "F8696B" in xml
            assert "FFEB84" in xml
            assert "63BE7B" in xml

    def test_data_bar(self, tmp_xlsx: str) -> None:
        """Verify data bar conditional format."""
        df = pd.DataFrame({"Progress": [25, 50, 75, 100]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            conditional_formats={
                "Progress": {"type": "data_bar", "bar_color": "#638EC6"}
            },
        )
        with zipfile.ZipFile(tmp_xlsx) as zf:
            xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8").upper()
            # Assert it's a data bar with the configured bar color.
            assert "DATABAR" in xml
            assert "638EC6" in xml

    def test_icon_set(self, tmp_xlsx: str) -> None:
        """Verify icon set conditional format."""
        df = pd.DataFrame({"Status": [1, 2, 3]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            conditional_formats={
                "Status": {"type": "icon_set", "icon_type": "3_traffic_lights"}
            },
        )
        with zipfile.ZipFile(tmp_xlsx) as zf:
            xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            # Assert it's an iconSet rule with three thresholds (a 3-icon set).
            # Excel omits the iconSet type attr for the default 3-traffic-lights,
            # so verify the structure rather than the (absent) type string.
            assert 'type="iconSet"' in xml
            assert xml.count("<cfvo ") == 3

    def test_2_color_scale_unknown_key_raises(self, tmp_xlsx: str) -> None:
        """A typo'd key ('min_colour') is rejected with the valid keys for the resolved type."""
        df = pd.DataFrame({"Score": [10, 50, 90]})
        with pytest.raises(ValueError, match="unknown option 'min_colour'"):
            # Intentionally invalid: 'min_colour' is a typo for 'min_color'.
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                conditional_formats={
                    "Score": {"type": "2_color_scale", "min_colour": "#FF0000", "max_color": "#00FF00"}  # type: ignore[typeddict-unknown-key]
                },
            )

    def test_data_bar_wrong_family_key_raises(self, tmp_xlsx: str) -> None:
        """A key valid for another type ('min_color' belongs to color scales) is rejected on data_bar."""
        df = pd.DataFrame({"Progress": [25, 50, 75]})
        with pytest.raises(ValueError, match="unknown option 'min_color'"):
            # Intentionally invalid: 'min_color' is a color-scale key, not a data_bar key.
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                conditional_formats={
                    "Progress": {"type": "data_bar", "min_color": "#638EC6"}  # type: ignore[typeddict-unknown-key]
                },
            )

    def test_conditional_format_with_pattern(self, tmp_xlsx: str) -> None:
        """Verify conditional format with wildcard column pattern."""
        df = pd.DataFrame({"score_a": [80], "score_b": [60], "name": ["Alice"]})
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            conditional_formats={
                "score_*": {"type": "2_color_scale", "min_color": "#FF0000", "max_color": "#00FF00"}
            },
        )
        # One range per matched column, and nothing on the unmatched one.
        assert _ranges(tmp_xlsx) == {"A2": ["colorScale"], "B2": ["colorScale"]}

    def test_conditional_format_pattern_must_match(self, tmp_xlsx: str) -> None:
        """Conditional-format patterns that match no columns raise an error."""
        df = pd.DataFrame({"Score": [10]})
        with pytest.raises(
            ValueError,
            match=r"conditional_formats.*Missing.*matched no columns",
        ):
            xlsxturbo.df_to_xlsx(
                df,
                tmp_xlsx,
                conditional_formats={"Missing": {"type": "data_bar"}},
            )


def _ranges(path: str) -> dict[str, list[str]]:
    """Map each conditional-format range of the active sheet to its rule types, in order."""
    wb = load_workbook(path)
    try:
        return {
            str(cf.sqref): [rule.type for rule in cf.rules]
            for cf in active_ws(wb).conditional_formatting
        }
    finally:
        wb.close()


def _rules(path: str) -> list[Any]:
    """Every conditional-format rule of the active sheet, in range order."""
    wb = load_workbook(path)
    try:
        return [rule for cf in active_ws(wb).conditional_formatting for rule in cf.rules]
    finally:
        wb.close()


def _cfvos(path: str) -> list[str]:
    """Every ``<cfvo>`` and Excel 2010 ``<x14:cfvo>`` element of sheet 1, in order."""
    with zipfile.ZipFile(path) as zf:
        xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    return re.findall(r"<(?:x14:)?cfvo[^>]*>(?:<xm:f>[^<]*</xm:f>)?", xml)


class TestFixedScale:
    """``min_value``/``max_value`` give colour scales and data bars a fixed scale (issue #67)."""

    def test_data_bar_fixed_scale(self, tmp_xlsx: str) -> None:
        """Both bounds land in the rule and in the Excel 2010 extension Excel draws from."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"share": [0.1, 0.4]}),
            tmp_xlsx,
            conditional_formats={"share": {"type": "data_bar", "min_value": 0, "max_value": 1}},
        )
        assert _cfvos(tmp_xlsx) == [
            '<cfvo type="num" val="0"/>',
            '<cfvo type="num" val="1"/>',
            '<x14:cfvo type="num"><xm:f>0</xm:f>',
            '<x14:cfvo type="num"><xm:f>1</xm:f>',
        ]

    def test_2_color_scale_fixed_scale(self, tmp_xlsx: str) -> None:
        """A 2-colour scale takes the same pair."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"share": [0.1, 0.4]}),
            tmp_xlsx,
            conditional_formats={"share": {"type": "2_color_scale", "min_value": 0, "max_value": 0.5}},
        )
        assert _cfvos(tmp_xlsx) == ['<cfvo type="num" val="0"/>', '<cfvo type="num" val="0.5"/>']

    def test_3_color_scale_one_bound_keeps_the_other_defaults(self, tmp_xlsx: str) -> None:
        """Setting only ``max_value`` leaves the lowest value and the 50th percentile in place."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"n": [1, 2]}),
            tmp_xlsx,
            conditional_formats={"n": {"type": "3_color_scale", "max_value": 5}},
        )
        assert _cfvos(tmp_xlsx) == [
            '<cfvo type="min" val="0"/>',
            '<cfvo type="percentile" val="50"/>',
            '<cfvo type="num" val="5"/>',
        ]

    def test_without_bounds_the_data_bar_scales_automatically(self, tmp_xlsx: str) -> None:
        """No bounds given: the rule keeps Excel's automatic minimum and maximum."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"share": [0.1, 0.4]}),
            tmp_xlsx,
            conditional_formats={"share": {"type": "data_bar"}},
        )
        assert _cfvos(tmp_xlsx)[:2] == ['<cfvo type="min"/>', '<cfvo type="max"/>']

    def test_3_color_scale_fixed_scale_both_bounds(self, tmp_xlsx: str) -> None:
        """Both bounds replace the lowest and highest value; the midpoint stays the 50th percentile."""
        xlsxturbo.df_to_xlsx(
            pd.DataFrame({"n": [1, 2]}),
            tmp_xlsx,
            conditional_formats={"n": {"type": "3_color_scale", "min_value": 0, "max_value": 5}},
        )
        assert _cfvos(tmp_xlsx) == [
            '<cfvo type="num" val="0"/>',
            '<cfvo type="percentile" val="50"/>',
            '<cfvo type="num" val="5"/>',
        ]

    @pytest.mark.parametrize("cf_type", ["data_bar", "2_color_scale", "3_color_scale"])
    @pytest.mark.parametrize("field", ["min_value", "max_value"])
    @pytest.mark.parametrize("bad", [float("nan"), float("inf"), True, "1"])
    def test_a_bound_must_be_a_finite_number(self, tmp_xlsx: str, cf_type: str, field: str, bad: object) -> None:
        """NaN, infinity, a bool and a string are refused with the option named, for either bound."""
        rule: Any = {"type": cf_type, field: bad}
        with pytest.raises(xlsxturbo.ConfigurationError, match=rf"conditional_formats\['a'\]: '{field}'"):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [0, 1]}), tmp_xlsx, conditional_formats={"a": rule})

    @pytest.mark.parametrize("cf_type", ["data_bar", "2_color_scale", "3_color_scale"])
    def test_a_reversed_scale_is_refused(self, tmp_xlsx: str, cf_type: str) -> None:
        """``min_value`` above ``max_value`` is a swapped pair, refused with both keys named."""
        rule: Any = {"type": cf_type, "min_value": 10, "max_value": 0}
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=r"conditional_formats\['a'\]: 'min_value' \(10\) must not be greater than 'max_value' \(0\)",
        ):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [0, 1]}), tmp_xlsx, conditional_formats={"a": rule})

    @pytest.mark.parametrize("cf_type", ["data_bar", "2_color_scale", "3_color_scale"])
    def test_equal_bounds_are_accepted(self, tmp_xlsx: str, cf_type: str) -> None:
        """A scale whose two bounds are equal is written as given (Excel opens it)."""
        rule: Any = {"type": cf_type, "min_value": 1, "max_value": 1}
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [0, 1]}), tmp_xlsx, conditional_formats={"a": rule})
        num_cfvos = [c for c in _cfvos(tmp_xlsx) if c.startswith("<cfvo") and 'type="num"' in c]
        assert num_cfvos == ['<cfvo type="num" val="1"/>', '<cfvo type="num" val="1"/>']

    def test_icon_set_still_refuses_the_bounds(self, tmp_xlsx: str) -> None:
        """The pair is not accepted where nothing would use it."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="unknown option 'min_value'"):
            xlsxturbo.df_to_xlsx(
                pd.DataFrame({"a": [0, 1]}),
                tmp_xlsx,
                conditional_formats={"a": {"type": "icon_set", "min_value": 0}},
            )


class TestCellConditionalFormat:
    """Tests for rule-based conditional formatting (v0.12.0)."""

    @pytest.mark.parametrize(
        ("criteria", "extra", "expected_type", "expected_operator", "expected_formula"),
        [
            pytest.param("equal_to", {"value": "ERROR"}, "cellIs", "equal", ['"ERROR"'], id="equal_to_string"),
            pytest.param("equal_to", {"value": 70}, "cellIs", "equal", ["70"], id="equal_to_number"),
            pytest.param("not_equal_to", {"value": "ok"}, "cellIs", "notEqual", ['"ok"'], id="not_equal_to"),
            pytest.param("greater_than", {"value": 70}, "cellIs", "greaterThan", ["70"], id="greater_than"),
            pytest.param(
                "greater_than_or_equal_to",
                {"value": 75},
                "cellIs",
                "greaterThanOrEqual",
                ["75"],
                id="greater_than_or_equal_to",
            ),
            pytest.param("less_than", {"value": 15}, "cellIs", "lessThan", ["15"], id="less_than"),
            pytest.param(
                "less_than_or_equal_to",
                {"value": 5},
                "cellIs",
                "lessThanOrEqual",
                ["5"],
                id="less_than_or_equal_to",
            ),
            pytest.param(
                "between",
                {"min_value": 20, "max_value": 40},
                "cellIs",
                "between",
                ["20", "40"],
                id="between",
            ),
            pytest.param(
                "not_between",
                {"min_value": 3, "max_value": 12},
                "cellIs",
                "notBetween",
                ["3", "12"],
                id="not_between",
            ),
            pytest.param(
                "containing",
                {"value": "error"},
                "containsText",
                "containsText",
                ['NOT(ISERROR(SEARCH("error",A2)))'],
                id="containing",
            ),
            pytest.param(
                "not_containing",
                {"value": "hello"},
                "notContainsText",
                "notContains",
                ['ISERROR(SEARCH("hello",A2))'],
                id="not_containing",
            ),
            pytest.param(
                "begins_with",
                {"value": "ERR"},
                "beginsWith",
                "beginsWith",
                ['LEFT(A2,3)="ERR"'],
                id="begins_with",
            ),
            pytest.param(
                "ends_with",
                {"value": ".pdf"},
                "endsWith",
                "endsWith",
                ['RIGHT(A2,4)=".pdf"'],
                id="ends_with",
            ),
            pytest.param("blanks", {}, "containsBlanks", None, ["LEN(TRIM(A2))=0"], id="blanks"),
            pytest.param("no_blanks", {}, "notContainsBlanks", None, ["LEN(TRIM(A2))>0"], id="no_blanks"),
        ],
    )
    def test_cell_criteria_content(
        self,
        tmp_xlsx: str,
        criteria: str,
        extra: dict[str, str | int | float],
        expected_type: str,
        expected_operator: str | None,
        expected_formula: list[str],
    ) -> None:
        """Verify every 'cell' criteria produces the documented openpyxl rule type/operator/formula.

        Replaces a set of prior existence-only smoke tests (one per criteria)
        with a single content-verified parametrization, so a regression in the
        underlying rule mapping (src/apply/conditional_formats.rs) is caught
        instead of only "the file was written".
        """
        df = pd.DataFrame({"A": ["ok", "fail", None, 5, 10]})
        config: ConditionalFormat = {"type": "cell", "criteria": criteria, **extra}  # type: ignore[typeddict-item]
        xlsxturbo.df_to_xlsx(
            df,
            tmp_xlsx,
            conditional_formats={"A": config},
        )
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cf_rules = ws.conditional_formatting
        rule = next(iter(cf_rules)).rules[0]
        assert rule.type == expected_type
        assert rule.operator == expected_operator
        assert rule.formula == expected_formula
        wb.close()

    def test_cell_multiple_rules_list(self, tmp_xlsx: str) -> None:
        """Verify multiple rules on one column via list."""
        df = pd.DataFrame({"severity": ["HIGH", "MEDIUM", "LOW", "HIGH"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "severity": [
                {"type": "cell", "criteria": "equal_to", "value": "HIGH",
                 "format": {"bg_color": "#FF0000"}},
                {"type": "cell", "criteria": "equal_to", "value": "MEDIUM",
                 "format": {"bg_color": "#FFA500"}},
                {"type": "cell", "criteria": "equal_to", "value": "LOW",
                 "format": {"bg_color": "#FFFF00"}},
            ]
        })
        # All three rules on the one range, in the order given.
        assert _ranges(tmp_xlsx) == {"A2:A5": ["cellIs", "cellIs", "cellIs"]}
        assert [rule.formula for rule in _rules(tmp_xlsx)] == [['"HIGH"'], ['"MEDIUM"'], ['"LOW"']]

    def test_backward_compat_single_dict(self, tmp_xlsx: str) -> None:
        """Verify existing single-dict format still works (backward compat)."""
        df = pd.DataFrame({"score": [10, 50, 90]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "score": {"type": "2_color_scale", "min_color": "#FF0000", "max_color": "#00FF00"}
        })
        (rule,) = _rules(tmp_xlsx)
        assert rule.type == "colorScale"
        assert [c.rgb for c in rule.colorScale.color] == ["FFFF0000", "FF00FF00"]

    def test_cell_with_pattern_matching(self, tmp_xlsx: str) -> None:
        """Verify cell conditional format works with wildcard patterns."""
        df = pd.DataFrame({"score_a": [50], "score_b": [80], "name": ["x"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "score_*": {
                "type": "cell",
                "criteria": "greater_than",
                "value": 60,
                "format": {"bold": True}
            }
        })
        assert _ranges(tmp_xlsx) == {"A2": ["cellIs"], "B2": ["cellIs"]}
        rules = _rules(tmp_xlsx)
        assert [(r.operator, r.formula) for r in rules] == [("greaterThan", ["60"])] * 2
        assert all(r.dxf.font.b for r in rules)

    def test_cell_format_with_border(self, tmp_xlsx: str) -> None:
        """Verify cell conditional format can include border styling."""
        df = pd.DataFrame({"val": [1, 2, 3]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "val": {
                "type": "cell",
                "criteria": "equal_to",
                "value": 2,
                "format": {"bg_color": "#FFFF00", "border": "thin"}
            }
        })
        (rule,) = _rules(tmp_xlsx)
        assert rule.formula == ["2"]
        border = rule.dxf.border
        assert [border.left.style, border.right.style, border.top.style, border.bottom.style] == ["thin"] * 4

    def test_invalid_criteria_raises(self, tmp_xlsx: str) -> None:
        """Verify invalid criteria raises ValueError."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="Unknown criteria"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
                "A": {"type": "cell", "criteria": "invalid", "value": 1,
                       "format": {"bold": True}}
            })

    def test_missing_criteria_raises(self, tmp_xlsx: str) -> None:
        """Verify missing criteria key raises ValueError."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="requires 'criteria'"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
                "A": {"type": "cell", "value": 1, "format": {"bold": True}}
            })

    def test_cell_with_polars(self, tmp_xlsx: str) -> None:
        """Verify cell conditional format works with polars."""
        df = pl.DataFrame({"score": [50, 75, 100]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "score": {
                "type": "cell",
                "criteria": "greater_than_or_equal_to",
                "value": 75,
                "format": {"bg_color": "#00FF00"}
            }
        })
        assert _ranges(tmp_xlsx) == {"A2:A4": ["cellIs"]}
        (rule,) = _rules(tmp_xlsx)
        assert (rule.operator, rule.formula) == ("greaterThanOrEqual", ["75"])

    def test_cell_without_format_key(self, tmp_xlsx: str) -> None:
        """Verify cell rule without format key still works (no styling applied)."""
        df = pd.DataFrame({"A": [1, 2, 3]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "A": {"type": "cell", "criteria": "greater_than", "value": 1}
        })
        (rule,) = _rules(tmp_xlsx)
        assert (rule.operator, rule.formula) == ("greaterThan", ["1"])
        assert rule.dxfId is None

    @pytest.mark.parametrize("value", [True, False])
    def test_a_bool_value_is_refused(self, tmp_xlsx: str, value: bool) -> None:
        """``value=True`` is not the number 1, as ``min_value=True`` is not."""
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=r"conditional_formats\['A'\]: 'value' must be a string or number, got bool",
        ):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"A": [1]}), tmp_xlsx, conditional_formats={
                "A": {"type": "cell", "criteria": "equal_to", "value": value}
            })

    def test_a_value_of_another_type_names_it(self, tmp_xlsx: str) -> None:
        """The refusal names the type it got, as the ``OptionMap`` accessors do."""
        bad: Any = {"type": "cell", "criteria": "equal_to", "value": [1]}
        with pytest.raises(
            xlsxturbo.ConfigurationError,
            match=r"conditional_formats\['A'\]: 'value' must be a string or number, got list",
        ):
            xlsxturbo.df_to_xlsx(pd.DataFrame({"A": [1]}), tmp_xlsx, conditional_formats={"A": bad})

    def test_cell_missing_value_raises(self, tmp_xlsx: str) -> None:
        """Verify missing value key for value-requiring criteria raises ValueError."""
        df = pd.DataFrame({"A": [1]})
        with pytest.raises(ValueError, match="missing 'value'"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
                "A": {"type": "cell", "criteria": "greater_than",
                       "format": {"bold": True}}
            })

    def test_cell_numeric_comparison_correct(self, tmp_xlsx: str) -> None:
        """Verify numeric values produce numeric (not string) comparisons in Excel."""
        df = pd.DataFrame({"score": [8, 50, 70, 100]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "score": {
                "type": "cell",
                "criteria": "greater_than",
                "value": 70,
                "format": {"bg_color": "#00FF00"}
            }
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cf_rules = ws.conditional_formatting
        assert len(list(cf_rules)) > 0
        rule = next(iter(cf_rules))
        cf = rule.rules[0]
        assert cf.type == "cellIs"
        assert cf.operator == "greaterThan"
        assert cf.formula == ['70']
        wb.close()

    def test_cell_string_comparison_correct(self, tmp_xlsx: str) -> None:
        """Verify string values produce string comparisons in Excel."""
        df = pd.DataFrame({"status": ["OK", "ERROR", "OK"]})
        xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={
            "status": {
                "type": "cell",
                "criteria": "equal_to",
                "value": "ERROR",
                "format": {"bg_color": "#FF0000"}
            }
        })
        wb = load_workbook(tmp_xlsx)
        ws = active_ws(wb)
        cf_rules = ws.conditional_formatting
        assert len(list(cf_rules)) > 0
        rule = next(iter(cf_rules))
        cf = rule.rules[0]
        assert cf.type == "cellIs"
        assert cf.operator == "equal"
        assert cf.formula == ['"ERROR"']
        wb.close()

    def test_invalid_list_item_raises(self, tmp_xlsx: str) -> None:
        """Verify non-dict item in conditional format list raises TypeError."""
        df = pd.DataFrame({"A": [1]})
        invalid_formats = {
            "A": [{"type": "cell", "criteria": "equal_to", "value": 1, "format": {"bold": True}}, "not_a_dict"],
        }
        with pytest.raises(TypeError, match=r"list item .* must be a dict"):
            xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats=invalid_formats)  # type: ignore[arg-type]


class TestEmptyFrame:
    """A frame without data rows still has its configs checked; only the write is skipped."""

    @staticmethod
    def _empty() -> pd.DataFrame:
        return pd.DataFrame({"a": pd.Series([], dtype="int64")})

    def test_an_unknown_type_is_refused(self, tmp_xlsx: str) -> None:
        """A typo fails on the empty day, not first on the day with data."""
        bad: Any = {"type": "bogus"}
        with pytest.raises(
            xlsxturbo.ConfigurationError, match=r"conditional_formats\['a'\].*Unknown conditional format type 'bogus'",
        ):
            xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, conditional_formats={"a": bad})

    def test_an_unknown_key_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown-key rejection runs without rows."""
        bad: Any = {"type": "data_bar", "zzz": 1}
        with pytest.raises(xlsxturbo.ConfigurationError, match="unknown option 'zzz'"):
            xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, conditional_formats={"a": bad})

    def test_a_bad_value_is_refused(self, tmp_xlsx: str) -> None:
        """Value checks run without rows."""
        with pytest.raises(xlsxturbo.ConfigurationError, match="'max_value' must be a finite number"):
            xlsxturbo.df_to_xlsx(
                self._empty(), tmp_xlsx,
                conditional_formats={"a": {"type": "data_bar", "max_value": float("nan")}},
            )

    def test_a_pattern_must_still_match_a_column(self, tmp_xlsx: str) -> None:
        """An empty frame still has columns, so a pattern matching none of them is a typo."""
        with pytest.raises(
            xlsxturbo.ConfigurationError, match=r"conditional_formats\['nosuch'\]: pattern matched no columns",
        ):
            xlsxturbo.df_to_xlsx(self._empty(), tmp_xlsx, conditional_formats={"nosuch": {"type": "data_bar"}})

    def test_a_valid_config_writes_nothing(self, tmp_xlsx: str) -> None:
        """A valid config on the empty frame exports, and no rule is written."""
        xlsxturbo.df_to_xlsx(
            self._empty(), tmp_xlsx,
            conditional_formats={"a": [{"type": "data_bar"}, {"type": "cell", "criteria": "equal_to", "value": 1}]},
        )
        assert _ranges(tmp_xlsx) == {}


def _sheet_xml(path: str) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read("xl/worksheets/sheet1.xml").decode("utf-8")


def _cf_rules(path: str) -> list[str]:
    """Each main ``<cfRule>`` element of the first sheet, in file order."""
    # The main part only: the Excel 2010 rules follow the page margins.
    xml = _sheet_xml(path).split("<pageMargins")[0]
    return re.findall(r"<cfRule [^>]*?(?:/>|>.*?</cfRule>)", xml, re.DOTALL)


def _one_rule(tmp_xlsx: str, config: Any, values: list[Any] | None = None) -> str:
    df = pd.DataFrame({"a": values if values is not None else [1, -2, 3]})
    xlsxturbo.df_to_xlsx(df, tmp_xlsx, conditional_formats={"a": config})
    rules = _cf_rules(tmp_xlsx)
    assert len(rules) == 1, rules
    return rules[0]


def _cf_refused(tmp_xlsx: str, config: Any, pattern: str) -> None:
    with pytest.raises(xlsxturbo.ConfigurationError, match=rf"conditional_formats\['a'\].*{pattern}"):
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1, 2]}), tmp_xlsx, conditional_formats={"a": config})


class TestStopIfTrue:
    """`stop_if_true` on rule types; scales, bars and icon sets refuse it."""

    @pytest.mark.parametrize("config", [
        {"type": "cell", "criteria": "greater_than", "value": 1},
        {"type": "cell", "criteria": "between", "min_value": 0, "max_value": 1},
        {"type": "cell", "criteria": "containing", "value": "x"},
        {"type": "cell", "criteria": "blanks"},
        {"type": "top", "value": 1},
        {"type": "average"},
        {"type": "duplicate"},
        {"type": "time_period", "criteria": "today"},
        {"type": "formula", "formula": "=A2>0"},
    ])
    def test_stop_if_true_is_written(self, tmp_xlsx: str, config: dict[str, Any]) -> None:
        """Stop if true is written."""
        rule = _one_rule(tmp_xlsx, {**config, "stop_if_true": True})
        assert 'stopIfTrue="1"' in rule

    def test_off_by_default(self, tmp_xlsx: str) -> None:
        """Off by default."""
        rule = _one_rule(tmp_xlsx, {"type": "cell", "criteria": "greater_than", "value": 1, "stop_if_true": False})
        assert "stopIfTrue" not in rule

    def test_must_be_a_bool(self, tmp_xlsx: str) -> None:
        """Must be a bool."""
        bad: Any = {"type": "cell", "criteria": "blanks", "stop_if_true": 1}
        _cf_refused(tmp_xlsx, bad, "'stop_if_true' must be a bool")

    @pytest.mark.parametrize("cf_type", ["data_bar", "2_color_scale", "icon_set"])
    def test_visual_types_refuse_it(self, tmp_xlsx: str, cf_type: str) -> None:
        """Visual types refuse it."""
        _cf_refused(tmp_xlsx, {"type": cf_type, "stop_if_true": True}, "unknown option 'stop_if_true'")


class TestErrorCriteria:
    """`errors` and `no_errors` criteria of the cell type."""

    @pytest.mark.parametrize(("criteria", "rule_type"), [
        ("errors", "containsErrors"), ("no_errors", "notContainsErrors"),
    ])
    def test_error_rules(self, tmp_xlsx: str, criteria: str, rule_type: str) -> None:
        """Error rules."""
        rule = _one_rule(tmp_xlsx, {"type": "cell", "criteria": criteria, "format": {"bold": True}})
        assert f'type="{rule_type}"' in rule
        assert 'dxfId="0"' in rule


class TestTopBottom:
    """`top` and `bottom`: the N highest or lowest values, or N percent."""

    @pytest.mark.parametrize(("config", "attributes"), [
        ({"type": "top", "value": 3}, ['rank="3"']),
        ({"type": "bottom", "value": 2}, ['bottom="1"', 'rank="2"']),
        ({"type": "top", "value": 10, "percent": True}, ['percent="1"', 'rank="10"']),
        ({"type": "bottom", "value": 5, "percent": True}, ['bottom="1"', 'percent="1"', 'rank="5"']),
    ])
    def test_rule(self, tmp_xlsx: str, config: dict[str, Any], attributes: list[str]) -> None:
        """Rule."""
        rule = _one_rule(tmp_xlsx, config)
        assert 'type="top10"' in rule
        for attribute in attributes:
            assert attribute in rule
        if "bottom" not in config["type"]:
            assert "bottom=" not in rule

    @pytest.mark.parametrize(("value", "percent"), [(0, False), (1001, False), (101, True), (-1, True)])
    def test_out_of_range_is_refused(self, tmp_xlsx: str, value: int, percent: bool) -> None:
        """Out of range is refused."""
        _cf_refused(tmp_xlsx, {"type": "top", "value": value, "percent": percent}, "'value' must be 1 to")

    @pytest.mark.parametrize("bad", [True, 2.5, "3"])
    def test_value_must_be_an_integer(self, tmp_xlsx: str, bad: object) -> None:
        """Value must be an integer."""
        _cf_refused(tmp_xlsx, {"type": "top", "value": bad}, "'value' must be an integer")

    def test_value_is_required(self, tmp_xlsx: str) -> None:
        """Value is required."""
        _cf_refused(tmp_xlsx, {"type": "bottom"}, "missing 'value'")

    def test_percent_must_be_a_bool(self, tmp_xlsx: str) -> None:
        """Percent must be a bool."""
        _cf_refused(tmp_xlsx, {"type": "top", "value": 1, "percent": "yes"}, "'percent' must be a bool")


class TestAverage:
    """`average`: above or below the average, or standard deviations from it."""

    @pytest.mark.parametrize(("criteria", "expected", "absent"), [
        (None, [], ["aboveAverage=", "stdDev", "equalAverage"]),
        ("below", ['aboveAverage="0"'], ["stdDev"]),
        ("equal_or_above", ['equalAverage="1"'], ["aboveAverage="]),
        ("2_std_dev_below", ['aboveAverage="0"', 'stdDev="2"'], []),
        ("3 std dev above", ['stdDev="3"'], ["aboveAverage="]),
    ])
    def test_rule(self, tmp_xlsx: str, criteria: str | None, expected: list[str], absent: list[str]) -> None:
        """Rule."""
        config: dict[str, Any] = {"type": "average"}
        if criteria is not None:
            config["criteria"] = criteria
        rule = _one_rule(tmp_xlsx, config)
        assert 'type="aboveAverage"' in rule
        for attribute in expected:
            assert attribute in rule
        for attribute in absent:
            assert attribute not in rule

    def test_unknown_criteria_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown criteria is refused."""
        _cf_refused(tmp_xlsx, {"type": "average", "criteria": "middle"}, "Unknown criteria 'middle'")


class TestDuplicateUnique:
    """`duplicate` and `unique`: values that occur more than once, or once."""

    @pytest.mark.parametrize(("cf_type", "rule_type"), [("duplicate", "duplicateValues"), ("unique", "uniqueValues")])
    def test_rule(self, tmp_xlsx: str, cf_type: str, rule_type: str) -> None:
        """Rule."""
        rule = _one_rule(tmp_xlsx, {"type": cf_type, "format": {"bg_color": "#FFC7CE"}})
        assert f'type="{rule_type}"' in rule
        assert 'dxfId="0"' in rule

    def test_unknown_key_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown key is refused."""
        _cf_refused(tmp_xlsx, {"type": "unique", "value": 1}, "unknown option 'value'")


class TestTimePeriod:
    """`time_period`: dates relative to the day the file is opened."""

    @pytest.mark.parametrize(("criteria", "period"), [
        ("yesterday", "yesterday"), ("last_7_days", "last7Days"),
        ("this month", "thisMonth"), ("next_week", "nextWeek"),
    ])
    def test_rule(self, tmp_xlsx: str, criteria: str, period: str) -> None:
        """Rule."""
        rule = _one_rule(tmp_xlsx, {"type": "time_period", "criteria": criteria}, values=[dt.date(2025, 1, 1)])
        assert 'type="timePeriod"' in rule
        assert f'timePeriod="{period}"' in rule

    def test_criteria_is_required(self, tmp_xlsx: str) -> None:
        """Criteria is required."""
        _cf_refused(tmp_xlsx, {"type": "time_period"}, "missing 'criteria'")

    def test_unknown_criteria_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown criteria is refused."""
        _cf_refused(tmp_xlsx, {"type": "time_period", "criteria": "last_year"}, "Unknown criteria 'last_year'")


class TestFormulaRule:
    """`formula`: cells for which a formula is true."""

    def test_rule(self, tmp_xlsx: str) -> None:
        """Rule."""
        rule = _one_rule(tmp_xlsx, {"type": "formula", "formula": "=AND(A2>0,A2<3)", "format": {"italic": True}})
        assert 'type="expression"' in rule
        assert "<formula>AND(A2&gt;0,A2&lt;3)</formula>" in rule

    @pytest.mark.parametrize(("formula", "message"), [
        ("A2>0", "must be a formula starting with '='"),
        ("=", "is an empty formula"),
        ("=" + "1+" * 4096 + "1", "Excel allows at most 8192"),
    ])
    def test_bad_formula_is_refused(self, tmp_xlsx: str, formula: str, message: str) -> None:
        """Bad formula is refused."""
        _cf_refused(tmp_xlsx, {"type": "formula", "formula": formula}, message)

    def test_formula_is_required(self, tmp_xlsx: str) -> None:
        """Formula is required."""
        _cf_refused(tmp_xlsx, {"type": "formula"}, "missing 'formula'")


class TestArrayConstantsAreRefused:
    """Excel refuses an array constant in any conditional format formula.

    Measured in Excel for Mac, 2026-12-08: the file opens only after a repair, wherever
    the constant stands. Braces inside a string literal or a quoted sheet name are text.
    """

    REFUSED = "holds an array constant.*Excel does not allow array constants in a conditional format formula"

    @pytest.mark.parametrize("formula", ["=A2={1}", "=OR(A2={1,2})", "=SUM({1,2})>A1"])
    def test_a_formula_rule_is_refused(self, tmp_xlsx: str, formula: str) -> None:
        """At the end, in the middle and as a function's first argument."""
        config = {"type": "formula", "formula": formula, "format": {"bold": True}}
        _cf_refused(tmp_xlsx, config, "'formula' formula .*" + self.REFUSED)

    @pytest.mark.parametrize(
        ("config", "key"),
        [
            ({"type": "2_color_scale", "max_type": "formula", "max_value": "=MAX({1,2})"}, "max_value"),
            ({"type": "3_color_scale", "mid_type": "formula", "mid_value": "=SUM({1,2})"}, "mid_value"),
            ({"type": "data_bar", "min_type": "formula", "min_value": "=MIN({1,2})"}, "min_value"),
            ({"type": "icon_set", "icon_type": "3_arrows", "icons": [
                {"icon_type": "3_flags", "icon_index": 0},
                {"type": "formula", "value": "=MIN({1,2})"},
                {"type": "number", "value": 2},
            ]}, "value"),
        ],
    )
    def test_a_formula_threshold_is_refused(self, tmp_xlsx: str, config: dict[str, Any], key: str) -> None:
        """The formula ends of colour scales and data bars, and an icon's formula threshold."""
        _cf_refused(tmp_xlsx, config, f"'{key}' formula .*" + self.REFUSED)

    @pytest.mark.parametrize(
        ("formula", "written"),
        [
            ('=A2="a{b}"', 'A2="a{b}"'),
            ("=COUNTA('my{sheet'!A1)>0", "COUNTA('my{sheet'!A1)&gt;0"),
            ("=A2>0", "A2&gt;0"),
        ],
    )
    def test_braces_inside_literals_are_written(self, tmp_xlsx: str, formula: str, written: str) -> None:
        """A brace in a string literal or a quoted sheet name is not an array constant."""
        rule = _one_rule(tmp_xlsx, {"type": "formula", "formula": formula, "format": {"bold": True}})
        assert f"<formula>{written}</formula>" in rule

    def test_a_brace_inside_a_threshold_literal_is_written(self, tmp_xlsx: str) -> None:
        """The same for a formula end of a colour scale."""
        rule = _one_rule(tmp_xlsx, {"type": "2_color_scale", "max_type": "formula", "max_value": '=LEN("{")'})
        assert '<cfvo type="formula" val="LEN(&quot;{&quot;)"/>' in rule


class TestDataBarExtras:
    """Negative bar colours, the axis, bar_only and show_border."""

    @staticmethod
    def _x14_bar(path: str) -> str:
        match = re.search(r"<x14:dataBar .*?</x14:dataBar>", _sheet_xml(path), re.DOTALL)
        assert match is not None
        return match.group(0)

    def test_negative_colors(self, tmp_xlsx: str) -> None:
        """Negative colors."""
        _one_rule(tmp_xlsx, {"type": "data_bar", "negative_bar_color": "#00FF00", "negative_border_color": "#0000FF"})
        bar = self._x14_bar(tmp_xlsx)
        assert '<x14:negativeFillColor rgb="FF00FF00"/>' in bar
        assert '<x14:negativeBorderColor rgb="FF0000FF"/>' in bar

    def test_axis(self, tmp_xlsx: str) -> None:
        """Axis."""
        _one_rule(tmp_xlsx, {"type": "data_bar", "axis_position": "midpoint", "axis_color": "#FF00FF"})
        bar = self._x14_bar(tmp_xlsx)
        assert 'axisPosition="middle"' in bar
        assert '<x14:axisColor rgb="FFFF00FF"/>' in bar

    def test_no_axis(self, tmp_xlsx: str) -> None:
        """No axis."""
        _one_rule(tmp_xlsx, {"type": "data_bar", "axis_position": "none"})
        bar = self._x14_bar(tmp_xlsx)
        assert 'axisPosition="none"' in bar
        assert "axisColor" not in bar

    def test_bar_only(self, tmp_xlsx: str) -> None:
        """Bar only."""
        rule = _one_rule(tmp_xlsx, {"type": "data_bar", "bar_only": True})
        assert '<dataBar showValue="0">' in rule

    def test_show_border_off(self, tmp_xlsx: str) -> None:
        """Show border off."""
        _one_rule(tmp_xlsx, {"type": "data_bar", "show_border": False})
        bar = self._x14_bar(tmp_xlsx)
        assert 'border="1"' not in bar
        assert "borderColor" not in bar

    @pytest.mark.parametrize("key", ["border_color", "negative_border_color"])
    def test_a_border_color_without_a_border_is_refused(self, tmp_xlsx: str, key: str) -> None:
        """A border color without a border is refused."""
        _cf_refused(tmp_xlsx, {"type": "data_bar", "show_border": False, key: "red"}, f"'{key}' has no effect")

    def test_an_axis_color_without_an_axis_is_refused(self, tmp_xlsx: str) -> None:
        """An axis color without an axis is refused."""
        _cf_refused(
            tmp_xlsx, {"type": "data_bar", "axis_position": "none", "axis_color": "red"}, "'axis_color' has no effect",
        )

    def test_unknown_axis_position_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown axis position is refused."""
        _cf_refused(tmp_xlsx, {"type": "data_bar", "axis_position": "left"}, "Unknown axis position 'left'")

    @pytest.mark.parametrize("key", ["negative_bar_color", "negative_border_color", "axis_color"])
    def test_a_bad_color_is_refused(self, tmp_xlsx: str, key: str) -> None:
        """A bad color is refused."""
        _cf_refused(tmp_xlsx, {"type": "data_bar", key: "not-a-colour"}, key)

    @pytest.mark.parametrize("key", ["bar_only", "show_border"])
    def test_a_switch_must_be_a_bool(self, tmp_xlsx: str, key: str) -> None:
        """A switch must be a bool."""
        _cf_refused(tmp_xlsx, {"type": "data_bar", key: "yes"}, f"'{key}' must be a bool")


class TestScaleRuleTypes:
    """`min_type`, `mid_type` and `max_type` on colour scales and data bars."""

    @staticmethod
    def _cfvos(rule: str) -> list[str]:
        return re.findall(r"<cfvo [^>]*/>", rule)

    def test_percent_and_formula_ends(self, tmp_xlsx: str) -> None:
        """Percent and formula ends."""
        rule = _one_rule(tmp_xlsx, {
            "type": "2_color_scale", "min_type": "percent", "min_value": 10,
            "max_type": "formula", "max_value": "=MAX($A$2:$A$4)",
        })
        assert self._cfvos(rule) == ['<cfvo type="percent" val="10"/>', '<cfvo type="formula" val="MAX($A$2:$A$4)"/>']

    def test_3_color_scale_midpoint(self, tmp_xlsx: str) -> None:
        """3 color scale midpoint."""
        rule = _one_rule(tmp_xlsx, {"type": "3_color_scale", "mid_type": "number", "mid_value": 0})
        assert self._cfvos(rule)[1] == '<cfvo type="num" val="0"/>'

    def test_3_color_scale_percentile_ends(self, tmp_xlsx: str) -> None:
        """3 color scale percentile ends."""
        rule = _one_rule(tmp_xlsx, {
            "type": "3_color_scale", "min_type": "percentile", "min_value": 5,
            "max_type": "percentile", "max_value": 95,
        })
        cfvos = self._cfvos(rule)
        assert cfvos[0] == '<cfvo type="percentile" val="5"/>'
        assert cfvos[2] == '<cfvo type="percentile" val="95"/>'

    def test_data_bar_lowest_end(self, tmp_xlsx: str) -> None:
        """Data bar lowest end."""
        _one_rule(tmp_xlsx, {"type": "data_bar", "min_type": "lowest", "max_type": "percentile", "max_value": 90})
        x14 = _sheet_xml(tmp_xlsx).split("<x14:dataBar ")[1]
        assert '<x14:cfvo type="min"/>' in x14
        assert '<x14:cfvo type="percentile"><xm:f>90</xm:f></x14:cfvo>' in x14

    def test_explicit_default_end_writes_the_default(self, tmp_xlsx_factory: Any) -> None:
        """Explicit default end writes the default."""
        plain = _one_rule(tmp_xlsx_factory("plain.xlsx"), {"type": "2_color_scale"})
        explicit = _one_rule(tmp_xlsx_factory("explicit.xlsx"), {"type": "2_color_scale", "min_type": "lowest"})
        assert plain == explicit

    @pytest.mark.parametrize("cf_type", ["2_color_scale", "data_bar"])
    def test_a_percent_outside_0_to_100_is_refused(self, tmp_xlsx: str, cf_type: str) -> None:
        """A percent outside 0 to 100 is refused."""
        _cf_refused(tmp_xlsx, {"type": cf_type, "min_type": "percent", "min_value": 120}, "between 0 and 100")

    def test_a_typed_end_needs_its_value(self, tmp_xlsx: str) -> None:
        """A typed end needs its value."""
        _cf_refused(tmp_xlsx, {"type": "2_color_scale", "max_type": "number"}, "missing 'max_value'")

    def test_a_formula_end_needs_equals(self, tmp_xlsx: str) -> None:
        """A formula end needs equals."""
        _cf_refused(
            tmp_xlsx, {"type": "data_bar", "max_type": "formula", "max_value": "A1"}, "must be a formula starting",
        )

    def test_a_formula_without_its_type_keeps_the_number_error(self, tmp_xlsx: str) -> None:
        """A formula without its type keeps the number error."""
        _cf_refused(tmp_xlsx, {"type": "data_bar", "max_value": "=A1"}, "'max_value' must be a number")

    def test_an_extreme_takes_no_value(self, tmp_xlsx: str) -> None:
        """An extreme takes no value."""
        _cf_refused(tmp_xlsx, {"type": "data_bar", "min_type": "lowest", "min_value": 3}, "takes no 'min_value'")

    @pytest.mark.parametrize(("cf_type", "key", "value"), [
        ("2_color_scale", "min_type", "automatic"),
        ("2_color_scale", "min_type", "highest"),
        ("3_color_scale", "mid_type", "lowest"),
        ("data_bar", "max_type", "lowest"),
        ("data_bar", "min_type", "num"),
    ])
    def test_a_type_not_valid_at_that_end_is_refused(self, tmp_xlsx: str, cf_type: str, key: str, value: str) -> None:
        """A type not valid at that end is refused."""
        _cf_refused(tmp_xlsx, {"type": cf_type, key: value}, f"'{key}': Unknown type '{value}'")

    def test_reversed_percents_are_refused(self, tmp_xlsx: str) -> None:
        """Reversed percents are refused."""
        _cf_refused(tmp_xlsx, {
            "type": "data_bar", "min_type": "percent", "min_value": 80, "max_type": "percent", "max_value": 20,
        }, "must not be greater than")

    def test_mixed_types_are_not_compared(self, tmp_xlsx: str) -> None:
        """Mixed types are not compared."""
        rule = _one_rule(tmp_xlsx, {"type": "2_color_scale", "min_value": 80, "max_type": "percent", "max_value": 20})
        assert '<cfvo type="num" val="80"/>' in rule


class TestCustomIcons:
    """`icons`: per-icon thresholds and icons of an icon set."""

    def test_thresholds_and_icons(self, tmp_xlsx: str) -> None:
        """Thresholds and icons."""
        xlsxturbo.df_to_xlsx(pd.DataFrame({"a": [1, 2, 3]}), tmp_xlsx, conditional_formats={"a": {
            "type": "icon_set", "icon_type": "3_arrows", "icons": [
                {"icon_type": "3_flags", "icon_index": 0},
                {"type": "number", "value": 2, "criteria": ">"},
                {"type": "formula", "value": "=$A$2", "no_icon": True},
            ],
        }})
        # A replaced icon is an Excel 2010 extension, written only in the x14 part.
        assert _cf_rules(tmp_xlsx) == []
        x14 = _sheet_xml(tmp_xlsx).split("<x14:iconSet ")[1]
        assert x14.startswith('iconSet="3Arrows" custom="1">')
        assert '<x14:cfvo type="num" gte="0"><xm:f>2</xm:f></x14:cfvo>' in x14
        assert '<x14:cfvo type="formula"><xm:f>$A$2</xm:f></x14:cfvo>' in x14
        assert '<x14:cfIcon iconSet="3Flags" iconId="0"/>' in x14
        assert '<x14:cfIcon iconSet="NoIcons" iconId="0"/>' in x14

    def test_thresholds_only(self, tmp_xlsx: str) -> None:
        """Thresholds only."""
        rule = _one_rule(tmp_xlsx, {"type": "icon_set", "icon_type": "3_traffic_lights", "icons": [
            {}, {"value": 50}, {"type": "percentile", "value": 90},
        ]})
        assert '<cfvo type="percent" val="50"/>' in rule
        assert '<cfvo type="percentile" val="90"/>' in rule

    def test_wrong_number_of_icons_is_refused(self, tmp_xlsx: str) -> None:
        """Wrong number of icons is refused."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icon_type": "4_arrows", "icons": [{}, {"value": 1}]},
                    "'icons' has 2 entries; this icon set has 4")

    def test_a_threshold_on_the_first_icon_is_refused(self, tmp_xlsx: str) -> None:
        """A threshold on the first icon is refused."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{"value": 5}, {"value": 1}, {"value": 2}]},
                    r"icons\[0\]: 'value' is not allowed on the first icon")

    def test_a_later_icon_needs_a_value(self, tmp_xlsx: str) -> None:
        """A later icon needs a value."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{}, {}, {"value": 2}]}, r"icons\[1\]: missing 'value'")

    def test_an_icon_index_out_of_range_is_refused(self, tmp_xlsx: str) -> None:
        """An icon index out of range is refused."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{"icon_type": "3_flags", "icon_index": 3}, {"value": 1},
                                                                 {"value": 2}]}, "'icon_index' must be 0 to 2")

    def test_icon_type_needs_an_index(self, tmp_xlsx: str) -> None:
        """Icon type needs an index."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{"icon_type": "3_flags"}, {"value": 1}, {"value": 2}]},
                    "'icon_type' needs 'icon_index'")

    def test_no_icon_with_an_icon_is_refused(self, tmp_xlsx: str) -> None:
        """No icon with an icon is refused."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{"no_icon": True, "icon_type": "3_flags", "icon_index": 0},
                                                                 {"value": 1}, {"value": 2}]}, "'no_icon' cannot be")

    def test_unknown_icon_criteria_is_refused(self, tmp_xlsx: str) -> None:
        """Unknown icon criteria is refused."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{}, {"value": 1, "criteria": "<"}, {"value": 2}]},
                    "Unknown criteria '<'")

    def test_an_unknown_icon_key_is_refused(self, tmp_xlsx: str) -> None:
        """An unknown icon key is refused."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": [{}, {"value": 1, "colour": 1}, {"value": 2}]},
                    "unknown option 'colour'")

    def test_icons_must_be_a_list(self, tmp_xlsx: str) -> None:
        """Icons must be a list."""
        _cf_refused(tmp_xlsx, {"type": "icon_set", "icons": "3_flags"}, "'icons' must be a list of dicts")


class TestAcrossColumns:
    """`across_columns` writes one rule over all columns a key matches."""

    RED: ClassVar[Any] = {"bg_color": "#FFC7CE"}
    CONFIGS: ClassVar[tuple[dict[str, Any], ...]] = (
        {"type": "2_color_scale"},
        {"type": "3_color_scale"},
        {"type": "data_bar"},
        {"type": "icon_set", "icon_type": "3_arrows"},
        {"type": "top", "value": 1, "format": RED},
        {"type": "bottom", "value": 1, "format": RED},
        {"type": "average", "format": RED},
        {"type": "duplicate", "format": RED},
        {"type": "unique", "format": RED},
    )

    @staticmethod
    def _frame() -> pl.DataFrame:
        return pl.DataFrame(
            {"region": ["N", "S"], "s_jan": [1, 2], "s_feb": [10, 20], "note": ["", ""], "s_mar": [5, 6]}
        )

    @staticmethod
    def _refs(path: str) -> list[str]:
        return re.findall(r'<conditionalFormatting sqref="([^"]*)"', _sheet_xml(path))

    @pytest.mark.parametrize("config", CONFIGS, ids=lambda c: c["type"])
    def test_one_rule_over_the_block(self, tmp_xlsx: str, config: Any) -> None:
        """Neighbours share a range, a gap starts another; False and absent keep one per column."""
        for across, refs in ((True, ["B2:C3 E2:E3"]), (False, ["B2:B3", "C2:C3", "E2:E3"]), (None, None)):
            extra = {} if across is None else {"across_columns": across}
            formats: Any = {"s_*": {**config, **extra}}
            xlsxturbo.df_to_xlsx(self._frame(), tmp_xlsx, conditional_formats=formats)
            assert self._refs(tmp_xlsx) == (refs or ["B2:B3", "C2:C3", "E2:E3"])
            assert _sheet_xml(tmp_xlsx).count("<cfRule ") == (1 if across else 3)

    def test_the_excel_2010_part_of_a_data_bar_has_the_same_ranges(self, tmp_xlsx: str) -> None:
        """A data bar is written twice, and both parts must name the block."""
        xlsxturbo.df_to_xlsx(
            self._frame(), tmp_xlsx,
            conditional_formats={"s_*": {"type": "data_bar", "solid": True, "across_columns": True}},
        )
        assert re.findall(r"<xm:sqref>([^<]*)</xm:sqref>", _sheet_xml(tmp_xlsx)) == ["B2:C3 E2:E3"]

    def test_neighbouring_and_single_columns(self, tmp_xlsx: str) -> None:
        """One run of columns is one plain range, one column its own."""
        for key, ref in (("*b", "C2:C3"), ("*", "A2:E3")):
            formats: Any = {key: {"type": "duplicate", "format": self.RED, "across_columns": True}}
            xlsxturbo.df_to_xlsx(self._frame(), tmp_xlsx, conditional_formats=formats)
            assert self._refs(tmp_xlsx) == [ref]

    @pytest.mark.parametrize(
        ("options", "ref"),
        [
            ({"startrow": 4}, "B6:C7 E6:E7"),
            ({"header": False}, "B1:C2 E1:E2"),
            ({"table_style": "Medium2", "table_options": {"total_row": True}}, "B2:C3 E2:E3"),
        ],
    )
    def test_covers_the_data_rows_only(self, tmp_xlsx: str, options: Any, ref: str) -> None:
        """The offset, a missing header and a total row move or bound the ranges."""
        xlsxturbo.df_to_xlsx(
            self._frame(), tmp_xlsx,
            conditional_formats={"s_*": {"type": "average", "format": self.RED, "across_columns": True}}, **options,
        )
        assert self._refs(tmp_xlsx) == [ref]

    def test_each_frame_has_its_own_rule(self, tmp_xlsx: str) -> None:
        """Two frames on one sheet are two blocks."""
        xlsxturbo.dfs_to_xlsx(
            [(self._frame(), "S"), (self._frame(), "S", {"startrow": 5})], tmp_xlsx,
            conditional_formats={"s_*": {"type": "duplicate", "format": self.RED, "across_columns": True}},
        )
        assert self._refs(tmp_xlsx) == ["B2:C3 E2:E3", "B7:C8 E7:E8"]

    def test_rules_keep_their_order_when_keys_overlap(self, tmp_xlsx: str) -> None:
        """The priority follows the order given, across blocks and single columns."""
        xlsxturbo.df_to_xlsx(
            self._frame(), tmp_xlsx,
            conditional_formats={
                "s_jan": {"type": "top", "value": 1, "format": self.RED},
                "s_*": [
                    {"type": "duplicate", "format": self.RED, "across_columns": True},
                    {"type": "average", "format": self.RED},
                ],
                "s_feb": {"type": "unique", "format": self.RED},
            },
        )
        found = re.findall(r'<cfRule type="(\w+)"[^>]*priority="(\d+)"', _sheet_xml(tmp_xlsx))
        assert [kind for kind, _ in sorted(found, key=lambda rule: int(rule[1]))] == [
            "top10", "duplicateValues", "aboveAverage", "aboveAverage", "aboveAverage", "uniqueValues",
        ]

    @pytest.mark.parametrize(
        "config",
        [
            {"type": "cell", "criteria": "greater_than", "value": 1},
            {"type": "time_period", "criteria": "today"},
            {"type": "formula", "formula": "=A2>1"},
        ],
        ids=lambda c: c["type"],
    )
    def test_refused_where_it_would_change_nothing(self, tmp_xlsx: str, config: Any) -> None:
        """These types test each cell on its own."""
        _cf_refused(tmp_xlsx, {**config, "across_columns": True}, "across_columns")

    def test_a_wrong_type_is_refused_without_rows_too(self, tmp_xlsx: str) -> None:
        """The key takes a bool."""
        formats: Any = {"s_*": {"type": "duplicate", "across_columns": "yes"}}
        for frame in (self._frame(), self._frame().head(0)):
            with pytest.raises(xlsxturbo.ConfigurationError, match="across_columns"):
                xlsxturbo.df_to_xlsx(frame, tmp_xlsx, conditional_formats=formats)
