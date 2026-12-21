"""Tests for the chart option keys beyond type, ranges, title, size and legend.

Every key has a case in ``ACCEPTED`` that reads the written chart part back and
finds the setting there, and at least one case in ``REFUSED`` that gives it a bad
value and expects the option's context in the message. ``ACCEPTED`` also has a
control: the same chart without the key must not contain what the case looks
for, so no assertion here can pass on output the key did not cause.
"""

from __future__ import annotations

import re
import subprocess
import sys
import zipfile
from typing import TYPE_CHECKING, Any

import pandas as pd
import pytest
import xlsxturbo

if TYPE_CHECKING:
    from pathlib import Path

    from xlsxturbo.types import ChartOptions

DF = pd.DataFrame(
    {
        "Month": ["Jan", "Feb", "Mar", "Apr"],
        "Sales": [120, 145, 160, 90],
        "Margin": [32, 41, 48, -5],
        "Cost": [80, 90, 100, 95],
    }
)
CATS = "Sheet1!$A$2:$A$5"
SALES = "Sheet1!$B$2:$B$5"
MARGIN = "Sheet1!$C$2:$C$5"
COST = "Sheet1!$D$2:$D$5"

CHART = "xl/charts/chart1.xml"
DRAWING = "xl/drawings/drawing1.xml"


def _part(path: str, part: str) -> str:
    """Return one part of a written workbook as text.

    Args:
        path: The workbook.
        part: The archive member to read.

    Returns:
        The member decoded as UTF-8.
    """
    with zipfile.ZipFile(path) as zf:
        return zf.read(part).decode("utf-8")


def series_chart(chart_type: str, extra: dict[str, Any] | None = None, **series: Any) -> dict[str, Any]:
    """A chart of ``chart_type`` with one styled series over Sales.

    Args:
        chart_type: The chart type.
        extra: Chart-level keys to add.
        **series: Keys for the series item.

    Returns:
        The chart option dict.
    """
    chart: dict[str, Any] = {
        "type": chart_type,
        "series": [{"values_range": SALES, "categories_range": CATS, **series}],
    }
    chart.update(extra or {})
    return chart


def two_series_chart(chart_type: str, **chart: Any) -> dict[str, Any]:
    """A chart of ``chart_type`` with Sales and Margin, plus chart-level keys.

    Args:
        chart_type: The chart type.
        **chart: Chart-level keys.

    Returns:
        The chart option dict.
    """
    return {
        "type": chart_type,
        "series": [
            {"values_range": SALES, "categories_range": CATS},
            {"values_range": MARGIN, "categories_range": CATS},
        ],
        **chart,
    }


def plain_chart(chart_type: str, **chart: Any) -> dict[str, Any]:
    """A single-series chart of ``chart_type`` with chart-level keys.

    Args:
        chart_type: The chart type.
        **chart: Chart-level keys.

    Returns:
        The chart option dict.
    """
    return {"type": chart_type, "values_range": SALES, "categories_range": CATS, **chart}


def secondary_chart(chart_type: str, **chart: Any) -> dict[str, Any]:
    """A chart whose second series is on the secondary axis.

    Args:
        chart_type: The chart type.
        **chart: Chart-level keys.

    Returns:
        The chart option dict.
    """
    return {
        "type": chart_type,
        "series": [
            {"values_range": SALES, "categories_range": CATS},
            {"values_range": MARGIN, "categories_range": CATS, "secondary_axis": True},
        ],
        **chart,
    }


# id -> (chart with the key, the same chart without it, part, fragments that must
# appear in the first and not in the second)
ACCEPTED: dict[str, tuple[dict[str, Any], dict[str, Any], str, list[str]]] = {
    # --- the shared sub-shapes, through a series ---
    "series_line": (
        series_chart("line", line={"color": "#FF0000", "width": 2.5, "dash_type": "dash", "transparency": 25}),
        series_chart("line"),
        CHART,
        ['<a:ln w="31750">', '<a:srgbClr val="FF0000"><a:alpha val="75000"/>', '<a:prstDash val="dash"/>'],
    ),
    "series_border": (
        series_chart("column", border={"color": "#00FF00"}),
        series_chart("column"),
        CHART,
        ['<a:ln><a:solidFill><a:srgbClr val="00FF00"/>'],
    ),
    "series_fill": (
        series_chart("column", fill={"color": "#0000FF", "transparency": 40}),
        series_chart("column"),
        CHART,
        ['<a:solidFill><a:srgbClr val="0000FF"><a:alpha val="60000"/>'],
    ),
    "series_fill_none_and_line_none": (
        series_chart("column", fill={"none": True}, line={"none": True}),
        series_chart("column"),
        CHART,
        ["<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>"],
    ),
    # --- series keys ---
    "marker": (
        series_chart("line", marker={"type": "diamond", "size": 9, "fill": {"color": "red"}}),
        series_chart("line"),
        CHART,
        ['<c:symbol val="diamond"/>', '<c:size val="9"/>', '<a:srgbClr val="FF0000"/>'],
    ),
    "marker_none": (
        series_chart("scatter", marker={"type": "none"}),
        series_chart("scatter"),
        CHART,
        ['<c:symbol val="none"/>'],
    ),
    "smooth": (series_chart("line", smooth=True), series_chart("line"), CHART, ['<c:smooth val="1"/>']),
    "data_labels": (
        series_chart(
            "column",
            data_labels={
                "show_value": True,
                "show_category": True,
                "show_series_name": True,
                "show_legend_key": True,
                "position": "inside_end",
                "num_format": "0.0",
                "separator": ";",
                "font": {"bold": True},
                "fill": {"color": "#FFFF00"},
            },
        ),
        series_chart("column"),
        CHART,
        [
            '<c:numFmt formatCode="0.0" sourceLinked="0"/>',
            '<c:dLblPos val="inEnd"/>',
            '<c:showLegendKey val="1"/>',
            '<c:showCatName val="1"/>',
            '<c:showSerName val="1"/>',
            "<c:separator>; </c:separator>",
            '<a:defRPr b="1"',
            '<a:srgbClr val="FFFF00"/>',
        ],
    ),
    "data_labels_pie": (
        series_chart("pie", data_labels={"show_percentage": True, "show_leader_lines": True}),
        series_chart("pie"),
        CHART,
        ["<c:dLbls><c:showPercent val=\"1\"/><c:showLeaderLines val=\"1\"/></c:dLbls>"],
    ),
    "trendline": (
        series_chart(
            "line",
            trendline={
                "type": "polynomial",
                "order": 3,
                "name": "Trend",
                "forward": 0.5,
                "backward": 0.25,
                "intercept": 1.5,
                "display_equation": True,
                "display_r_squared": True,
                "label_font": {"italic": True},
                "line": {"color": "#808080"},
            },
        ),
        series_chart("line"),
        CHART,
        [
            "<c:name>Trend</c:name>",
            '<c:trendlineType val="poly"/>',
            '<c:order val="3"/>',
            '<c:forward val="0.5"/>',
            '<c:backward val="0.25"/>',
            '<c:intercept val="1.5"/>',
            '<c:dispRSqr val="1"/>',
            '<c:dispEq val="1"/>',
            '<a:defRPr i="1"',
            '<a:srgbClr val="808080"/>',
        ],
    ),
    "trendline_order_six": (
        series_chart("line", trendline={"type": "polynomial", "order": 6}),
        series_chart("line"),
        CHART,
        ['<c:order val="6"/>'],
    ),
    "trendline_period_255": (
        series_chart("line", values_range="Sheet1!$B$2:$B$257", trendline={"type": "moving_average", "period": 255}),
        series_chart("line", values_range="Sheet1!$B$2:$B$257"),
        CHART,
        ['<c:period val="255"/>'],
    ),
    "trendline_moving_average": (
        series_chart("column", trendline={"type": "moving_average", "period": 2}),
        series_chart("column"),
        CHART,
        ['<c:trendlineType val="movingAvg"/>', '<c:period val="2"/>'],
    ),
    "trendline_show_in_legend": (
        series_chart("line", trendline={"type": "linear", "show_in_legend": False}),
        series_chart("line", trendline={"type": "linear"}),
        CHART,
        ['<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>'],
    ),
    "y_error_bars": (
        series_chart(
            "column",
            y_error_bars={
                "type": "fixed",
                "value": 5,
                "direction": "plus",
                "end_cap": False,
                "line": {"color": "red"},
            },
        ),
        series_chart("column"),
        CHART,
        [
            '<c:errBarType val="plus"/>',
            '<c:errValType val="fixedVal"/>',
            '<c:noEndCap val="1"/>',
            '<c:val val="5"/>',
        ],
    ),
    "y_error_bars_custom": (
        series_chart(
            "line", y_error_bars={"type": "custom", "plus_values": COST, "minus_values": MARGIN}
        ),
        series_chart("line"),
        CHART,
        ['<c:errValType val="cust"/>', "<c:f>Sheet1!$D$2:$D$5</c:f>", "<c:f>Sheet1!$C$2:$C$5</c:f>"],
    ),
    "y_error_bars_percentage": (
        series_chart("area", y_error_bars={"type": "percentage", "value": 10}),
        series_chart("area"),
        CHART,
        ['<c:errValType val="percentage"/>', '<c:val val="10"/>'],
    ),
    "y_error_bars_standard_error": (
        series_chart("line", y_error_bars={"type": "standard_error"}),
        series_chart("line"),
        CHART,
        ['<c:errValType val="stdErr"/>'],
    ),
    "x_error_bars": (
        series_chart("scatter", x_error_bars={"type": "standard_deviation", "value": 1}),
        series_chart("scatter"),
        CHART,
        ['<c:errDir val="x"/>', '<c:errValType val="stdDev"/>'],
    ),
    "x_error_bars_on_bar": (
        series_chart("bar", x_error_bars={"type": "standard_error"}),
        series_chart("bar"),
        CHART,
        ['<c:errValType val="stdErr"/>'],
    ),
    "gap_and_overlap": (
        series_chart("column", gap=50, overlap=-20),
        series_chart("column"),
        CHART,
        ['<c:gapWidth val="50"/>', '<c:overlap val="-20"/>'],
    ),
    "invert_if_negative": (
        series_chart("column", invert_if_negative=True),
        series_chart("column"),
        CHART,
        ['<c:invertIfNegative val="1"/>'],
    ),
    "invert_if_negative_color": (
        series_chart("bar", invert_if_negative_color="#FF0000"),
        series_chart("bar"),
        CHART,
        ['<c:invertIfNegative val="1"/>', "<c14:invertSolidFillFmt>", '<a:srgbClr val="FF0000"/>'],
    ),
    "points": (
        series_chart("pie", points=[None, {"fill": {"color": "#FF0000"}}, {"border": {"color": "#0000FF"}}]),
        series_chart("pie"),
        CHART,
        [
            '<c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/>',
            '<c:dPt><c:idx val="2"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="0000FF"/>',
        ],
    ),
    "series_show_in_legend": (
        series_chart("column", show_in_legend=False),
        series_chart("column"),
        CHART,
        ['<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>'],
    ),
    "secondary_axis": (
        secondary_chart("line"),
        two_series_chart("line"),
        CHART,
        ['<c:axId val="50010003"/>'],
    ),
    # --- axes ---
    "x_axis_category_keys": (
        plain_chart(
            "line",
            x_axis={
                "name": "Month",
                "name_font": {"bold": False, "color": "#112233"},
                "font": {"rotation": -45, "size": 8},
                "num_format": "@",
                "label_alignment": "left",
                "label_interval": 2,
                "tick_interval": 3,
                "label_position": "low",
                "major_tick_type": "inside",
                "minor_tick_type": "cross",
                "position_between_ticks": False,
                "text_axis": True,
                "reverse": True,
                "line": {"color": "#123456"},
            },
        ),
        plain_chart("line"),
        CHART,
        [
            "<a:t>Month</a:t>",
            '<a:rPr lang="en-US" b="0">',
            '<a:srgbClr val="112233"/>',
            '<a:bodyPr rot="-2700000" vert="horz"/>',
            '<a:defRPr sz="800"/>',
            '<c:numFmt formatCode="@" sourceLinked="0"/>',
            '<c:lblAlgn val="l"/>',
            '<c:tickLblSkip val="2"/>',
            '<c:tickMarkSkip val="3"/>',
            '<c:tickLblPos val="low"/>',
            '<c:majorTickMark val="in"/>',
            '<c:minorTickMark val="cross"/>',
            '<c:crossBetween val="midCat"/>',
            '<c:orientation val="maxMin"/>',
            '<a:srgbClr val="123456"/>',
        ],
    ),
    "x_axis_text_axis_drops_auto": (
        plain_chart("column", x_axis={"text_axis": True}),
        plain_chart("column"),
        CHART,
        [],
    ),
    "y_axis_value_keys": (
        plain_chart(
            "column",
            y_axis={
                "min": 10,
                "max": 200,
                "major_unit": 20,
                "minor_unit": 5,
                "display_units": "thousands",
                "display_units_visible": False,
                "minor_gridlines": True,
                "minor_gridlines_line": {"color": "#AAAAAA"},
                "hidden": True,
            },
        ),
        plain_chart("column"),
        CHART,
        [
            '<c:max val="200"/>',
            '<c:min val="10"/>',
            '<c:majorUnit val="20"/>',
            '<c:minorUnit val="5"/>',
            '<c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>',
            '<c:minorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val="AAAAAA"/>',
            '<c:delete val="1"/>',
        ],
    ),
    "y_axis_display_units_label": (
        plain_chart("column", y_axis={"display_units": "millions"}),
        plain_chart("column"),
        CHART,
        ['<c:builtInUnit val="millions"/><c:dispUnitsLbl>'],
    ),
    "y_axis_log_base": (
        plain_chart("line", y_axis={"log_base": 10}),
        plain_chart("line"),
        CHART,
        ['<c:logBase val="10"/>'],
    ),
    "y_axis_gridlines_off": (
        plain_chart("column", y_axis={"major_gridlines": False}),
        plain_chart("column"),
        CHART,
        [],
    ),
    "y_axis_major_gridlines_line": (
        plain_chart("column", y_axis={"major_gridlines_line": {"dash_type": "round_dot"}}),
        plain_chart("column"),
        CHART,
        ['<c:majorGridlines><c:spPr><a:ln><a:prstDash val="sysDot"/>'],
    ),
    "crossings": (
        plain_chart("column", x_axis={"crossing": 2}, y_axis={"crossing": "max"}),
        plain_chart("column"),
        CHART,
        ['<c:crossesAt val="2"/>', '<c:crosses val="max"/>'],
    ),
    "y_axis_crossing_value": (
        plain_chart("line", y_axis={"crossing": 50.5}),
        plain_chart("line"),
        CHART,
        ['<c:crossesAt val="50.5"/>'],
    ),
    "x_axis_date_axis": (
        plain_chart(
            "line",
            x_axis={
                "date_axis": True,
                "major_unit": 1,
                "major_unit_type": "months",
                "minor_unit_type": "days",
                "min": 45000,
                "max": 45100,
            },
        ),
        plain_chart("line"),
        CHART,
        [
            "<c:dateAx>",
            '<c:majorUnit val="1"/><c:majorTimeUnit val="months"/>',
            '<c:minorTimeUnit val="days"/>',
            '<c:max val="45100"/>',
            '<c:min val="45000"/>',
        ],
    ),
    "scatter_x_axis_value_keys": (
        series_chart("scatter", extra={"x_axis": {"min": 0, "max": 10, "display_units": "hundreds"}}),
        series_chart("scatter"),
        CHART,
        ['<c:max val="10"/>', '<c:min val="0"/>', '<c:builtInUnit val="hundreds"/>'],
    ),
    "secondary_axes": (
        secondary_chart("line", y2_axis={"name": "Margin", "max": 60}, x2_axis={"label_position": "none"}),
        secondary_chart("line"),
        CHART,
        ["<a:t>Margin</a:t>", '<c:max val="60"/>'],
    ),
    "secondary_value_axis_on_bar": (
        secondary_chart("bar", x2_axis={"name": "Top", "min": 10, "max": 1000, "log_base": 10}),
        secondary_chart("bar"),
        CHART,
        ["<a:t>Top</a:t>", '<c:max val="1000"/>', '<c:min val="10"/>', '<c:logBase val="10"/>'],
    ),
    "secondary_category_axis_on_bar": (
        secondary_chart("bar_stacked", y2_axis={"name": "Side", "hidden": False, "reverse": True}),
        secondary_chart("bar_stacked"),
        CHART,
        ["<a:t>Side</a:t>", '<c:orientation val="maxMin"/>'],
    ),
    "stock_x_axis_category": (
        {
            "type": "stock",
            "series": [
                {"values_range": SALES, "categories_range": CATS},
                {"values_range": MARGIN, "categories_range": CATS},
                {"values_range": COST, "categories_range": CATS},
            ],
            "x_axis": {"date_axis": False},
        },
        {
            "type": "stock",
            "series": [
                {"values_range": SALES, "categories_range": CATS},
                {"values_range": MARGIN, "categories_range": CATS},
                {"values_range": COST, "categories_range": CATS},
            ],
        },
        CHART,
        ["<c:catAx>"],
    ),
    # --- chart-level keys ---
    "title_font_and_overlay": (
        plain_chart(
            "column",
            title="T",
            title_font={"bold": False, "size": 18, "underline": True, "strikethrough": True},
            title_overlay=True,
        ),
        plain_chart("column", title="T"),
        CHART,
        ['sz="1800" b="0"', 'u="sng"', 'strike="sngStrike"', '<c:overlay val="1"/></c:title>'],
    ),
    "show_title_false": (
        plain_chart("column", show_title=False),
        plain_chart("column"),
        CHART,
        ['<c:autoTitleDeleted val="1"/>'],
    ),
    "legend_keys": (
        two_series_chart(
            "column",
            legend_font={"color": "red", "name": "Arial"},
            legend_overlay=True,
            legend_delete_series=[1],
        ),
        two_series_chart("column"),
        CHART,
        [
            '<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>',
            '<c:overlay val="1"/><c:txPr>',
            '<a:latin typeface="Arial"/>',
        ],
    ),
    "chart_and_plot_area": (
        plain_chart(
            "column",
            chart_area={"fill": {"color": "#EEEEEE"}, "border": {"none": True}},
            plot_area={"line": {"color": "#333333"}, "fill": {"none": True}},
        ),
        plain_chart("column"),
        CHART,
        [
            '</c:chart><c:spPr><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill><a:ln><a:noFill/></a:ln>',
            '<c:spPr><a:noFill/><a:ln><a:solidFill><a:srgbClr val="333333"/>',
        ],
    ),
    "show_empty_cells_as": (
        plain_chart("line", show_empty_cells_as="connected"),
        plain_chart("line"),
        CHART,
        ['<c:dispBlanksAs val="span"/>'],
    ),
    "show_empty_cells_as_zero": (
        plain_chart("line", show_empty_cells_as="zero"),
        plain_chart("line"),
        CHART,
        ['<c:dispBlanksAs val="zero"/>'],
    ),
    "show_na_as_empty_cell": (
        plain_chart("line", show_na_as_empty_cell=True),
        plain_chart("line"),
        CHART,
        ['<c16r3:dispNaAsBlank val="1"/>'],
    ),
    "up_down_bars": (
        two_series_chart("line", up_down_bars=True),
        two_series_chart("line"),
        CHART,
        ["<c:upDownBars>"],
    ),
    "up_down_bars_formatted": (
        two_series_chart(
            "line", up_down_bars={"up": {"fill": {"color": "green"}}, "down": {"border": {"color": "red"}}}
        ),
        two_series_chart("line"),
        CHART,
        [
            '<c:upBars><c:spPr><a:solidFill><a:srgbClr val="00FF00"/>',
            '<c:downBars><c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/>',
        ],
    ),
    "high_low_lines": (
        two_series_chart("line", high_low_lines={"color": "red", "width": 1.5}),
        two_series_chart("line"),
        CHART,
        ['<c:hiLowLines><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/>'],
    ),
    "high_low_lines_true": (
        two_series_chart("line", high_low_lines=True),
        two_series_chart("line"),
        CHART,
        ["<c:hiLowLines/>"],
    ),
    "drop_lines": (
        plain_chart("area", drop_lines=True),
        plain_chart("area"),
        CHART,
        ["<c:dropLines/>"],
    ),
    "drop_lines_formatted": (
        plain_chart("line", drop_lines={"dash_type": "dash"}),
        plain_chart("line"),
        CHART,
        ['<c:dropLines><c:spPr><a:ln><a:prstDash val="dash"/>'],
    ),
    "hole_size": (plain_chart("doughnut", hole_size=30), plain_chart("doughnut"), CHART, ['<c:holeSize val="30"/>']),
    "rotation": (plain_chart("pie", rotation=90), plain_chart("pie"), CHART, ['<c:firstSliceAng val="90"/>']),
    "doughnut_rotation": (
        plain_chart("doughnut", rotation=270),
        plain_chart("doughnut"),
        CHART,
        ['<c:firstSliceAng val="270"/>'],
    ),
    "show_hidden_data": (plain_chart("line", show_hidden_data=True), plain_chart("line"), CHART, []),
    "alt_text": (
        plain_chart("column", alt_text="Sales by month"),
        plain_chart("column"),
        DRAWING,
        ['descr="Sales by month"'],
    ),
    "decorative": (
        plain_chart("column", decorative=True),
        plain_chart("column"),
        DRAWING,
        ['<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/>'],
    ),
    "object_movement": (
        plain_chart("column", object_movement="dont_move_or_size"),
        plain_chart("column"),
        DRAWING,
        ['<xdr:twoCellAnchor editAs="absolute">'],
    ),
    "object_movement_move_but_dont_size": (
        plain_chart("column", object_movement="move_but_dont_size"),
        plain_chart("column"),
        DRAWING,
        ['<xdr:twoCellAnchor editAs="oneCell">'],
    ),
    "scale_width_and_height": (
        plain_chart("column", scale_width=2, scale_height=0.5),
        plain_chart("column"),
        DRAWING,
        # 480 x 288 px from F2 becomes 960 x 144: 15 columns of 64 px, 7.2 rows of 20 px.
        ["<xdr:to><xdr:col>20</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row>"],
    ),
    "data_table": (
        plain_chart(
            "column",
            data_table={
                "show_horizontal_borders": True,
                "show_vertical_borders": False,
                "show_outline_borders": False,
                "show_legend_keys": True,
                "font": {"size": 8},
            },
        ),
        plain_chart("column", show_data_table=True),
        CHART,
        ['<c:dTable><c:showHorzBorder val="1"/><c:showKeys val="1"/><c:txPr>', '<a:defRPr sz="800"/>'],
    ),
    "combine": (
        plain_chart(
            "column",
            combine={
                "type": "line",
                "series": [{"values_range": MARGIN, "categories_range": CATS, "marker": {"type": "circle"}}],
            },
        ),
        plain_chart("column"),
        CHART,
        ["<c:lineChart>", "<c:f>Sheet1!$C$2:$C$5</c:f>", '<c:symbol val="circle"/>'],
    ),
    "combine_single_series_secondary": (
        plain_chart(
            "column",
            combine={"type": "line", "series": [{"values": MARGIN, "secondary_axis": True}]},
            y2_axis={"name": "Margin %"},
        ),
        plain_chart("column"),
        CHART,
        ["<c:lineChart>", '<c:axId val="60010002"/>', "<a:t>Margin %</a:t>"],
    ),
    "combine_with_bar_on_secondary": (
        plain_chart("bar", combine={"type": "line", "series": [{"values": MARGIN, "secondary_axis": True}]}),
        plain_chart("bar"),
        CHART,
        ["<c:lineChart>"],
    ),
}

# Fragments the control must contain and the case must not: what the key removes.
REMOVED: dict[str, list[str]] = {
    "x_axis_text_axis_drops_auto": ['<c:auto val="1"/>'],
    "y_axis_gridlines_off": ["<c:majorGridlines/>"],
    "show_hidden_data": ['<c:plotVisOnly val="1"/>'],
    "x_axis_category_keys": ['<c:auto val="1"/>'],
    "stock_x_axis_category": ["<c:dateAx>"],
    "x_axis_date_axis": ["<c:catAx>"],
}


def _write(path: str, chart: Any) -> None:
    """Write DF with one chart at F2.

    Args:
        path: The workbook to write.
        chart: The chart option dict.
    """
    xlsxturbo.df_to_xlsx(DF, path, charts={"F2": chart})


class TestAcceptedKeysReachTheXml:
    """Each key writes what it says, and the same chart without it does not."""

    @pytest.mark.parametrize("case", sorted(ACCEPTED))
    def test_key_is_written(self, case: str, tmp_xlsx: str) -> None:
        """The written part contains every fragment of the case.

        Args:
            case: Key of ``ACCEPTED``.
            tmp_xlsx: Temporary workbook path.
        """
        chart, _, part, fragments = ACCEPTED[case]
        _write(tmp_xlsx, chart)
        xml = _part(tmp_xlsx, part)
        missing = [f for f in fragments if f not in xml]
        assert not missing, f"{case}: missing {missing}"
        gone = [f for f in REMOVED.get(case, []) if f in xml]
        assert not gone, f"{case}: still present {gone}"

    @pytest.mark.parametrize("case", sorted(ACCEPTED))
    def test_control_does_not_contain_the_fragments(self, case: str, tmp_xlsx: str) -> None:
        """Without the key none of the fragments appears, so the check above can fail.

        Args:
            case: Key of ``ACCEPTED``.
            tmp_xlsx: Temporary workbook path.
        """
        _, control, part, fragments = ACCEPTED[case]
        _write(tmp_xlsx, control)
        xml = _part(tmp_xlsx, part)
        present = [f for f in fragments if f in xml]
        assert not present, f"{case}: the control already contains {present}"
        absent = [f for f in REMOVED.get(case, []) if f not in xml]
        assert not absent, f"{case}: the control lacks {absent}"
        assert fragments or REMOVED.get(case), f"{case}: asserts nothing"


# id -> (chart, regex the message must match)
REFUSED: dict[str, tuple[dict[str, Any], str]] = {
    # --- shared sub-shapes ---
    "line_unknown_key": (
        series_chart("line", line={"colour": "red"}),
        r"charts\['F2'\]: series item 0: 'line': unknown option 'colour'\. Valid: "
        r"color, width, dash_type, transparency, none",
    ),
    "line_bad_color": (
        series_chart("line", line={"color": "#GG0000"}),
        r"charts\['F2'\]: series item 0: 'line': 'color': ",
    ),
    "line_width_negative": (
        series_chart("line", line={"width": -1}),
        r"charts\['F2'\]: series item 0: 'line': 'width' must not be negative, got -1",
    ),
    "line_width_too_wide": (
        series_chart("line", line={"width": 2000}),
        r"charts\['F2'\]: series item 0: 'line': 'width' must be at most 1584 points, got 2000",
    ),
    "line_width_nan": (
        series_chart("line", line={"width": float("nan")}),
        r"charts\['F2'\]: series item 0: 'line': 'width' must be a finite number, got NaN",
    ),
    "line_dash_type": (
        series_chart("line", line={"dash_type": "dotted"}),
        r"charts\['F2'\]: series item 0: 'line': 'dash_type': Unknown dash type 'dotted'\. Valid: solid, round_dot",
    ),
    "line_transparency": (
        series_chart("line", line={"transparency": 101}),
        r"charts\['F2'\]: series item 0: 'line': 'transparency' must be in the range 0-100, got 101",
    ),
    "line_none_with_color": (
        series_chart("line", line={"none": True, "color": "red"}),
        r"charts\['F2'\]: series item 0: 'line': 'none' turns the element off and cannot be combined with 'color'",
    ),
    "line_not_a_dict": (
        series_chart("line", line="red"),
        r"charts\['F2'\]: series item 0: 'line' must be a dict, got str",
    ),
    "line_and_border": (
        series_chart("column", line={"color": "red"}, border={"color": "red"}),
        r"charts\['F2'\]: series item 0: 'line' and 'border' are aliases; give only one of them",
    ),
    "fill_without_color": (
        series_chart("column", fill={"transparency": 50}),
        r"charts\['F2'\]: series item 0: 'fill': a fill needs 'color'",
    ),
    "fill_unknown_key": (
        series_chart("column", fill={"pattern": "dots"}),
        r"charts\['F2'\]: series item 0: 'fill': unknown option 'pattern'",
    ),
    "font_size": (
        plain_chart("column", title_font={"size": 0}),
        r"charts\['F2'\]: 'title_font': 'size' must be in the range 1-4000, got 0",
    ),
    "font_rotation": (
        plain_chart("column", x_axis={"font": {"rotation": 100}}),
        r"charts\['F2'\]: 'x_axis': 'font': 'rotation' must be in the range -90-90, or 270 or 271",
    ),
    "font_unknown_key": (
        plain_chart("column", legend_font={"font_size": 10}),
        r"charts\['F2'\]: 'legend_font': unknown option 'font_size'\. Valid: name, size, bold",
    ),
    "font_bold_not_bool": (
        plain_chart("column", title_font={"bold": "yes"}),
        r"charts\['F2'\]: 'title_font': 'bold' must be a bool, got str",
    ),
    # --- series keys ---
    "series_unknown_key": (
        series_chart("line", colour="red"),
        r"charts\['F2'\]: series item 0: unknown option 'colour'\. Valid: values_range, .*, show_in_legend",
    ),
    "series_style_key_at_chart_level": (
        plain_chart("line", marker={"type": "circle"}),
        r"charts\['F2'\]: unknown option 'marker'",
    ),
    "marker_on_column": (
        series_chart("column", marker={"type": "circle"}),
        r"charts\['F2'\]: series item 0: 'marker' applies only to line, scatter, radar and stock charts, not 'column'",
    ),
    "marker_missing_type": (
        series_chart("line", marker={"size": 5}),
        r"charts\['F2'\]: series item 0: 'marker': missing 'type' key",
    ),
    "marker_type": (
        series_chart("line", marker={"type": "hexagon"}),
        r"charts\['F2'\]: series item 0: 'marker': 'type': Unknown marker type 'hexagon'\. Valid: automatic, none",
    ),
    "marker_size": (
        series_chart("line", marker={"type": "circle", "size": 1}),
        r"charts\['F2'\]: series item 0: 'marker': 'size' must be in the range 2-72, got 1",
    ),
    "marker_none_with_size": (
        series_chart("line", marker={"type": "none", "size": 5}),
        r"charts\['F2'\]: series item 0: 'marker': 'size' cannot be combined with 'type': 'none'",
    ),
    "smooth_on_column": (
        series_chart("column", smooth=True),
        r"charts\['F2'\]: series item 0: 'smooth' applies only to line and scatter charts, not 'column'",
    ),
    "smooth_not_bool": (
        series_chart("line", smooth=1),
        r"charts\['F2'\]: series item 0: 'smooth' must be a bool, got int",
    ),
    "data_labels_unknown_key": (
        series_chart("line", data_labels={"value": True}),
        r"charts\['F2'\]: series item 0: 'data_labels': unknown option 'value'\. Valid: show_value",
    ),
    "data_labels_position_unknown": (
        series_chart("line", data_labels={"position": "middle"}),
        r"charts\['F2'\]: series item 0: 'data_labels': 'position': Unknown label position 'middle'",
    ),
    "data_labels_position_wrong_type": (
        series_chart("column", data_labels={"position": "above"}),
        r"charts\['F2'\]: series item 0: 'data_labels': 'position' 'above' is not available on a 'column' chart\. "
        r"Valid: center, inside_base, inside_end, outside_end",
    ),
    "data_labels_outside_end_stacked": (
        series_chart("column_stacked", data_labels={"position": "outside_end"}),
        r"'position' 'outside_end' is not available on a 'column_stacked' chart\. Valid: "
        r"center, inside_base, inside_end$",
    ),
    "data_labels_position_doughnut": (
        series_chart("doughnut", data_labels={"position": "center"}),
        r"charts\['F2'\]: series item 0: 'data_labels': 'position' is not available on a 'doughnut' chart",
    ),
    "data_labels_percentage_on_column": (
        series_chart("column", data_labels={"show_percentage": True}),
        r"charts\['F2'\]: series item 0: 'data_labels': "
        r"'show_percentage' applies only to pie and doughnut charts, not 'column'",
    ),
    "data_labels_separator": (
        series_chart("line", data_labels={"separator": "|"}),
        r"charts\['F2'\]: series item 0: 'data_labels': "
        r"'separator' must be one of ',', ';', '\.', '\\n' or ' ', got \"\|\"",
    ),
    "data_labels_num_format_type": (
        series_chart("line", data_labels={"num_format": 2}),
        r"charts\['F2'\]: series item 0: 'data_labels': 'num_format' must be a string, got int",
    ),
    "trendline_missing_type": (
        series_chart("line", trendline={"order": 2}),
        r"charts\['F2'\]: series item 0: 'trendline': missing 'type' key",
    ),
    "trendline_type": (
        series_chart("line", trendline={"type": "cubic"}),
        r"charts\['F2'\]: series item 0: 'trendline': 'type': Unknown trendline type 'cubic'\. Valid: linear",
    ),
    "trendline_polynomial_without_order": (
        series_chart("line", trendline={"type": "polynomial"}),
        r"charts\['F2'\]: series item 0: 'trendline': a 'polynomial' trendline needs 'order'",
    ),
    "trendline_order_range": (
        series_chart("line", trendline={"type": "polynomial", "order": 7}),
        r"charts\['F2'\]: series item 0: 'trendline': 'order' must be in the range 2-6, got 7",
    ),
    "trendline_order_on_linear": (
        series_chart("line", trendline={"type": "linear", "order": 2}),
        r"charts\['F2'\]: series item 0: 'trendline': 'order' applies only to a 'polynomial' trendline",
    ),
    "trendline_period_equal_to_points": (
        series_chart("line", trendline={"type": "moving_average", "period": 4}),
        r"'period' must be less than the number of data points \(4\), got 4",
    ),
    "trendline_period_range": (
        series_chart("line", trendline={"type": "moving_average", "period": 256}),
        r"charts\['F2'\]: series item 0: 'trendline': 'period' must be in the range 2-255, got 256",
    ),
    "trendline_period_on_power": (
        series_chart("line", trendline={"type": "power", "period": 2}),
        r"'trendline': 'period' applies only to a 'moving_average' trendline",
    ),
    "trendline_forward_negative": (
        series_chart("line", trendline={"type": "linear", "forward": -1}),
        r"charts\['F2'\]: series item 0: 'trendline': 'forward' must not be negative, got -1",
    ),
    "trendline_backward_on_moving_average": (
        series_chart("line", trendline={"type": "moving_average", "period": 2, "backward": 1}),
        r"'trendline': 'backward' is not available on a 'moving_average' trendline",
    ),
    "trendline_intercept_on_power": (
        series_chart("line", trendline={"type": "power", "intercept": 1}),
        r"'trendline': 'intercept' applies only to a linear, exponential or polynomial trendline",
    ),
    "trendline_intercept_exponential": (
        series_chart("line", trendline={"type": "exponential", "intercept": 0}),
        r"'trendline': 'intercept' of an exponential trendline must be greater than 0, got 0",
    ),
    "trendline_equation_on_moving_average": (
        series_chart("line", trendline={"type": "moving_average", "period": 2, "display_equation": True}),
        r"'trendline': a 'moving_average' trendline has no equation or R-squared value to display",
    ),
    "trendline_label_font_without_label": (
        series_chart("line", trendline={"type": "linear", "label_font": {"bold": True}}),
        r"'trendline': 'label_font' needs 'display_equation' or 'display_r_squared'",
    ),
    "trendline_on_pie": (
        series_chart("pie", trendline={"type": "linear"}),
        r"charts\['F2'\]: series item 0: 'trendline' applies only to a"
        r"rea, bar, column, line and scatter charts, not 'pie'",
    ),
    "trendline_on_stacked": (
        series_chart("column_stacked", trendline={"type": "linear"}),
        r"charts\['F2'\]: series item 0: 'trendline' is not available on a stacked chart \('column_stacked'\)",
    ),
    "trendline_name_type": (
        series_chart("line", trendline={"type": "linear", "name": 3}),
        r"'trendline': 'name' must be a string, got int",
    ),
    "error_bars_missing_type": (
        series_chart("line", y_error_bars={"value": 1}),
        r"charts\['F2'\]: series item 0: 'y_error_bars': missing 'type' key",
    ),
    "error_bars_type": (
        series_chart("line", y_error_bars={"type": "range"}),
        r"'y_error_bars': 'type': Unknown error bar type 'range'\. Valid: fixed, percentage",
    ),
    "error_bars_fixed_zero": (
        series_chart("line", y_error_bars={"type": "fixed", "value": 0}),
        r"charts\['F2'\]: series item 0: 'y_error_bars': 'value' of 'fixed' error bars must be greater than 0, got 0",
    ),
    "error_bars_percentage_negative": (
        series_chart("line", y_error_bars={"type": "percentage", "value": -5}),
        r"'y_error_bars': 'value' of 'percentage' error bars must not be negative, got -5",
    ),
    "error_bars_missing_value": (
        series_chart("line", y_error_bars={"type": "standard_deviation"}),
        r"'y_error_bars': 'standard_deviation' error bars need 'value'",
    ),
    "error_bars_value_on_standard_error": (
        series_chart("line", y_error_bars={"type": "standard_error", "value": 1}),
        r"'y_error_bars': 'value' does not apply to 'standard_error' error bars",
    ),
    "error_bars_custom_missing_minus": (
        series_chart("line", y_error_bars={"type": "custom", "plus_values": COST}),
        r"'y_error_bars': 'custom' error bars need both 'plus_values' and 'minus_values'",
    ),
    "error_bars_custom_unqualified": (
        series_chart("line", y_error_bars={"type": "custom", "plus_values": "D2:D5", "minus_values": COST}),
        r"charts\['F2'\]: series item 0: 'y_error_bars': 'plus_values' must include a sheet name",
    ),
    "error_bars_plus_values_on_fixed": (
        series_chart("line", y_error_bars={"type": "fixed", "value": 1, "plus_values": COST}),
        r"'y_error_bars': 'plus_values' applies only to 'custom' error bars",
    ),
    "error_bars_direction": (
        series_chart("line", y_error_bars={"type": "standard_error", "direction": "up"}),
        r"'y_error_bars': 'direction': Unknown error bar direction 'up'\. Valid: both, plus, minus",
    ),
    "y_error_bars_on_bar": (
        series_chart("bar", y_error_bars={"type": "standard_error"}),
        r"charts\['F2'\]: series item 0: 'y_error_bars' applies only t"
        r"o area, column, line, scatter and stock charts, not 'bar'",
    ),
    "y_error_bars_on_pie": (
        series_chart("pie", y_error_bars={"type": "standard_error"}),
        r"'y_error_bars' applies only to area, column, line, scatter and stock charts, not 'pie'",
    ),
    "x_error_bars_on_column": (
        series_chart("column", x_error_bars={"type": "standard_error"}),
        r"charts\['F2'\]: series item 0: 'x_error_bars' applies only to bar and scatter charts, not 'column'",
    ),
    "gap_range": (
        series_chart("column", gap=501),
        r"charts\['F2'\]: series item 0: 'gap' must be in the range 0-500, got 501",
    ),
    "gap_on_line": (
        series_chart("line", gap=10),
        r"charts\['F2'\]: series item 0: 'gap' applies only to bar and column charts, not 'line'",
    ),
    "overlap_range": (
        series_chart("bar", overlap=-101),
        r"charts\['F2'\]: series item 0: 'overlap' must be in the range -100-100, got -101",
    ),
    "overlap_bool": (
        series_chart("bar", overlap=True),
        r"charts\['F2'\]: series item 0: 'overlap' must be an integer, got bool",
    ),
    "secondary_axis_on_pie": (
        series_chart("pie", secondary_axis=True),
        r"charts\['F2'\]: series item 0: 'secondary_axis' is not available on a 'pie' chart",
    ),
    "invert_on_line": (
        series_chart("line", invert_if_negative=True),
        r"charts\['F2'\]: series item 0: 'invert_if_negative' applies only to bar and column charts, not 'line'",
    ),
    "invert_color_with_false": (
        series_chart("column", invert_if_negative=False, invert_if_negative_color="red"),
        r"'invert_if_negative_color' is set but 'invert_if_negative' is False",
    ),
    "invert_color_bad": (
        series_chart("column", invert_if_negative_color="reddish"),
        r"charts\['F2'\]: series item 0: 'invert_if_negative_color': ",
    ),
    "points_too_many": (
        series_chart("pie", points=[None] * 5),
        r"charts\['F2'\]: series item 0: 'points' has 5 items but the series has 4 points",
    ),
    "points_item_type": (
        series_chart("pie", points=["red"]),
        r"charts\['F2'\]: series item 0: 'points' item 0: must be a dict or None, got str",
    ),
    "points_item_unknown_key": (
        series_chart("pie", points=[{"color": "red"}]),
        r"charts\['F2'\]: series item 0: 'points' item 0: unknown option 'color'\. Valid: fill, line, border",
    ),
    "points_not_a_list": (
        series_chart("pie", points="red"),
        r"charts\['F2'\]: series item 0: 'points' must be a list, got str",
    ),
    "points_formula_range": (
        {"type": "pie", "series": [{"values_range": "=(Sheet1!$B$2,Sheet1!$B$4)", "points": [None]}]},
        r"charts\['F2'\]: series item 0: 'points' needs a plain cell range in the values range",
    ),
    "show_in_legend_type": (
        series_chart("line", show_in_legend="no"),
        r"charts\['F2'\]: series item 0: 'show_in_legend' must be a bool, got str",
    ),
    # --- axes ---
    "axis_not_a_dict": (
        plain_chart("column", x_axis="Month"),
        r"charts\['F2'\]: 'x_axis' must be a dict, got str",
    ),
    "axis_unknown_key": (
        plain_chart("column", y_axis={"minimum": 0}),
        r"charts\['F2'\]: 'y_axis': unknown option 'minimum'\. Valid: name, name_font",
    ),
    "axis_on_pie": (
        plain_chart("pie", y_axis={"min": 0}),
        r"charts\['F2'\]: 'y_axis' is not available on a 'pie' chart, which has no axes",
    ),
    "axis_name_conflict": (
        plain_chart("column", x_axis_name="Month", x_axis={"name": "Months"}),
        r"charts\['F2'\]: 'x_axis_name' and 'x_axis' 'name' both set the axis title; give only one",
    ),
    "axis_min_on_category": (
        plain_chart("column", x_axis={"min": 1}),
        r"charts\['F2'\]: 'x_axis': 'min' applies only to a value or date axis; this axis is a category axis",
    ),
    "axis_min_on_bar_category": (
        plain_chart("bar", y_axis={"max": 1}),
        r"charts\['F2'\]: 'y_axis': 'max' applies only to a value or date axis; this axis is a category axis",
    ),
    "axis_label_interval_on_value": (
        plain_chart("column", y_axis={"label_interval": 2}),
        r"charts\['F2'\]: 'y_axis': 'label_interval' applies only to a category axis; this axis is a value axis",
    ),
    "axis_log_base_on_date": (
        plain_chart("line", x_axis={"date_axis": True, "log_base": 10}),
        r"'x_axis': 'log_base' applies only to a value axis; this axis is a date axis",
    ),
    "axis_unit_type_on_category": (
        plain_chart("line", x_axis={"major_unit_type": "days"}),
        r"'x_axis': 'major_unit_type' applies only to a date axis; this axis is a category axis",
    ),
    "axis_text_axis_on_value": (
        series_chart("scatter", extra={"x_axis": {"text_axis": True}}),
        r"'x_axis': 'text_axis' applies only to a category or date axis; this axis is a value axis",
    ),
    "axis_min_not_below_max": (
        plain_chart("column", y_axis={"min": 10, "max": 10}),
        r"charts\['F2'\]: 'y_axis': 'min' \(10\) must be less than 'max' \(10\)",
    ),
    "axis_min_infinite": (
        plain_chart("column", y_axis={"min": float("inf")}),
        r"charts\['F2'\]: 'y_axis': 'min' must be a finite number, got inf",
    ),
    "axis_min_string": (
        plain_chart("column", y_axis={"min": "0"}),
        r"charts\['F2'\]: 'y_axis': 'min' must be a number, got str",
    ),
    "axis_major_unit_zero": (
        plain_chart("column", y_axis={"major_unit": 0}),
        r"charts\['F2'\]: 'y_axis': 'major_unit' must be greater than 0, got 0",
    ),
    "axis_minor_unit_negative": (
        plain_chart("column", y_axis={"minor_unit": -1}),
        r"'y_axis': 'minor_unit' must be greater than 0, got -1",
    ),
    "axis_log_base_range": (
        plain_chart("column", y_axis={"log_base": 1}),
        r"charts\['F2'\]: 'y_axis': 'log_base' must be in the range 2-1000, got 1",
    ),
    "axis_label_interval_range": (
        plain_chart("column", x_axis={"label_interval": 0}),
        r"'x_axis': 'label_interval' must be in the range 1-31999, got 0",
    ),
    "axis_tick_interval_range": (
        plain_chart("column", x_axis={"tick_interval": 32000}),
        r"'x_axis': 'tick_interval' must be in the range 1-31999, got 32000",
    ),
    "axis_label_position": (
        plain_chart("column", x_axis={"label_position": "top"}),
        r"'x_axis': 'label_position': Unknown label position 'top'\. Valid: next_to, high, low, none",
    ),
    "axis_label_alignment": (
        plain_chart("column", x_axis={"label_alignment": "middle"}),
        r"'x_axis': 'label_alignment': Unknown label alignment 'middle'\. Valid: center, left, right",
    ),
    "axis_tick_type": (
        plain_chart("column", x_axis={"major_tick_type": "outward"}),
        r"'x_axis': 'major_tick_type': Unknown tick type 'outward'\. Valid: none, inside, outside, cross",
    ),
    "axis_date_unit": (
        plain_chart("line", x_axis={"date_axis": True, "minor_unit_type": "weeks"}),
        r"'x_axis': 'minor_unit_type': Unknown date unit 'weeks'\. Valid: days, months, years",
    ),
    "axis_display_units": (
        plain_chart("column", y_axis={"display_units": "dozens"}),
        r"'y_axis': 'display_units': Unknown display unit 'dozens'\. Valid: hundreds, thousands",
    ),
    "axis_display_units_visible_alone": (
        plain_chart("column", y_axis={"display_units_visible": True}),
        r"charts\['F2'\]: 'y_axis': 'display_units_visible' needs 'display_units'",
    ),
    "axis_crossing_word": (
        plain_chart("column", y_axis={"crossing": "middle"}),
        r"'y_axis': 'crossing': Unknown crossing 'middle'\. Valid: automatic, min, max",
    ),
    "axis_crossing_type": (
        plain_chart("column", y_axis={"crossing": [1]}),
        r"charts\['F2'\]: 'y_axis': 'crossing' must be 'automatic', 'min', 'max' or a number, got list",
    ),
    "axis_crossing_bool": (
        plain_chart("column", y_axis={"crossing": True}),
        r"'y_axis': 'crossing' must be 'automatic', 'min', 'max' or a number, got bool",
    ),
    "axis_crossing_category_fraction": (
        plain_chart("column", x_axis={"crossing": 1.5}),
        r"'x_axis': 'crossing' on a category axis is a category position, a whole number from 1, got 1\.5",
    ),
    "axis_crossing_nan": (
        plain_chart("column", y_axis={"crossing": float("nan")}),
        r"'y_axis': 'crossing' must be a finite number, got NaN",
    ),
    "axis_gridlines_line_with_false": (
        plain_chart("column", y_axis={"major_gridlines": False, "major_gridlines_line": {"color": "red"}}),
        r"'y_axis': 'major_gridlines_line' is set but 'major_gridlines' is False",
    ),
    "axis_gridlines_line_none": (
        plain_chart("column", y_axis={"minor_gridlines_line": {"none": True}}),
        r"charts\['F2'\]: 'y_axis': 'minor_gridlines_line': "
        r"'none' is not accepted here; use 'minor_gridlines': False instead",
    ),
    "axis_date_and_text": (
        plain_chart("line", x_axis={"date_axis": True, "text_axis": True}),
        r"'x_axis': 'date_axis' and 'text_axis' cannot both be True",
    ),
    "axis_date_axis_on_y": (
        plain_chart("line", y_axis={"date_axis": True}),
        r"charts\['F2'\]: 'y_axis': 'date_axis' is accepted on 'x_axis' only; the secondary x axis follows it",
    ),
    "axis_date_axis_on_bar": (
        plain_chart("bar", x_axis={"date_axis": True}),
        r"'x_axis': 'date_axis' applies only to area, column, line and stock charts, not 'bar'",
    ),
    "axis_reverse_type": (
        plain_chart("column", y_axis={"reverse": "yes"}),
        r"charts\['F2'\]: 'y_axis': 'reverse' must be a bool, got str",
    ),
    "axis_secondary_without_series": (
        plain_chart("line", y2_axis={"name": "Right"}),
        r"charts\['F2'\]: 'y2_axis' needs a series with 'secondary_axis': True",
    ),
    "axis_secondary_on_combined_bar": (
        plain_chart(
            "bar",
            combine={"type": "line", "series": [{"values": MARGIN, "secondary_axis": True}]},
            x2_axis={"max": 60},
        ),
        r"charts\['F2'\]: 'x2_axis' is not supported on a bar chart with a 'combine' chart",
    ),
    "axis_scale_on_secondary_bar_category": (
        secondary_chart("bar", y2_axis={"max": 60}),
        r"charts\['F2'\]: 'y2_axis': 'max' applies only to a value or date axis; this axis is a category axis",
    ),
    # --- chart-level keys ---
    "show_title_with_title": (
        plain_chart("column", title="T", show_title=False),
        r"charts\['F2'\]: 'title' cannot be combined with 'show_title': False",
    ),
    "title_overlay_type": (
        plain_chart("column", title_overlay=1),
        r"charts\['F2'\]: 'title_overlay' must be a bool, got int",
    ),
    "legend_font_with_hidden_legend": (
        plain_chart("column", show_legend=False, legend_font={"bold": True}),
        r"charts\['F2'\]: 'legend_font' cannot be combined with 'show_legend': False",
    ),
    "legend_delete_series_index": (
        two_series_chart("column", legend_delete_series=[2]),
        r"charts\['F2'\]: 'legend_delete_series' index 2 is out of range; the legend has 2 entries",
    ),
    "legend_delete_series_negative": (
        two_series_chart("column", legend_delete_series=[-1]),
        r"charts\['F2'\]: 'legend_delete_series' items must be non-negative integers, got int",
    ),
    "legend_delete_series_duplicate": (
        two_series_chart("column", legend_delete_series=[0, 0]),
        r"'legend_delete_series' lists index 0 twice",
    ),
    "legend_delete_series_not_list": (
        two_series_chart("column", legend_delete_series=0),
        r"charts\['F2'\]: 'legend_delete_series' must be a list, got int",
    ),
    "chart_area_unknown_key": (
        plain_chart("column", chart_area={"color": "red"}),
        r"charts\['F2'\]: 'chart_area': unknown option 'color'\. Valid: fill, line, border",
    ),
    "plot_area_bad_fill": (
        plain_chart("column", plot_area={"fill": {"color": "nope"}}),
        r"charts\['F2'\]: 'plot_area': 'fill': 'color': ",
    ),
    "show_empty_cells_as": (
        plain_chart("line", show_empty_cells_as="blank"),
        r"charts\['F2'\]: 'show_empty_cells_as': Unknown empty cells option 'blank'\. Valid: gaps, zero, connected",
    ),
    "show_hidden_data_type": (
        plain_chart("line", show_hidden_data="yes"),
        r"charts\['F2'\]: 'show_hidden_data' must be a bool, got str",
    ),
    "show_na_as_empty_cell_type": (
        plain_chart("line", show_na_as_empty_cell=1),
        r"charts\['F2'\]: 'show_na_as_empty_cell' must be a bool, got int",
    ),
    "up_down_bars_on_column": (
        two_series_chart("column", up_down_bars=True),
        r"charts\['F2'\]: 'up_down_bars' applies only to line and stock charts, not 'column'",
    ),
    "up_down_bars_unknown_key": (
        two_series_chart("line", up_down_bars={"positive": {}}),
        r"charts\['F2'\]: 'up_down_bars': unknown option 'positive'\. Valid: up, down",
    ),
    "up_down_bars_type": (
        two_series_chart("line", up_down_bars="yes"),
        r"charts\['F2'\]: 'up_down_bars' must be a bool or a dict, got str",
    ),
    "high_low_lines_on_area": (
        two_series_chart("area", high_low_lines=True),
        r"charts\['F2'\]: 'high_low_lines' applies only to line and stock charts, not 'area'",
    ),
    "high_low_lines_bad_line": (
        two_series_chart("line", high_low_lines={"width": -2}),
        r"charts\['F2'\]: 'high_low_lines': 'width' must not be negative, got -2",
    ),
    "drop_lines_on_column": (
        plain_chart("column", drop_lines=True),
        r"charts\['F2'\]: 'drop_lines' applies only to area, line and stock charts, not 'column'",
    ),
    "hole_size_range": (
        plain_chart("doughnut", hole_size=5),
        r"charts\['F2'\]: 'hole_size' must be in the range 10-90, got 5",
    ),
    "hole_size_on_pie": (
        plain_chart("pie", hole_size=50),
        r"charts\['F2'\]: 'hole_size' applies only to doughnut charts, not 'pie'",
    ),
    "rotation_range": (
        plain_chart("pie", rotation=361),
        r"charts\['F2'\]: 'rotation' must be in the range 0-360, got 361",
    ),
    "rotation_on_column": (
        plain_chart("column", rotation=10),
        r"charts\['F2'\]: 'rotation' applies only to pie and doughnut charts, not 'column'",
    ),
    "alt_text_too_long": (
        plain_chart("column", alt_text="x" * 256),
        r"charts\['F2'\]: 'alt_text' must be at most 255 characters, got 256",
    ),
    "alt_text_type": (
        plain_chart("column", alt_text=5),
        r"charts\['F2'\]: 'alt_text' must be a string, got int",
    ),
    "decorative_type": (
        plain_chart("column", decorative="yes"),
        r"charts\['F2'\]: 'decorative' must be a bool, got str",
    ),
    "object_movement": (
        plain_chart("column", object_movement="fixed"),
        r"charts\['F2'\]: 'object_movement': Unknown object movement 'fixed'\. Valid: "
        r"move_and_size, move_but_dont_size",
    ),
    "scale_width_zero": (
        plain_chart("column", scale_width=0),
        r"charts\['F2'\]: 'scale_width' must be greater than 0, got 0",
    ),
    "scale_height_nan": (
        plain_chart("column", scale_height=float("nan")),
        r"charts\['F2'\]: 'scale_height' must be a finite number, got NaN",
    ),
    # 480 px by default: 208.34 x 480 is just above 100,000 px.
    "scale_width_too_wide": (
        plain_chart("column", scale_width=208.34),
        r"charts\['F2'\]: 'scale_width' 208\.34 makes the chart 100003\.\d+ pixels wide; the most is 100000",
    ),
    # 288 px by default: 347.23 x 288 is just above 100,000 px.
    "scale_height_too_high": (
        plain_chart("column", scale_height=347.23),
        r"charts\['F2'\]: 'scale_height' 347\.23 makes the chart 100002\.\d+ pixels high; the most is 100000",
    ),
    "scale_width_counts_the_explicit_width": (
        plain_chart("column", width=1000, scale_width=100.01),
        r"charts\['F2'\]: 'scale_width' 100\.01 makes the chart 100010 pixels wide",
    ),
    "scale_width_counts_default_when_width_is_zero": (
        plain_chart("column", width=0, scale_width=208.34),
        r"'scale_width' 208\.34 makes the chart 100003\.\d+ pixels wide",
    ),
    "scale_height_counts_default_when_height_is_zero": (
        plain_chart("column", height=0, scale_height=347.23),
        r"'scale_height' 347\.23 makes the chart 100002\.\d+ pixels high",
    ),
    "values_range_outside_sheet": (
        plain_chart("line", values_range="Sheet1!A1048576:A1048577"),
        r"'values_range': .*exceeds Excel's last row",
    ),
    "title_font_without_title": (
        plain_chart("column", title_font={"size": 12}),
        r"charts\['F2'\]: 'title_font' needs 'title'",
    ),
    "title_overlay_without_title": (
        plain_chart("column", title_overlay=True),
        r"charts\['F2'\]: 'title_overlay' needs 'title'",
    ),
    "x_axis_name_font_without_name": (
        plain_chart("column", x_axis={"name_font": {"bold": True}}),
        r"charts\['F2'\]: 'x_axis': 'name_font' needs 'name' \(or 'x_axis_name' on the chart\)",
    ),
    "y_axis_name_font_with_the_other_legacy_name": (
        plain_chart("column", x_axis_name="Month", y_axis={"name_font": {"bold": True}}),
        r"charts\['F2'\]: 'y_axis': 'name_font' needs 'name' \(or 'y_axis_name' on the chart\)",
    ),
    "y2_axis_name_font_without_name": (
        secondary_chart("line", y2_axis={"name_font": {"bold": True}}),
        r"charts\['F2'\]: 'y2_axis': 'name_font' needs 'name'$",
    ),
    "data_table_with_false": (
        plain_chart("column", show_data_table=False, data_table={}),
        r"charts\['F2'\]: 'data_table' cannot be combined with 'show_data_table': False",
    ),
    "data_table_unknown_key": (
        plain_chart("column", data_table={"borders": True}),
        r"charts\['F2'\]: 'data_table': unknown option 'borders'\. Valid: show_horizontal_borders",
    ),
    "data_table_on_pie": (
        plain_chart("pie", data_table={}),
        r"charts\['F2'\]: 'data_table' applies only to area, bar, column, line and stock charts, not 'pie'",
    ),
    "combine_not_a_dict": (
        plain_chart("column", combine="line"),
        r"charts\['F2'\]: 'combine' must be a dict, got str",
    ),
    "combine_missing_type": (
        plain_chart("column", combine={"values": MARGIN}),
        r"charts\['F2'\]: 'combine': missing 'type' key",
    ),
    "combine_bad_type": (
        plain_chart("column", combine={"type": "spline", "values": MARGIN}),
        r"charts\['F2'\]: 'combine': 'type': Unknown chart type 'spline'",
    ),
    "combine_unknown_key": (
        plain_chart("column", combine={"type": "line", "values": MARGIN, "title": "x"}),
        r"charts\['F2'\]: 'combine': unknown option 'title'\. Valid: type",
    ),
    "combine_without_series": (
        plain_chart("column", combine={"type": "line"}),
        r"charts\['F2'\]: 'combine': chart series requires 'values_range', 'values', or 'data_range'",
    ),
    "combine_series_conflict": (
        plain_chart("column", combine={"type": "line", "values": MARGIN, "series": [{"values": COST}]}),
        r"charts\['F2'\]: 'combine': 'values' cannot be combined with 'series'",
    ),
    "combine_series_item_error": (
        plain_chart("column", combine={"type": "line", "series": [{"values": MARGIN, "gap": 10}]}),
        r"charts\['F2'\]: 'combine': series item 0: 'gap' applies only to bar and column charts, not 'line'",
    ),
    "combine_scatter_primary": (
        series_chart("scatter", extra={"combine": {"type": "line", "values": MARGIN}}),
        r"charts\['F2'\]: a 'scatter' chart cannot be the primary chart of a combined chart",
    ),
    "combine_pie_primary": (
        plain_chart("pie", combine={"type": "line", "values": MARGIN}),
        r"charts\['F2'\]: a 'pie' chart cannot be the primary chart of a combined chart",
    ),
    "combine_bar_secondary": (
        plain_chart("column", combine={"type": "bar", "values": MARGIN}),
        r"charts\['F2'\]: 'combine': a 'bar' chart cannot be combined with another chart",
    ),
    "combine_with_bar_not_secondary": (
        plain_chart("bar", combine={"type": "line", "values": MARGIN}),
        r"charts\['F2'\]: 'combine': a chart combined with a bar chart must put every series on the secondary axis",
    ),
}


class TestRefusedValues:
    """A bad value is refused with the option's context, before anything is saved."""

    @pytest.mark.parametrize("case", sorted(REFUSED))
    def test_refused(self, case: str, tmp_xlsx: str) -> None:
        """The call raises ConfigurationError with the expected message.

        Args:
            case: Key of ``REFUSED``.
            tmp_xlsx: Temporary workbook path.
        """
        chart, pattern = REFUSED[case]
        with pytest.raises(xlsxturbo.ConfigurationError, match=pattern):
            _write(tmp_xlsx, chart)


class TestCombinations:
    """Behaviour that a single fragment cannot show."""

    @pytest.mark.parametrize("chart", [
        series_chart("line", line={"transparency": 50}),
        plain_chart("line", y_axis={"major_gridlines_line": {"transparency": 50}}),
    ])
    def test_automatic_line_color_warns_when_opacity_cannot_be_applied(self, chart: Any, tmp_xlsx: str) -> None:
        """The export still succeeds with the original automatic color."""
        with pytest.warns(RuntimeWarning, match="line transparency is ignored with automatic color"):
            _write(tmp_xlsx, chart)
        assert "<a:alpha" not in _part(tmp_xlsx, CHART)

    def test_default_line_color_can_remain_opaque(self, tmp_xlsx: str) -> None:
        """Zero transparency preserves the line's default color and opacity."""
        _write(tmp_xlsx, series_chart("line", line={"width": 2}))
        opaque = _part(tmp_xlsx, CHART)
        _write(tmp_xlsx, series_chart("line", line={"width": 2, "transparency": 0}))
        assert _part(tmp_xlsx, CHART) == opaque

    def test_combined_series_is_numbered_after_the_primary_series(self, tmp_xlsx: str) -> None:
        """The combined chart's series continue the primary chart's index."""
        chart = two_series_chart(
            "column", combine={"type": "line", "series": [{"values": COST}]}
        )
        _write(tmp_xlsx, chart)
        xml = _part(tmp_xlsx, CHART)
        line_part = xml[xml.index("<c:lineChart>") :]
        assert '<c:idx val="2"/><c:order val="2"/>' in line_part

    def test_secondary_series_in_the_combined_chart_enables_y2_axis(self, tmp_xlsx: str) -> None:
        """A secondary series only in ``combine`` is enough for ``y2_axis``."""
        chart = plain_chart(
            "line",
            combine={"type": "area", "series": [{"values": COST, "secondary_axis": True}]},
            y2_axis={"min": 50},
        )
        _write(tmp_xlsx, chart)
        assert '<c:min val="50"/>' in _part(tmp_xlsx, CHART)

    def test_bold_false_differs_from_bold_unset(self, tmp_xlsx_factory: Any) -> None:
        """``bold: False`` writes ``b="0"``; leaving it out writes no ``b`` at all."""
        unset, off = tmp_xlsx_factory(), tmp_xlsx_factory()
        _write(unset, plain_chart("column", title="T", title_font={"size": 12}))
        _write(off, plain_chart("column", title="T", title_font={"size": 12, "bold": False}))
        assert 'b="0"' not in _part(unset, CHART)
        assert 'b="0"' in _part(off, CHART)

    def test_legend_delete_series_counts_trendlines(self, tmp_xlsx: str) -> None:
        """A trendline adds a legend entry, so its index is accepted."""
        chart = series_chart("line", extra={"legend_delete_series": [1]}, trendline={"type": "linear"})
        _write(tmp_xlsx, chart)
        assert '<c:legendEntry><c:idx val="1"/><c:delete val="1"/>' in _part(tmp_xlsx, CHART)

    def test_legend_delete_series_on_pie_is_not_bounded_by_series(self, tmp_xlsx: str) -> None:
        """A pie's legend entries are its slices, so index 3 of one series is valid."""
        _write(tmp_xlsx, plain_chart("pie", legend_delete_series=[3]))
        assert '<c:legendEntry><c:idx val="3"/><c:delete val="1"/>' in _part(tmp_xlsx, CHART)

    def test_none_values_mean_unset(self, tmp_xlsx_factory: Any) -> None:
        """Every new key given as None writes the same chart as leaving it out."""
        keys = [
            "x_axis", "y_axis", "x2_axis", "y2_axis", "title_font", "title_overlay", "show_title",
            "legend_font", "legend_overlay", "legend_delete_series", "chart_area", "plot_area",
            "show_empty_cells_as", "show_hidden_data", "show_na_as_empty_cell", "up_down_bars",
            "high_low_lines", "drop_lines", "hole_size", "rotation", "alt_text", "decorative",
            "object_movement", "scale_width", "scale_height", "data_table", "combine",
        ]
        series_keys = [
            "line", "border", "fill", "marker", "smooth", "data_labels", "trendline", "y_error_bars",
            "x_error_bars", "gap", "overlap", "secondary_axis", "invert_if_negative",
            "invert_if_negative_color", "points", "show_in_legend",
        ]
        plain, nones = tmp_xlsx_factory(), tmp_xlsx_factory()
        _write(plain, series_chart("column"))
        chart = series_chart("column", extra=dict.fromkeys(keys), **dict.fromkeys(series_keys))
        _write(nones, chart)
        assert _part(plain, CHART) == _part(nones, CHART)
        assert _part(plain, DRAWING) == _part(nones, DRAWING)

    def test_typed_options_check(self, tmp_xlsx: str) -> None:
        """The new keys type-check as ``ChartOptions`` and produce the chart they describe."""
        chart: ChartOptions = {
            "type": "line",
            "series": [
                {
                    "values_range": SALES,
                    "categories_range": CATS,
                    "line": {"color": "#1F77B4", "width": 2.25, "dash_type": "solid"},
                    "marker": {"type": "circle", "size": 6, "fill": {"color": "white"}},
                    "data_labels": {"show_value": True, "position": "above", "font": {"size": 8}},
                    "trendline": {"type": "linear", "display_equation": True},
                    "y_error_bars": {"type": "percentage", "value": 5, "end_cap": True},
                    "points": [None, {"fill": {"color": "red"}}],
                    "secondary_axis": False,
                    "show_in_legend": True,
                }
            ],
            "x_axis": {"name": "Month", "label_position": "low", "crossing": "automatic"},
            "y_axis": {"min": 0, "max": 200, "major_gridlines_line": {"color": "#DDDDDD"}, "crossing": 10},
            "title": "Sales",
            "title_font": {"name": "Arial", "size": 14, "bold": True},
            "legend_font": {"italic": True},
            "chart_area": {"border": {"none": True}},
            "plot_area": {"fill": {"color": "#FAFAFA", "transparency": 10}},
            "show_empty_cells_as": "gaps",
            "high_low_lines": False,
            "drop_lines": {"color": "gray"},
            "up_down_bars": {"up": {"fill": {"color": "green"}}},
            "object_movement": "move_and_size",
            "alt_text": "Sales",
            "data_table": {"show_legend_keys": False},
            "combine": {"type": "area", "values_range": COST},
        }
        xlsxturbo.df_to_xlsx(DF, tmp_xlsx, charts={"F2": chart})
        xml = _part(tmp_xlsx, CHART)
        assert re.search(r"<c:areaChart>.*Sheet1!\$D\$2:\$D\$5", xml, re.S)
        assert '<c:dLblPos val="t"/>' in xml


class TestChartSizeLimit:
    """A scale is refused when the scaled chart passes 100,000 pixels, before anything is written."""

    @pytest.mark.parametrize(
        ("chart", "to_col"),
        [
            # 208.33 x 480 = 99,998.4 px from F2 (col 5), at 64 px per column.
            (plain_chart("column", scale_width=208.33), 5 + 99998 // 64),
            (plain_chart("column", width=0, scale_width=208.33), 5 + 99998 // 64),
            (plain_chart("column", width=1000, scale_width=100), 5 + 100000 // 64),
        ],
    )
    def test_a_scale_just_inside_the_limit_is_written(self, chart: dict[str, Any], to_col: int, tmp_xlsx: str) -> None:
        """A scaled width up to 100,000 px is accepted and anchors where that width ends.

        Args:
            chart: The chart option dict.
            to_col: The column the chart's right edge falls in.
            tmp_xlsx: Temporary workbook path.
        """
        _write(tmp_xlsx, chart)
        assert f"<xdr:to><xdr:col>{to_col}</xdr:col>" in _part(tmp_xlsx, DRAWING)

    def test_a_scale_just_inside_the_height_limit_is_written(self, tmp_xlsx: str) -> None:
        """347.22 x 288 = 99,999.4 px high is accepted: 4999 rows of 20 px below row 2."""
        _write(tmp_xlsx, plain_chart("column", scale_height=347.22))
        assert f"<xdr:row>{1 + 99999 // 20}</xdr:row>" in _part(tmp_xlsx, DRAWING)

    def test_a_huge_scale_is_refused_at_once(self, tmp_path: Path) -> None:
        """scale_width=1e10 is refused before the writer's column walk, which took 48 s for it.

        Run in a child process with a 20 s limit, so a regression fails this test
        instead of stalling the suite; a larger scale would stall it for hours.
        """
        code = (
            "import pandas as pd, xlsxturbo, sys\n"
            "try:\n"
            "    xlsxturbo.df_to_xlsx(pd.DataFrame({'a': [1, 2]}), sys.argv[1], charts={'C2': {\n"
            "        'type': 'column', 'values_range': 'Sheet1!$A$2:$A$3', 'scale_width': 1e10}})\n"
            "except xlsxturbo.ConfigurationError as e:\n"
            "    print(e)\n"
        )
        result = subprocess.run(  # noqa: S603 - the interpreter running this suite, no shell
            [sys.executable, "-c", code, str(tmp_path / "chart.xlsx")],
            capture_output=True, text=True, timeout=20, check=True,
        )
        assert re.search(r"charts\['C2'\]: 'scale_width' 10000000000 makes the chart \S+ pixels wide", result.stdout)


class TestNameFontWithALegacyName:
    """The chart's x_axis_name counts as the axis title for the x axis name_font."""

    def test_name_font_styles_the_legacy_title(self, tmp_xlsx_factory: Any) -> None:
        """x_axis_name plus x_axis name_font writes the font inside the axis title."""
        styled, control = tmp_xlsx_factory(), tmp_xlsx_factory()
        _write(styled, plain_chart("column", x_axis_name="Month", x_axis={"name_font": {"color": "#112233"}}))
        _write(control, plain_chart("column", x_axis_name="Month"))
        title = re.search(r"<c:catAx>.*?<c:title>(.*?)</c:title>", _part(styled, CHART), re.S)
        assert title is not None
        assert '<a:srgbClr val="112233"/>' in title.group(1)
        assert "112233" not in _part(control, CHART)


class TestMoveAndSizeAfter:
    """move_and_size_after writes the anchor move_and_size writes, and differs over a hidden column.

    Both have no editAs attribute. The writer counts a hidden column as zero
    pixels wide for move_and_size and at its full width for
    move_and_size_after, so a chart over hidden column B ends one column
    earlier with move_and_size_after.
    """

    def test_it_differs_from_move_and_size_only_over_a_hidden_column(self, tmp_xlsx_factory: Any) -> None:
        """Same anchor tag; with column B hidden the right edge is one column apart."""
        drawings = {}
        for movement in ("move_and_size", "move_and_size_after"):
            path = tmp_xlsx_factory()
            chart: Any = plain_chart("column", object_movement=movement)
            xlsxturbo.df_to_xlsx(DF, path, charts={"A7": chart}, column_widths={1: 0})
            drawings[movement] = _part(path, DRAWING)
        for drawing in drawings.values():
            assert "<xdr:twoCellAnchor>" in drawing
        # 480 px from A7 at 64 px per column, B counted as 0 px or as 64 px.
        assert "<xdr:to><xdr:col>8</xdr:col><xdr:colOff>304800</xdr:colOff>" in drawings["move_and_size"]
        assert "<xdr:to><xdr:col>7</xdr:col><xdr:colOff>304800</xdr:colOff>" in drawings["move_and_size_after"]


@pytest.mark.parametrize("chart", [
    plain_chart("column", title="'!A1"),
    plain_chart("column", x_axis_name="='!A1"),
    plain_chart("column", y_axis_name="'!A1"),
    plain_chart("column", x_axis={"name": "'!A1"}),
    series_chart("column", name="'!A1"),
])
def test_unpaired_sheet_quote_in_chart_name(tmp_xlsx: str, chart: dict[str, Any]) -> None:
    """A malformed sheet reference must not panic inside the writer."""
    with pytest.raises(xlsxturbo.ConfigurationError, match="sheet quote"):
        _write(tmp_xlsx, chart)


def test_combined_scatter_requires_x_values(tmp_xlsx: str) -> None:
    """The child chart needs its own X range, even if the parent has one."""
    child = {"type": "scatter", "values": MARGIN}
    with pytest.raises(xlsxturbo.ConfigurationError, match=r"combine.*categories"):
        _write(tmp_xlsx, plain_chart("column", combine=child))
    child["categories"] = SALES
    _write(tmp_xlsx, plain_chart("column", combine=child, title="'Sheet1'!A1"))
    assert f"<c:xVal><c:numRef><c:f>{SALES}</c:f>" in _part(tmp_xlsx, CHART)


@pytest.mark.parametrize("address", ["A0", "CRXQ1", "A1048577", "A4294967297"])
@pytest.mark.parametrize("key", ["title", "x_axis_name"])
def test_chart_names_cannot_wrap_to_a1(tmp_xlsx: str, key: str, address: str) -> None:
    """A bad title reference must never silently select A1."""
    with pytest.raises(xlsxturbo.ConfigurationError, match="chart name"):
        _write(tmp_xlsx, plain_chart("column", **{key: f"Sheet1!{address}"}))


def test_chart_title_reference_and_literal(tmp_xlsx: str) -> None:
    """A valid reference stays linked and punctuation stays literal."""
    _write(tmp_xlsx, plain_chart("column", title="Sheet1!XFD1048576", x_axis_name="Wow!2026"))
    xml = _part(tmp_xlsx, CHART)
    assert "<c:f>Sheet1!$XFD$1048576</c:f>" in xml
    assert "Wow!2026" in xml


@pytest.mark.parametrize("title", ["!A0", "=!A0", "''!A0"])
def test_empty_sheet_prefix_is_literal(tmp_xlsx: str, title: str) -> None:
    """No sheet means the writer displays the title as plain text."""
    _write(tmp_xlsx, plain_chart("column", title=title))
    assert f"<a:t>{title}</a:t>" in _part(tmp_xlsx, CHART)
