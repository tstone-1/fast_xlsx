//! The styling keys of one chart series: line and fill, marker, data labels,
//! trendline, error bars, per-point formats and the rest.

use super::format::{
    color_field, enum_field, font_field, format_dict, format_field, int_in_range, is_set,
    sub_context,
};
use super::kind::{Family, Kind};
use crate::types::{pytype_name, OptionMap};
use pyo3::prelude::*;
use rust_xlsxwriter::{
    ChartDataLabel, ChartDataLabelPosition, ChartErrorBars, ChartErrorBarsDirection,
    ChartErrorBarsType, ChartMarker, ChartMarkerType, ChartPoint, ChartSeries, ChartTrendline,
    ChartTrendlineType,
};

/// The styling keys a series item accepts beside its ranges and name.
pub(super) const SERIES_STYLE_KEYS: &[&str] = &[
    "line",
    "border",
    "fill",
    "marker",
    "smooth",
    "data_labels",
    "trendline",
    "y_error_bars",
    "x_error_bars",
    "gap",
    "overlap",
    "secondary_axis",
    "invert_if_negative",
    "invert_if_negative_color",
    "points",
    "show_in_legend",
];

/// What the chart needs to know about a series after it is styled.
#[derive(Default)]
pub(super) struct SeriesInfo {
    pub(super) secondary: bool,
    pub(super) trendline: bool,
}

/// Apply the styling keys of one series. `points` is the number of points in
/// its values range, when the range is a plain one.
pub(super) fn apply_series_style(
    series: &mut ChartSeries,
    view: &OptionMap<'_, '_>,
    kind: Kind,
    points: Option<usize>,
) -> Result<SeriesInfo, String> {
    let ctx = view.context().to_string();
    let mut info = SeriesInfo::default();

    if let Some(mut format) = format_field(view)? {
        series.set_format(&mut format);
    }

    if let Some(map) = view.dict("marker")? {
        kind.require(
            &ctx,
            "marker",
            &[Family::Line, Family::Scatter, Family::Radar, Family::Stock],
            "line, scatter, radar and stock",
        )?;
        let marker = parse_marker(view, &map)?;
        series.set_marker(&marker);
    }

    if let Some(smooth) = view.bool("smooth")? {
        kind.require(
            &ctx,
            "smooth",
            &[Family::Line, Family::Scatter],
            "line and scatter",
        )?;
        series.set_smooth(smooth);
    }

    if let Some(map) = view.dict("data_labels")? {
        let label = parse_data_labels(view, &map, kind)?;
        series.set_data_label(&label);
    }

    if let Some(map) = view.dict("trendline")? {
        if kind.stacked {
            return Err(format!(
                "{}: 'trendline' is not available on a stacked chart ('{}')",
                ctx, kind.name
            ));
        }
        kind.require(
            &ctx,
            "trendline",
            &[
                Family::Area,
                Family::Bar,
                Family::Column,
                Family::Line,
                Family::Scatter,
            ],
            "area, bar, column, line and scatter",
        )?;
        let trendline = parse_trendline(points, view, &map)?;
        series.set_trendline(&trendline);
        info.trendline = true;
    }

    // rust_xlsxwriter writes the x error bars of a bar chart and of a
    // scatter chart only, and the y error bars of every other type but bar,
    // including pie and radar charts whose series have no place for them.
    if let Some(map) = view.dict("y_error_bars")? {
        kind.require(
            &ctx,
            "y_error_bars",
            &[
                Family::Area,
                Family::Column,
                Family::Line,
                Family::Scatter,
                Family::Stock,
            ],
            "area, column, line, scatter and stock",
        )?;
        let bars = parse_error_bars(view, "y_error_bars", &map)?;
        series.set_y_error_bars(&bars);
    }
    if let Some(map) = view.dict("x_error_bars")? {
        kind.require(
            &ctx,
            "x_error_bars",
            &[Family::Bar, Family::Scatter],
            "bar and scatter",
        )?;
        let bars = parse_error_bars(view, "x_error_bars", &map)?;
        series.set_x_error_bars(&bars);
    }

    let bar_like = &[Family::Bar, Family::Column];
    if let Some(gap) = int_in_range(view, "gap", 0, 500)? {
        kind.require(&ctx, "gap", bar_like, "bar and column")?;
        series.set_gap(gap as u16);
    }
    if let Some(overlap) = int_in_range(view, "overlap", -100, 100)? {
        kind.require(&ctx, "overlap", bar_like, "bar and column")?;
        series.set_overlap(overlap as i8);
    }

    if let Some(secondary) = view.bool("secondary_axis")? {
        if kind.is_pie_like() || kind.family == Family::Radar {
            return Err(format!(
                "{}: 'secondary_axis' is not available on a '{}' chart",
                ctx, kind.name
            ));
        }
        series.set_secondary_axis(secondary);
        info.secondary = secondary;
    }

    let invert = view.bool("invert_if_negative")?;
    let invert_color = color_field(view, "invert_if_negative_color")?;
    if invert.is_some() || invert_color.is_some() {
        let key = if invert.is_some() {
            "invert_if_negative"
        } else {
            "invert_if_negative_color"
        };
        kind.require(&ctx, key, bar_like, "bar and column")?;
    }
    if invert == Some(false) && invert_color.is_some() {
        return Err(format!(
            "{}: 'invert_if_negative_color' is set but 'invert_if_negative' is False",
            ctx
        ));
    }
    if let Some(color) = invert_color {
        series.set_invert_if_negative_color(color);
    } else if invert == Some(true) {
        series.set_invert_if_negative();
    }

    if let Some(list) = view.list("points")? {
        let Some(count) = points else {
            return Err(format!(
                "{}: 'points' needs a plain cell range in the values range, \
                 so the number of points is known",
                ctx
            ));
        };
        if list.len() > count {
            return Err(format!(
                "{}: 'points' has {} items but the series has {} points",
                ctx,
                list.len(),
                count
            ));
        }
        let mut chart_points = Vec::with_capacity(list.len());
        for (idx, item) in list.iter().enumerate() {
            if item.is_none() {
                chart_points.push(ChartPoint::new());
                continue;
            }
            let item_ctx = format!("{}: 'points' item {}", ctx, idx);
            let dict = item.cast::<pyo3::types::PyDict>().map_err(|_| {
                format!(
                    "{}: must be a dict or None, got {}",
                    item_ctx,
                    pytype_name(item)
                )
            })?;
            let map = crate::types::pydict_to_hashmap_str(dict, &item_ctx)?;
            let mut format = format_dict(view.py(), &map, item_ctx, &["fill", "line", "border"])?;
            chart_points.push(ChartPoint::new().set_format(&mut format));
        }
        series.set_points(&chart_points);
    }

    if view.bool("show_in_legend")? == Some(false) {
        series.delete_from_legend(true);
    }

    Ok(info)
}

const MARKER_KEYS: &[&str] = &["type", "size", "line", "border", "fill"];

const MARKER_TYPES: &[(&str, Option<ChartMarkerType>)] = &[
    ("automatic", None),
    ("none", None),
    ("square", Some(ChartMarkerType::Square)),
    ("diamond", Some(ChartMarkerType::Diamond)),
    ("triangle", Some(ChartMarkerType::Triangle)),
    ("x", Some(ChartMarkerType::X)),
    ("star", Some(ChartMarkerType::Star)),
    ("short_dash", Some(ChartMarkerType::ShortDash)),
    ("long_dash", Some(ChartMarkerType::LongDash)),
    ("circle", Some(ChartMarkerType::Circle)),
    ("plus", Some(ChartMarkerType::PlusSign)),
];

fn parse_marker(
    parent: &OptionMap<'_, '_>,
    map: &std::collections::HashMap<String, pyo3::Py<pyo3::PyAny>>,
) -> Result<ChartMarker, String> {
    let view = OptionMap::new(parent.py(), map, sub_context(parent, "marker"));
    view.reject_unknown(MARKER_KEYS)?;
    let type_name = view.required_string("type")?;
    let marker_type = super::format::parse_enum(&type_name, MARKER_TYPES, "marker type")
        .map_err(|e| format!("{}: 'type': {}", view.context(), e))?;
    let lower = type_name.to_lowercase();

    let mut marker = ChartMarker::new();
    if lower == "automatic" || lower == "none" {
        if let Some(key) = ["size", "line", "border", "fill"]
            .iter()
            .find(|k| is_set(&view, k))
        {
            return Err(format!(
                "{}: '{}' cannot be combined with 'type': '{}'",
                view.context(),
                key,
                lower
            ));
        }
        if lower == "automatic" {
            marker.set_automatic();
        } else {
            marker.set_none();
        }
        return Ok(marker);
    }
    if let Some(t) = marker_type {
        marker.set_type(t);
    }
    // Excel's marker size range; the writer ignores anything else silently.
    if let Some(size) = int_in_range(&view, "size", 2, 72)? {
        marker.set_size(size as u8);
    }
    if let Some(mut format) = format_field(&view)? {
        marker.set_format(&mut format);
    }
    Ok(marker)
}

const DATA_LABEL_KEYS: &[&str] = &[
    "show_value",
    "show_category",
    "show_series_name",
    "show_percentage",
    "show_leader_lines",
    "show_legend_key",
    "position",
    "num_format",
    "font",
    "separator",
    "line",
    "border",
    "fill",
];

const POSITIONS: &[(&str, ChartDataLabelPosition)] = &[
    ("center", ChartDataLabelPosition::Center),
    ("right", ChartDataLabelPosition::Right),
    ("left", ChartDataLabelPosition::Left),
    ("above", ChartDataLabelPosition::Above),
    ("below", ChartDataLabelPosition::Below),
    ("inside_base", ChartDataLabelPosition::InsideBase),
    ("inside_end", ChartDataLabelPosition::InsideEnd),
    ("outside_end", ChartDataLabelPosition::OutsideEnd),
    ("best_fit", ChartDataLabelPosition::BestFit),
];

/// The label positions Excel offers for a chart type. Excel repairs a file
/// whose label position its chart type has no place for, so anything else is
/// refused. rust_xlsxwriter's own table, narrowed where Excel's dialog offers
/// less: no `outside_end` on a stacked bar or column, and no position on a
/// doughnut.
fn label_positions(kind: Kind) -> &'static [&'static str] {
    match kind.family {
        Family::Line | Family::Scatter | Family::Stock => {
            &["center", "right", "left", "above", "below"]
        }
        Family::Bar | Family::Column if kind.stacked => &["center", "inside_base", "inside_end"],
        Family::Bar | Family::Column => &["center", "inside_base", "inside_end", "outside_end"],
        Family::Pie => &["center", "inside_end", "outside_end", "best_fit"],
        Family::Area | Family::Radar => &["center"],
        Family::Doughnut => &[],
    }
}

fn parse_data_labels(
    parent: &OptionMap<'_, '_>,
    map: &std::collections::HashMap<String, pyo3::Py<pyo3::PyAny>>,
    kind: Kind,
) -> Result<ChartDataLabel, String> {
    let view = OptionMap::new(parent.py(), map, sub_context(parent, "data_labels"));
    view.reject_unknown(DATA_LABEL_KEYS)?;
    let ctx = view.context().to_string();

    let mut label = ChartDataLabel::new();
    if view.bool("show_value")?.unwrap_or(false) {
        label.show_value();
    }
    if view.bool("show_category")?.unwrap_or(false) {
        label.show_category_name();
    }
    if view.bool("show_series_name")?.unwrap_or(false) {
        label.show_series_name();
    }
    if let Some(pct) = view.bool("show_percentage")? {
        if !kind.is_pie_like() {
            return Err(format!(
                "{}: 'show_percentage' applies only to pie and doughnut charts, not '{}'",
                ctx, kind.name
            ));
        }
        if pct {
            label.show_percentage();
        }
    }
    if view.bool("show_leader_lines")?.unwrap_or(false) {
        label.show_leader_lines();
    }
    if view.bool("show_legend_key")?.unwrap_or(false) {
        label.show_legend_key();
    }
    if let Some(position) = view.string("position")? {
        let parsed = super::format::parse_enum(&position, POSITIONS, "label position")
            .map_err(|e| format!("{}: 'position': {}", ctx, e))?;
        let allowed = label_positions(kind);
        if !allowed.contains(&position.to_lowercase().as_str()) {
            return Err(if allowed.is_empty() {
                format!(
                    "{}: 'position' is not available on a '{}' chart",
                    ctx, kind.name
                )
            } else {
                format!(
                    "{}: 'position' '{}' is not available on a '{}' chart. Valid: {}",
                    ctx,
                    position,
                    kind.name,
                    allowed.join(", ")
                )
            });
        }
        label.set_position(parsed);
    }
    if let Some(num_format) = view.string("num_format")? {
        label.set_num_format(num_format);
    }
    if let Some(font) = font_field(&view, "font")? {
        label.set_font(&font);
    }
    if let Some(sep) = view.string("separator")? {
        let ch = match sep.as_str() {
            "," | ";" | "." | "\n" | " " => sep.chars().next().expect("one character"),
            _ => {
                return Err(format!(
                    "{}: 'separator' must be one of ',', ';', '.', '\\n' or ' ', got {:?}",
                    ctx, sep
                ))
            }
        };
        label.set_separator(ch);
    }
    if let Some(mut format) = format_field(&view)? {
        label.set_format(&mut format);
    }
    Ok(label)
}

const TRENDLINE_KEYS: &[&str] = &[
    "type",
    "order",
    "period",
    "name",
    "forward",
    "backward",
    "intercept",
    "display_equation",
    "display_r_squared",
    "label_font",
    "line",
    "show_in_legend",
];

fn parse_trendline(
    points: Option<usize>,
    parent: &OptionMap<'_, '_>,
    map: &std::collections::HashMap<String, pyo3::Py<pyo3::PyAny>>,
) -> Result<ChartTrendline, String> {
    let view = OptionMap::new(parent.py(), map, sub_context(parent, "trendline"));
    view.reject_unknown(TRENDLINE_KEYS)?;
    let ctx = view.context().to_string();

    let type_name = view.required_string("type")?.to_lowercase();
    let order_given = is_set(&view, "order");
    let period_given = is_set(&view, "period");
    if order_given && type_name != "polynomial" {
        return Err(format!(
            "{}: 'order' applies only to a 'polynomial' trendline",
            ctx
        ));
    }
    if period_given && type_name != "moving_average" {
        return Err(format!(
            "{}: 'period' applies only to a 'moving_average' trendline",
            ctx
        ));
    }
    let trend = match type_name.as_str() {
        "linear" => ChartTrendlineType::Linear,
        "exponential" => ChartTrendlineType::Exponential,
        "logarithmic" => ChartTrendlineType::Logarithmic,
        "power" => ChartTrendlineType::Power,
        "polynomial" => {
            let order = int_in_range(&view, "order", 2, 6)?
                .ok_or_else(|| format!("{}: a 'polynomial' trendline needs 'order'", ctx))?;
            ChartTrendlineType::Polynomial(order as u8)
        }
        "moving_average" => {
            let period = int_in_range(&view, "period", 2, 255)?
                .ok_or_else(|| format!("{}: a 'moving_average' trendline needs 'period'", ctx))?;
            if let Some(count) = points.filter(|&n| period as usize >= n) {
                return Err(format!(
                    "{ctx}: 'period' must be less than the number of data points ({count}), got {period}"
                ));
            }
            ChartTrendlineType::MovingAverage(period as u8)
        }
        _ => {
            return Err(format!(
                "{}: 'type': Unknown trendline type '{}'. Valid: linear, exponential, \
                 logarithmic, polynomial, power, moving_average",
                ctx, type_name
            ))
        }
    };
    let is_moving = type_name == "moving_average";

    let mut trendline = ChartTrendline::new();
    trendline.set_type(trend);
    if let Some(name) = view.string("name")? {
        trendline.set_name(name);
    }
    for key in ["forward", "backward"] {
        if let Some(period) = view.non_negative_f64(key)? {
            if is_moving {
                return Err(format!(
                    "{}: '{}' is not available on a 'moving_average' trendline",
                    ctx, key
                ));
            }
            if key == "forward" {
                trendline.set_forward_period(period);
            } else {
                trendline.set_backward_period(period);
            }
        }
    }
    if let Some(intercept) = view.finite_f64("intercept")? {
        if !matches!(type_name.as_str(), "linear" | "exponential" | "polynomial") {
            return Err(format!(
                "{}: 'intercept' applies only to a linear, exponential or polynomial trendline",
                ctx
            ));
        }
        if type_name == "exponential" && intercept <= 0.0 {
            return Err(format!(
                "{}: 'intercept' of an exponential trendline must be greater than 0, got {}",
                ctx, intercept
            ));
        }
        trendline.set_intercept(intercept);
    }
    let equation = view.bool("display_equation")?.unwrap_or(false);
    let r_squared = view.bool("display_r_squared")?.unwrap_or(false);
    if is_moving && (equation || r_squared) {
        return Err(format!(
            "{}: a 'moving_average' trendline has no equation or R-squared value to display",
            ctx
        ));
    }
    trendline.display_equation(equation);
    trendline.display_r_squared(r_squared);
    if let Some(font) = font_field(&view, "label_font")? {
        if !(equation || r_squared) {
            return Err(format!(
                "{}: 'label_font' needs 'display_equation' or 'display_r_squared'",
                ctx
            ));
        }
        trendline.set_label_font(&font);
    }
    if let Some(mut format) = format_field(&view)? {
        trendline.set_format(&mut format);
    }
    if view.bool("show_in_legend")? == Some(false) {
        trendline.delete_from_legend(true);
    }
    Ok(trendline)
}

const ERROR_BAR_KEYS: &[&str] = &[
    "type",
    "value",
    "plus_values",
    "minus_values",
    "direction",
    "end_cap",
    "line",
];

const DIRECTIONS: &[(&str, ChartErrorBarsDirection)] = &[
    ("both", ChartErrorBarsDirection::Both),
    ("plus", ChartErrorBarsDirection::Plus),
    ("minus", ChartErrorBarsDirection::Minus),
];

fn parse_error_bars(
    parent: &OptionMap<'_, '_>,
    key: &str,
    map: &std::collections::HashMap<String, pyo3::Py<pyo3::PyAny>>,
) -> Result<ChartErrorBars, String> {
    let view = OptionMap::new(parent.py(), map, sub_context(parent, key));
    view.reject_unknown(ERROR_BAR_KEYS)?;
    let ctx = view.context().to_string();

    let type_name = view.required_string("type")?.to_lowercase();
    let needs_value = matches!(
        type_name.as_str(),
        "fixed" | "percentage" | "standard_deviation"
    );
    let value = view.finite_f64("value")?;
    if !needs_value && value.is_some() {
        return Err(format!(
            "{}: 'value' does not apply to '{}' error bars",
            ctx, type_name
        ));
    }
    let custom = type_name == "custom";
    if !custom {
        if let Some(k) = ["plus_values", "minus_values"]
            .iter()
            .find(|k| is_set(&view, k))
        {
            return Err(format!(
                "{}: '{}' applies only to 'custom' error bars",
                ctx, k
            ));
        }
    }
    let need = |v: Option<f64>| {
        v.ok_or_else(|| format!("{}: '{}' error bars need 'value'", ctx, type_name))
    };
    let bar_type = match type_name.as_str() {
        "fixed" => {
            let v = need(value)?;
            // The writer refuses these on stderr only and writes the default.
            if v <= 0.0 {
                return Err(format!(
                    "{}: 'value' of 'fixed' error bars must be greater than 0, got {}",
                    ctx, v
                ));
            }
            ChartErrorBarsType::FixedValue(v)
        }
        "percentage" | "standard_deviation" => {
            let v = need(value)?;
            if v < 0.0 {
                return Err(format!(
                    "{}: 'value' of '{}' error bars must not be negative, got {}",
                    ctx, type_name, v
                ));
            }
            if type_name == "percentage" {
                ChartErrorBarsType::Percentage(v)
            } else {
                ChartErrorBarsType::StandardDeviation(v)
            }
        }
        "standard_error" => ChartErrorBarsType::StandardError,
        "custom" => {
            let plus = view.string("plus_values")?;
            let minus = view.string("minus_values")?;
            let (Some(plus), Some(minus)) = (plus, minus) else {
                return Err(format!(
                    "{}: 'custom' error bars need both 'plus_values' and 'minus_values'",
                    ctx
                ));
            };
            let (plus, _) = super::chart_range(&ctx, "plus_values", &plus)?;
            let (minus, _) = super::chart_range(&ctx, "minus_values", &minus)?;
            ChartErrorBarsType::Custom(plus, minus)
        }
        _ => {
            return Err(format!(
                "{}: 'type': Unknown error bar type '{}'. Valid: fixed, percentage, \
                 standard_deviation, standard_error, custom",
                ctx, type_name
            ))
        }
    };

    let mut bars = ChartErrorBars::new();
    bars.set_type(bar_type);
    if let Some(d) = enum_field(&view, "direction", DIRECTIONS, "error bar direction")? {
        bars.set_direction(d);
    }
    if let Some(cap) = view.bool("end_cap")? {
        bars.set_end_cap(cap);
    }
    if let Some(mut format) = format_field(&view)? {
        bars.set_format(&mut format);
    }
    Ok(bars)
}
