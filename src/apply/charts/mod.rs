//! Native Excel chart application helpers.
//!
//! `mod.rs` builds the chart and its series; `series.rs` styles one series,
//! `axis.rs` applies the four axis dicts, `extras.rs` the remaining
//! chart-level keys, `format.rs` parses the sub-shapes they share (font, line,
//! fill) and `kind.rs` says which options a chart type supports.

mod axis;
mod extras;
mod format;
mod kind;
mod series;

use super::chart_ranges::qualified_range;
use crate::parse::{parse_cell_ref, WithOptionContext};
use crate::types::{pydict_to_hashmap_str, ChartConfig, OptionMap};
use indexmap::IndexMap;
use kind::{Family, Kind};
use pyo3::prelude::*;
use rust_xlsxwriter::{
    Chart, ChartDataTable, ChartLegendPosition, ChartRange, ChartType, Worksheet,
};
use series::{apply_series_style, SeriesInfo, SERIES_STYLE_KEYS};
use std::collections::HashMap;

fn parse_chart_type(chart_type: &str) -> Result<ChartType, String> {
    match chart_type.to_lowercase().as_str() {
        "area" => Ok(ChartType::Area),
        "area_stacked" | "stacked_area" => Ok(ChartType::AreaStacked),
        "area_percent_stacked" | "percent_stacked_area" => Ok(ChartType::AreaPercentStacked),
        "bar" => Ok(ChartType::Bar),
        "bar_stacked" | "stacked_bar" => Ok(ChartType::BarStacked),
        "bar_percent_stacked" | "percent_stacked_bar" => Ok(ChartType::BarPercentStacked),
        "column" | "col" => Ok(ChartType::Column),
        "column_stacked" | "stacked_column" => Ok(ChartType::ColumnStacked),
        "column_percent_stacked" | "percent_stacked_column" => {
            Ok(ChartType::ColumnPercentStacked)
        }
        "doughnut" | "donut" => Ok(ChartType::Doughnut),
        "line" => Ok(ChartType::Line),
        "line_stacked" | "stacked_line" => Ok(ChartType::LineStacked),
        "line_percent_stacked" | "percent_stacked_line" => Ok(ChartType::LinePercentStacked),
        "pie" => Ok(ChartType::Pie),
        "radar" => Ok(ChartType::Radar),
        "radar_with_markers" => Ok(ChartType::RadarWithMarkers),
        "radar_filled" => Ok(ChartType::RadarFilled),
        "scatter" => Ok(ChartType::Scatter),
        "scatter_straight" => Ok(ChartType::ScatterStraight),
        "scatter_straight_with_markers" => Ok(ChartType::ScatterStraightWithMarkers),
        "scatter_smooth" => Ok(ChartType::ScatterSmooth),
        "scatter_smooth_with_markers" => Ok(ChartType::ScatterSmoothWithMarkers),
        "stock" => Ok(ChartType::Stock),
        _ => Err(format!(
            "Unknown chart type '{}'. Valid: area, bar, column, doughnut, line, pie, radar, scatter, stock and stacked variants",
            chart_type
        )),
    }
}

fn parse_legend_position(position: &str) -> Result<ChartLegendPosition, String> {
    match position.to_lowercase().as_str() {
        "right" => Ok(ChartLegendPosition::Right),
        "left" => Ok(ChartLegendPosition::Left),
        "top" => Ok(ChartLegendPosition::Top),
        "bottom" => Ok(ChartLegendPosition::Bottom),
        "top_right" | "topright" => Ok(ChartLegendPosition::TopRight),
        _ => Err(format!(
            "Unknown legend position '{}'. Valid: right, left, top, bottom, top_right",
            position
        )),
    }
}

/// Mirror the writer's reference detection so punctuation in literal titles
/// stays literal. Validate before it strips quotes and converts columns to u16.
fn chart_name<'a>(context: &str, name: &'a str) -> Result<&'a str, String> {
    let Some((sheet, address)) = name.split_once('!') else {
        return Ok(name);
    };
    if name.starts_with("=(") || (name.starts_with('=') && name.contains('[')) {
        return Ok(name);
    }
    let address = address.replace('$', "");
    if address.starts_with(|c: char| c.is_ascii_uppercase())
        && address.ends_with(|c: char| c.is_ascii_digit())
        && address
            .bytes()
            .all(|c| c.is_ascii_uppercase() || c.is_ascii_digit() || c == b':')
    {
        if matches!(sheet, "" | "=" | "''" | "=''") {
            return Ok(name);
        }
        if matches!(sheet, "'" | "='") {
            return Err(format!("{context}: unpaired sheet quote in chart name"));
        }
        crate::parse::parse_anchored_range(&address)
            .map_err(|e| format!("{context}: chart name: {e}"))?;
    }
    Ok(name)
}

/// Look up the first of `keys` that is present in `config`, returning the
/// matching key name alongside its string value so callers can report which
/// key a validation error applies to.
///
/// Every key in `keys` is probed — not just up to the first present one —
/// so a malformed alias later in priority order (e.g. `values` holding an
/// int while `values_range` is already a valid string) still raises its type
/// error instead of being silently skipped because an earlier alias won.
fn first_present_string_field(
    view: &OptionMap<'_, '_>,
    keys: &[&'static str],
) -> Result<Option<(&'static str, String)>, String> {
    let mut found: Option<(&'static str, String)> = None;
    for &key in keys {
        let value = view.string(key)?;
        if found.is_none() {
            if let Some(v) = value {
                found = Some((key, v));
            }
        }
    }
    Ok(found)
}

/// Parse ordinary qualified ranges into coordinates. The writer's string parser
/// silently drops categories with lowercase column letters or a '!' in the sheet name.
///
/// `context` prefixes every message (`charts['D2']`). The second value is the
/// number of points the range holds, counted the way the writer counts them
/// (the longer side), or `None` for a formula range the writer stores verbatim.
pub(super) fn chart_range(
    context: &str,
    key: &str,
    value: &str,
) -> Result<(ChartRange, Option<usize>), String> {
    // The writer stores multi-area and structured formula references verbatim.
    if value.contains('!')
        && (value.starts_with("=(") || (value.starts_with('=') && value.contains('[')))
    {
        return Ok((ChartRange::new_from_string(value), None));
    }
    let (range, rows, columns) = qualified_range(context, key, value)?;
    Ok((range, Some(rows.max(columns))))
}

/// Add one series. `context` is the chart's (`charts['D2']`, or
/// `charts['D2']: 'combine'`), used for the range messages exactly as before
/// the styling keys existed; `view` is the series item's own view, whose
/// context the styling keys report. `styled` is false for the chart-level
/// single-series form, which takes no styling keys.
fn add_chart_series(
    chart: &mut Chart,
    context: &str,
    view: &OptionMap<'_, '_>,
    default_categories: Option<&ChartRange>,
    kind: Kind,
    styled: bool,
) -> Result<SeriesInfo, String> {
    let (values_key, values) =
        first_present_string_field(view, &["values_range", "values", "data_range"])?.ok_or_else(
            || {
                format!(
                    "{}: chart series requires 'values_range', 'values', or 'data_range'",
                    context
                )
            },
        )?;
    let (values, points) = chart_range(context, values_key, &values)?;

    // Categories are optional; only validate sheet-qualification when a
    // categories range is actually present (explicit or via the chart-level
    // default, which was already validated when it was computed).
    let categories = first_present_string_field(view, &["categories_range", "categories"])?
        .map(|(key, value)| chart_range(context, key, &value).map(|(r, _)| r))
        .transpose()?;

    let name = view.string("name")?.or(view.string("series_name")?);

    let series = chart.add_series().set_values(&values);
    if let Some(cat) = categories.as_ref().or(default_categories) {
        series.set_categories(cat);
    }
    if let Some(series_name) = name {
        series.set_name(chart_name(context, &series_name)?);
    }

    if styled {
        apply_series_style(series, view, kind, points)
    } else {
        Ok(SeriesInfo::default())
    }
}

const SERIES_KEYS: &[&str] = &[
    "values_range",
    "values",
    "data_range",
    "categories_range",
    "categories",
    "name",
    "series_name",
];

// Chart-level keys that only ever describe a single series. With `series`
// present each item carries its own, and the chart-level copy was read by
// nothing -- silently, which is the one thing this file does nowhere else.
//
// `categories_range`/`categories` are deliberately absent: those *are* read
// at chart level alongside `series`, as the documented fallback for items
// that do not carry their own. So is everything that is not a series
// concept (title, axes, size, style, legend).
const CHART_LEVEL_SERIES_KEYS: &[&str] = &[
    "data_range",
    "values_range",
    "values",
    "name",
    "series_name",
];

/// Add the series of one chart: the `series` list, or the single series the
/// chart-level range keys describe. Shared by a chart and its `combine` chart.
fn add_all_series(
    py: Python<'_>,
    chart: &mut Chart,
    context: &str,
    config: &HashMap<String, Py<PyAny>>,
    view: &OptionMap<'_, '_>,
    kind: Kind,
) -> Result<Vec<SeriesInfo>, String> {
    if !config
        .get("series")
        .is_some_and(|series_obj| !series_obj.bind(py).is_none())
    {
        return Ok(vec![add_chart_series(
            chart, context, view, None, kind, false,
        )?]);
    }

    // Reject the contradiction before parsing anything: a chart-level
    // range or name beside `series` states one thing and gets another.
    let conflicting: Vec<String> = CHART_LEVEL_SERIES_KEYS
        .iter()
        .filter(|key| {
            config
                .get(**key)
                .is_some_and(|value| !value.bind(py).is_none())
        })
        .map(|key| format!("'{}'", key))
        .collect();
    if !conflicting.is_empty() {
        return Err(format!(
            "{}: {} cannot be combined with 'series'; a series-level \
             range or name belongs inside the series list",
            context,
            conflicting.join(", ")
        ));
    }

    let series_obj = config.get("series").expect("checked above");
    let series_list = series_obj
        .bind(py)
        .cast::<pyo3::types::PyList>()
        .map_err(|_| format!("{}: 'series' must be a list", context))?;
    if series_list.is_empty() {
        return Err(format!("{}: 'series' must not be empty", context));
    }

    // Chart-level categories fallback used by any series item that
    // doesn't specify its own; computed once (not per series item)
    // and validated up front since it is reused unchanged.
    let default_categories = first_present_string_field(view, &["categories_range", "categories"])?
        .map(|(key, value)| chart_range(context, key, &value).map(|(r, _)| r))
        .transpose()?;

    let series_keys: Vec<&str> = SERIES_KEYS
        .iter()
        .chain(SERIES_STYLE_KEYS)
        .copied()
        .collect();
    let mut infos = Vec::with_capacity(series_list.len());
    for (idx, item) in series_list.iter().enumerate() {
        let item_context = format!("{}: series item {}", context, idx);
        let series_dict = item
            .cast::<pyo3::types::PyDict>()
            .map_err(|_| format!("{} must be a dict", item_context))?;
        let series_config = pydict_to_hashmap_str(series_dict, &item_context)?;
        let series_view = OptionMap::new(py, &series_config, item_context);
        series_view.reject_unknown(&series_keys)?;
        infos.push(add_chart_series(
            chart,
            context,
            &series_view,
            default_categories.as_ref(),
            kind,
            true,
        )?);
    }
    Ok(infos)
}

const COMBINE_KEYS: &[&str] = &[
    "type",
    "data_range",
    "values_range",
    "values",
    "categories_range",
    "categories",
    "series",
    "series_name",
    "name",
];

/// Build the `combine` chart: a second chart type drawn on the same plot.
///
/// rust_xlsxwriter combines two charts only, cannot use a scatter chart as
/// the primary one, and draws a secondary chart on a bar chart only on the
/// secondary axis (an Excel limitation). Validate the child here as well as
/// at insertion so errors name the combine option. A bar chart as the combined one
/// and a pie or doughnut on either side are refused as well: the writer lays
/// out the secondary axes of a combined bar chart from the wrong axis.
fn build_combined(
    py: Python<'_>,
    parent: &OptionMap<'_, '_>,
    primary: Kind,
) -> Result<Option<(Chart, Vec<SeriesInfo>)>, String> {
    let Some(config) = parent.dict("combine")? else {
        return Ok(None);
    };
    let context = format!("{}: 'combine'", parent.context());
    let view = OptionMap::new(py, &config, context.clone());
    view.reject_unknown(COMBINE_KEYS)?;

    let chart_type = view
        .string("type")?
        .ok_or_else(|| format!("{}: missing 'type' key", context))?;
    let chart_type = parse_chart_type(&chart_type).in_field(&context, "type")?;
    let kind = Kind::of(chart_type);

    if primary.family == Family::Scatter || primary.is_pie_like() {
        return Err(format!(
            "{}: a '{}' chart cannot be the primary chart of a combined chart",
            parent.context(),
            primary.name
        ));
    }
    if kind.family == Family::Bar || kind.is_pie_like() {
        return Err(format!(
            "{}: a '{}' chart cannot be combined with another chart",
            context, kind.name
        ));
    }

    let mut chart = Chart::new(chart_type);
    let infos = add_all_series(py, &mut chart, &context, &config, &view, kind)?;
    chart.validate().map_err(|e| format!("{context}: {e}"))?;
    if primary.family == Family::Bar && infos.iter().any(|i| !i.secondary) {
        return Err(format!(
            "{}: a chart combined with a bar chart must put every series on the \
             secondary axis ('secondary_axis': True)",
            context
        ));
    }
    Ok(Some((chart, infos)))
}

/// Apply native Excel charts to worksheet.
pub(crate) fn apply_charts(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    charts: &IndexMap<String, ChartConfig>,
) -> Result<(), String> {
    const CHART_KEYS: &[&str] = &[
        "type",
        "data_range",
        "values_range",
        "values",
        "categories_range",
        "categories",
        "series",
        "series_name",
        "name",
        "title",
        "x_axis_name",
        "y_axis_name",
        "width",
        "height",
        "x_offset",
        "y_offset",
        "style",
        "show_data_table",
        "show_legend",
        "legend_position",
    ];

    let chart_keys: Vec<&str> = CHART_KEYS
        .iter()
        .chain(extras::EXTRA_CHART_KEYS)
        .copied()
        .collect();

    for (cell_ref, config) in charts {
        let context = format!("charts['{}']", cell_ref);
        let (row, col) = parse_cell_ref(cell_ref).in_option(&context)?;
        let view = OptionMap::new(py, config, context.clone());
        view.reject_unknown(&chart_keys)?;

        let chart_type = view
            .string("type")?
            .ok_or_else(|| format!("charts['{}']: missing 'type' key", cell_ref))?;
        let chart_type = parse_chart_type(&chart_type).in_field(&context, "type")?;
        let kind = Kind::of(chart_type);
        let mut chart = Chart::new(chart_type);

        let infos = add_all_series(py, &mut chart, &context, config, &view, kind)?;

        if let Some(title) = view.string("title")? {
            chart.title().set_name(chart_name(&context, &title)?);
        }
        if let Some(name) = view.string("x_axis_name")? {
            chart.x_axis().set_name(chart_name(&context, &name)?);
        }
        if let Some(name) = view.string("y_axis_name")? {
            chart.y_axis().set_name(chart_name(&context, &name)?);
        }
        if let Some(width) = view.u32("width")? {
            chart.set_width(width);
        }
        if let Some(height) = view.u32("height")? {
            chart.set_height(height);
        }
        // Read as i64 and range-check rather than letting `u8` decide: a u8
        // silently accepts 0 and 200, which Excel discards (rust_xlsxwriter
        // only complains on stderr, where Python can't see it), and rejects
        // 300 with a "range 0-255" message that has nothing to do with Excel's
        // limit. Same guard sparklines have on their own `style`.
        if let Some(style) = view.i64("style")? {
            if !(1..=48).contains(&style) {
                return Err(format!(
                    "charts['{}']: 'style' must be in the range 1-48, got {}",
                    cell_ref, style
                ));
            }
            chart.set_style(style as u8);
        }
        if view.bool("show_data_table")?.unwrap_or(false) {
            chart.set_data_table(&ChartDataTable::default());
        }
        if !view.bool("show_legend")?.unwrap_or(true) {
            chart.legend().set_hidden();
        }
        if let Some(position) = view.string("legend_position")? {
            let parsed = parse_legend_position(&position)
                .map_err(|e| format!("charts['{}']: {}", cell_ref, e))?;
            chart.legend().set_position(parsed);
        }

        // Everything below reads only keys that did not exist before them,
        // so a chart without them is built exactly as it was.
        let combined = build_combined(py, &view, kind)?;
        let combined_infos: &[SeriesInfo] = combined.as_ref().map_or(&[], |(_, i)| i);
        extras::apply_extras(&mut chart, &view, kind, &infos, combined_infos)?;
        if let Some((combined_chart, _)) = &combined {
            chart.combine(combined_chart);
        }

        let x_offset = view.u32("x_offset")?.unwrap_or(0);
        let y_offset = view.u32("y_offset")?.unwrap_or(0);
        worksheet
            .insert_chart_with_offset(row, col, &chart, x_offset, y_offset)
            .map_err(|e| format!("charts['{}']: {}", cell_ref, e))?;
    }

    Ok(())
}

#[test]
fn combined_scatter_checks_x_values_and_preserves_literal_titles() {
    use std::io::{Cursor, Read};

    let mut book = rust_xlsxwriter::Workbook::new();
    let sheet = book.add_worksheet();
    let mut chart = Chart::new(ChartType::Column);
    chart.add_series().set_values("Sheet1!$A$1:$A$3");
    let mut scatter = Chart::new(ChartType::Scatter);
    scatter.add_series().set_values("Sheet1!$B$1:$B$3");
    chart.combine(&scatter);
    let error = sheet
        .insert_chart(0, 3, &chart)
        .err()
        .expect("missing X range");
    assert!(error.to_string().contains("categories"), "{error}");

    let mut valid = Chart::new(ChartType::Scatter);
    valid
        .add_series()
        .set_values("Sheet1!$B$1:$B$3")
        .set_categories("Sheet1!$C$1:$C$3");
    chart.combine(&valid);
    let names = [
        "!CRXQ1",
        "=!A1:$CRXQ$1",
        "''!A1:B:C1",
        "=''!ZZZZ1",
        "!A0",
        "!CRXO1",
        "''!A1:B2",
        "!CRXQ1 text",
    ];
    for (row, name) in names.iter().enumerate() {
        let title = chart_name("title", name).unwrap();
        chart.title().set_name(title);
        sheet.insert_chart(row as u32, 3, &chart).unwrap();
    }
    let mut archive = zip::ZipArchive::new(Cursor::new(book.save_to_buffer().unwrap())).unwrap();
    for (index, name) in names.iter().enumerate() {
        let mut xml = String::new();
        archive
            .by_name(&format!("xl/charts/chart{}.xml", index + 1))
            .unwrap()
            .read_to_string(&mut xml)
            .unwrap();
        assert!(xml.contains(&format!("<a:t>{name}</a:t>")), "{name}");
        assert!(xml.contains("<c:xVal><c:numRef><c:f>Sheet1!$C$1:$C$3</c:f>"));
    }
}
