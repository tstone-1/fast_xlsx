//! The chart-level keys added on top of the original set: the axis dicts,
//! title and legend styling, chart and plot area, empty-cell handling, line
//! chart furniture, pie geometry, accessibility, scaling and the data table.

use super::axis::{apply_axis, x_date_axis, Which};
use super::format::{
    bool_or_dict, enum_field, font_field, format_dict, int_in_range, is_set, sub_context,
    BoolOrDict, LineSpec,
};
use super::kind::{Family, Kind};
use super::series::SeriesInfo;
use crate::apply::media::{object_movement, MAX_OBJECT_PIXELS};
use crate::types::{pytype_name, OptionMap};
use pyo3::prelude::*;
use rust_xlsxwriter::{Chart, ChartDataTable, ChartEmptyCells, ChartFormat};

pub(super) const EXTRA_CHART_KEYS: &[&str] = &[
    "x_axis",
    "y_axis",
    "x2_axis",
    "y2_axis",
    "title_font",
    "title_overlay",
    "show_title",
    "legend_font",
    "legend_overlay",
    "legend_delete_series",
    "chart_area",
    "plot_area",
    "show_empty_cells_as",
    "show_hidden_data",
    "show_na_as_empty_cell",
    "up_down_bars",
    "high_low_lines",
    "drop_lines",
    "hole_size",
    "rotation",
    "alt_text",
    "decorative",
    "object_movement",
    "scale_width",
    "scale_height",
    "data_table",
    "combine",
];

const AREA_KEYS: &[&str] = &["fill", "line", "border"];

const EMPTY_CELLS: &[(&str, ChartEmptyCells)] = &[
    ("gaps", ChartEmptyCells::Gaps),
    ("zero", ChartEmptyCells::Zero),
    ("connected", ChartEmptyCells::Connected),
];

/// rust_xlsxwriter's chart size when `width` or `height` is not given.
const DEFAULT_WIDTH: u32 = 480;
const DEFAULT_HEIGHT: u32 = 288;

const DATA_TABLE_KEYS: &[&str] = &[
    "show_horizontal_borders",
    "show_vertical_borders",
    "show_outline_borders",
    "show_legend_keys",
    "font",
];

pub(super) fn apply_extras(
    chart: &mut Chart,
    view: &OptionMap<'_, '_>,
    kind: Kind,
    series: &[SeriesInfo],
    combined: &[SeriesInfo],
) -> Result<(), String> {
    let ctx = view.context().to_string();

    apply_axes(chart, view, kind, series, combined)?;

    // Title.
    let show_title = view.bool("show_title")?;
    if show_title == Some(false) {
        if let Some(key) = ["title", "title_font", "title_overlay"]
            .iter()
            .find(|k| is_set(view, k))
        {
            return Err(format!(
                "{}: '{}' cannot be combined with 'show_title': False",
                ctx, key
            ));
        }
        chart.title().set_hidden();
    }
    // Without a 'title' the writer writes no title element, so a title font
    // or overlay would be written nowhere.
    let has_title = is_set(view, "title");
    if let Some(font) = font_field(view, "title_font")? {
        if !has_title {
            return Err(format!("{}: 'title_font' needs 'title'", ctx));
        }
        chart.title().set_font(&font);
    }
    if let Some(overlay) = view.bool("title_overlay")? {
        if !has_title {
            return Err(format!("{}: 'title_overlay' needs 'title'", ctx));
        }
        chart.title().set_overlay(overlay);
    }

    // Legend.
    let legend_keys = ["legend_font", "legend_overlay", "legend_delete_series"];
    if view.bool("show_legend")? == Some(false) {
        if let Some(key) = legend_keys.iter().find(|k| is_set(view, k)) {
            return Err(format!(
                "{}: '{}' cannot be combined with 'show_legend': False",
                ctx, key
            ));
        }
    }
    if let Some(font) = font_field(view, "legend_font")? {
        chart.legend().set_font(&font);
    }
    if let Some(overlay) = view.bool("legend_overlay")? {
        chart.legend().set_overlay(overlay);
    }
    if let Some(entries) = legend_entries(view, kind, series, combined)? {
        chart.legend().delete_entries(&entries);
    }

    // Chart and plot area.
    if let Some(map) = view.dict("chart_area")? {
        let mut format = format_dict(view.py(), &map, sub_context(view, "chart_area"), AREA_KEYS)?;
        chart.chart_area().set_format(&mut format);
    }
    if let Some(map) = view.dict("plot_area")? {
        let mut format = format_dict(view.py(), &map, sub_context(view, "plot_area"), AREA_KEYS)?;
        chart.plot_area().set_format(&mut format);
    }

    // Empty and hidden cells.
    if let Some(option) = enum_field(
        view,
        "show_empty_cells_as",
        EMPTY_CELLS,
        "empty cells option",
    )? {
        chart.show_empty_cells_as(option);
    }
    if view.bool("show_hidden_data")?.unwrap_or(false) {
        chart.show_hidden_data();
    }
    if view.bool("show_na_as_empty_cell")?.unwrap_or(false) {
        chart.show_na_as_empty_cell();
    }

    apply_line_furniture(chart, view, kind)?;

    // Pie and doughnut geometry. The writer ignores an out-of-range value
    // without a word, and writes either value only for its own chart types.
    if let Some(size) = int_in_range(view, "hole_size", 10, 90)? {
        kind.require(&ctx, "hole_size", &[Family::Doughnut], "doughnut")?;
        chart.set_hole_size(size as u8);
    }
    if let Some(rotation) = int_in_range(view, "rotation", 0, 360)? {
        kind.require(
            &ctx,
            "rotation",
            &[Family::Pie, Family::Doughnut],
            "pie and doughnut",
        )?;
        chart.set_rotation(rotation as u16);
    }

    // Accessibility and placement.
    if let Some(alt) = view.string("alt_text")? {
        // The writer drops longer text with a message on stderr only.
        let units = alt.encode_utf16().count();
        if units > 255 {
            return Err(format!(
                "{}: 'alt_text' must be at most 255 characters, got {}",
                ctx, units
            ));
        }
        chart.set_alt_text(alt);
    }
    if let Some(decorative) = view.bool("decorative")? {
        chart.set_decorative(decorative);
    }
    if let Some(movement) = object_movement(view)? {
        chart.set_object_movement(movement);
    }
    for (key, size_key, default_size) in [
        ("scale_width", "width", DEFAULT_WIDTH),
        ("scale_height", "height", DEFAULT_HEIGHT),
    ] {
        if let Some(scale) = view.finite_f64(key)? {
            // The writer ignores a scale of 0 or below without a word.
            if scale <= 0.0 {
                return Err(format!(
                    "{}: '{}' must be greater than 0, got {}",
                    ctx, key, scale
                ));
            }
            // Checked here, before the writer places the chart: a huge scale
            // makes its column walk run for minutes (see MAX_OBJECT_PIXELS).
            // The writer keeps its default when set_width/set_height receives zero.
            let size = view
                .u32(size_key)?
                .filter(|&n| n != 0)
                .unwrap_or(default_size);
            let pixels = scale * f64::from(size);
            if pixels > f64::from(MAX_OBJECT_PIXELS) {
                return Err(format!(
                    "{}: '{}' {} makes the chart {} pixels {}; the most is {}",
                    ctx,
                    key,
                    scale,
                    pixels,
                    if key == "scale_width" { "wide" } else { "high" },
                    MAX_OBJECT_PIXELS
                ));
            }
            if key == "scale_width" {
                chart.set_scale_width(scale);
            } else {
                chart.set_scale_height(scale);
            }
        }
    }

    // Data table.
    if let Some(map) = view.dict("data_table")? {
        if view.bool("show_data_table")? == Some(false) {
            return Err(format!(
                "{}: 'data_table' cannot be combined with 'show_data_table': False",
                ctx
            ));
        }
        kind.require(
            &ctx,
            "data_table",
            &[
                Family::Area,
                Family::Bar,
                Family::Column,
                Family::Line,
                Family::Stock,
            ],
            "area, bar, column, line and stock",
        )?;
        let table_view = OptionMap::new(view.py(), &map, sub_context(view, "data_table"));
        table_view.reject_unknown(DATA_TABLE_KEYS)?;
        let mut table = ChartDataTable::default();
        if let Some(b) = table_view.bool("show_horizontal_borders")? {
            table = table.show_horizontal_borders(b);
        }
        if let Some(b) = table_view.bool("show_vertical_borders")? {
            table = table.show_vertical_borders(b);
        }
        if let Some(b) = table_view.bool("show_outline_borders")? {
            table = table.show_outline_borders(b);
        }
        if let Some(b) = table_view.bool("show_legend_keys")? {
            table = table.show_legend_keys(b);
        }
        if let Some(font) = font_field(&table_view, "font")? {
            table = table.set_font(&font);
        }
        chart.set_data_table(&table);
    }

    Ok(())
}

fn apply_axes(
    chart: &mut Chart,
    view: &OptionMap<'_, '_>,
    kind: Kind,
    series: &[SeriesInfo],
    combined: &[SeriesInfo],
) -> Result<(), String> {
    let ctx = view.context();
    let maps = [Which::X, Which::Y, Which::X2, Which::Y2]
        .into_iter()
        .map(|w| view.dict(w.key()).map(|m| m.map(|m| (w, m))))
        .collect::<Result<Vec<_>, String>>()?;
    let maps: Vec<_> = maps.into_iter().flatten().collect();
    if maps.is_empty() {
        return Ok(());
    }
    let has_secondary = series.iter().chain(combined).any(|s| s.secondary);

    // Read `date_axis` from the x axis first: the x2 axis follows it.
    let mut x_date = None;
    for (which, map) in &maps {
        let key = which.key();
        if kind.is_pie_like() {
            return Err(format!(
                "{}: '{}' is not available on a '{}' chart, which has no axes",
                ctx, key, kind.name
            ));
        }
        let axis_view = OptionMap::new(view.py(), map, sub_context(view, key));
        let date = x_date_axis(&axis_view, kind, *which)?;
        if *which == Which::X {
            x_date = date;
        }
    }

    for (which, map) in &maps {
        let key = which.key();
        let secondary = matches!(which, Which::X2 | Which::Y2);
        // The combined chart lays out its own secondary axes from its own type,
        // not turned round as a bar chart's are: the x2 scale would go to a
        // category axis, where Excel ignores it.
        if secondary && kind.family == Family::Bar && !combined.is_empty() {
            return Err(format!(
                "{}: '{}' is not supported on a bar chart with a 'combine' chart",
                ctx, key
            ));
        }
        if secondary && !has_secondary {
            return Err(format!(
                "{}: '{}' needs a series with 'secondary_axis': True; without one \
                 the chart has no secondary axes",
                ctx, key
            ));
        }
        let axis_view = OptionMap::new(view.py(), map, sub_context(view, key));
        let legacy = match which {
            Which::X => Some("x_axis_name"),
            Which::Y => Some("y_axis_name"),
            _ => None,
        };
        let legacy_name = legacy.filter(|legacy| is_set(view, legacy));
        if let Some(legacy) = legacy_name {
            if is_set(&axis_view, "name") {
                return Err(format!(
                    "{}: '{}' and '{}' 'name' both set the axis title; give only one",
                    ctx, legacy, key
                ));
            }
        }
        let axis_obj = match which {
            Which::X => chart.x_axis(),
            Which::Y => chart.y_axis(),
            Which::X2 => chart.x2_axis(),
            Which::Y2 => chart.y2_axis(),
        };
        apply_axis(axis_obj, &axis_view, kind, *which, x_date, legacy_name)?;
    }
    Ok(())
}

/// `legend_delete_series`: the legend entries to hide, by position. On a pie
/// or doughnut chart the entries are its slices; elsewhere they are the
/// series, then one entry per trendline, which bounds the index.
fn legend_entries(
    view: &OptionMap<'_, '_>,
    kind: Kind,
    series: &[SeriesInfo],
    combined: &[SeriesInfo],
) -> Result<Option<Vec<usize>>, String> {
    let Some(list) = view.list("legend_delete_series")? else {
        return Ok(None);
    };
    let ctx = view.context();
    let limit = if kind.is_pie_like() {
        None
    } else {
        let all = series.iter().chain(combined);
        Some(series.len() + combined.len() + all.filter(|s| s.trendline).count())
    };
    let mut entries = Vec::with_capacity(list.len());
    for item in list {
        let index = if item.is_instance_of::<pyo3::types::PyBool>() {
            None
        } else {
            item.extract::<usize>().ok()
        };
        let Some(index) = index else {
            return Err(format!(
                "{}: 'legend_delete_series' items must be non-negative integers, got {}",
                ctx,
                pytype_name(&item)
            ));
        };
        if let Some(limit) = limit.filter(|l| index >= *l) {
            return Err(format!(
                "{}: 'legend_delete_series' index {} is out of range; the legend has {} entries",
                ctx, index, limit
            ));
        }
        if entries.contains(&index) {
            return Err(format!(
                "{}: 'legend_delete_series' lists index {} twice",
                ctx, index
            ));
        }
        entries.push(index);
    }
    Ok(Some(entries))
}

/// Up-down bars, high-low lines and drop lines: each `True`, or a dict that
/// styles it (and turns it on).
fn apply_line_furniture(
    chart: &mut Chart,
    view: &OptionMap<'_, '_>,
    kind: Kind,
) -> Result<(), String> {
    let ctx = view.context().to_string();
    let line_stock = &[Family::Line, Family::Stock];

    if let Some(value) = bool_or_dict(view, "up_down_bars")? {
        kind.require(&ctx, "up_down_bars", line_stock, "line and stock")?;
        match value {
            BoolOrDict::Bool(on) => {
                chart.set_up_down_bars(on);
            }
            BoolOrDict::Dict(map) => {
                let bars_view = OptionMap::new(view.py(), &map, sub_context(view, "up_down_bars"));
                bars_view.reject_unknown(&["up", "down"])?;
                chart.set_up_down_bars(true);
                for key in ["up", "down"] {
                    if let Some(sub) = bars_view.dict(key)? {
                        let mut format =
                            format_dict(view.py(), &sub, sub_context(&bars_view, key), AREA_KEYS)?;
                        if key == "up" {
                            chart.set_up_bar_format(&mut format);
                        } else {
                            chart.set_down_bar_format(&mut format);
                        }
                    }
                }
            }
        }
    }

    for (key, families, label) in [
        (
            "high_low_lines",
            &[Family::Line, Family::Stock][..],
            "line and stock",
        ),
        (
            "drop_lines",
            &[Family::Area, Family::Line, Family::Stock][..],
            "area, line and stock",
        ),
    ] {
        let Some(value) = bool_or_dict(view, key)? else {
            continue;
        };
        kind.require(&ctx, key, families, label)?;
        let mut format = match value {
            BoolOrDict::Bool(on) => {
                if key == "high_low_lines" {
                    chart.set_high_low_lines(on);
                } else {
                    chart.set_drop_lines(on);
                }
                continue;
            }
            BoolOrDict::Dict(map) => line_format(view, key, &map)?,
        };
        if key == "high_low_lines" {
            chart.set_high_low_lines_format(&mut format);
        } else {
            chart.set_drop_lines_format(&mut format);
        }
    }
    Ok(())
}

/// A line dict given directly as the value of `key` (`high_low_lines`,
/// `drop_lines`), as a format.
fn line_format(
    view: &OptionMap<'_, '_>,
    key: &str,
    map: &std::collections::HashMap<String, pyo3::Py<pyo3::PyAny>>,
) -> Result<ChartFormat, String> {
    let mut format = ChartFormat::new();
    match super::format::parse_line(view.py(), map, sub_context(view, key))? {
        LineSpec::None => {
            format.set_no_line();
        }
        LineSpec::Line(line) => {
            format.set_line(&line);
        }
    }
    Ok(format)
}
