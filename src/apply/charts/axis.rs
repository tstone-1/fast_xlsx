//! The `x_axis`, `y_axis`, `x2_axis` and `y2_axis` dicts of a chart.

use super::format::{enum_field, font_field, format_field, int_in_range, is_set, plain_line_field};
use super::kind::{Family, Kind};
use crate::types::OptionMap;
use pyo3::prelude::*;
use rust_xlsxwriter::{
    ChartAxis, ChartAxisCrossing, ChartAxisDateUnitType, ChartAxisDisplayUnitType,
    ChartAxisLabelAlignment, ChartAxisLabelPosition, ChartAxisTickType,
};

pub(super) const AXIS_KEYS: &[&str] = &[
    "name",
    "name_font",
    "font",
    "num_format",
    "min",
    "max",
    "major_unit",
    "minor_unit",
    "major_unit_type",
    "minor_unit_type",
    "log_base",
    "reverse",
    "hidden",
    "major_gridlines",
    "minor_gridlines",
    "major_gridlines_line",
    "minor_gridlines_line",
    "label_position",
    "label_alignment",
    "label_interval",
    "tick_interval",
    "major_tick_type",
    "minor_tick_type",
    "crossing",
    "position_between_ticks",
    "display_units",
    "display_units_visible",
    "date_axis",
    "text_axis",
    "line",
    "fill",
];

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Which {
    X,
    Y,
    X2,
    Y2,
}

impl Which {
    pub(super) fn key(self) -> &'static str {
        match self {
            Which::X => "x_axis",
            Which::Y => "y_axis",
            Which::X2 => "x2_axis",
            Which::Y2 => "y2_axis",
        }
    }
}

/// What the writer makes of an axis. Only a value or date axis has a scale
/// (`min`, `max`, units); only a category axis skips labels or aligns them.
/// rust_xlsxwriter drops the settings an axis kind has no place for without a
/// word, so each one is checked against this.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum AxisKind {
    Category,
    Date,
    Value,
}

impl AxisKind {
    fn label(self) -> &'static str {
        match self {
            AxisKind::Category => "a category axis",
            AxisKind::Date => "a date axis",
            AxisKind::Value => "a value axis",
        }
    }
}

/// The axis kind rust_xlsxwriter sets up for `which` on a chart of `kind`
/// (its `initialize_*_chart` functions), with the x axis turned into a date
/// axis by `date_axis` where that is possible. A bar chart turns the axes
/// round: its x axis is the value axis.
pub(super) fn axis_kind(kind: Kind, which: Which, x_date: Option<bool>) -> AxisKind {
    let is_x = matches!(which, Which::X | Which::X2);
    match kind.family {
        Family::Scatter => AxisKind::Value,
        Family::Bar => match which {
            Which::X | Which::X2 => AxisKind::Value,
            Which::Y | Which::Y2 => AxisKind::Category,
        },
        Family::Stock if is_x => {
            if x_date == Some(false) {
                AxisKind::Category
            } else {
                AxisKind::Date
            }
        }
        _ if is_x => {
            if x_date == Some(true) {
                AxisKind::Date
            } else {
                AxisKind::Category
            }
        }
        _ => AxisKind::Value,
    }
}

const LABEL_POSITIONS: &[(&str, ChartAxisLabelPosition)] = &[
    ("next_to", ChartAxisLabelPosition::NextTo),
    ("high", ChartAxisLabelPosition::High),
    ("low", ChartAxisLabelPosition::Low),
    ("none", ChartAxisLabelPosition::None),
];

const LABEL_ALIGNMENTS: &[(&str, ChartAxisLabelAlignment)] = &[
    ("center", ChartAxisLabelAlignment::Center),
    ("left", ChartAxisLabelAlignment::Left),
    ("right", ChartAxisLabelAlignment::Right),
];

const TICK_TYPES: &[(&str, ChartAxisTickType)] = &[
    ("none", ChartAxisTickType::None),
    ("inside", ChartAxisTickType::Inside),
    ("outside", ChartAxisTickType::Outside),
    ("cross", ChartAxisTickType::Cross),
];

const DATE_UNITS: &[(&str, ChartAxisDateUnitType)] = &[
    ("days", ChartAxisDateUnitType::Days),
    ("months", ChartAxisDateUnitType::Months),
    ("years", ChartAxisDateUnitType::Years),
];

const DISPLAY_UNITS: &[(&str, ChartAxisDisplayUnitType)] = &[
    ("hundreds", ChartAxisDisplayUnitType::Hundreds),
    ("thousands", ChartAxisDisplayUnitType::Thousands),
    ("ten_thousands", ChartAxisDisplayUnitType::TenThousands),
    (
        "hundred_thousands",
        ChartAxisDisplayUnitType::HundredThousands,
    ),
    ("millions", ChartAxisDisplayUnitType::Millions),
    ("ten_millions", ChartAxisDisplayUnitType::TenMillions),
    (
        "hundred_millions",
        ChartAxisDisplayUnitType::HundredMillions,
    ),
    ("billions", ChartAxisDisplayUnitType::Billions),
    ("trillions", ChartAxisDisplayUnitType::Trillions),
];

const CROSSINGS: &[(&str, ChartAxisCrossing)] = &[
    ("automatic", ChartAxisCrossing::Automatic),
    ("min", ChartAxisCrossing::Min),
    ("max", ChartAxisCrossing::Max),
];

/// Refuse every key of `keys` that is set, unless the axis is one of `kinds`.
fn only_on(
    view: &OptionMap<'_, '_>,
    axis: AxisKind,
    keys: &[&str],
    kinds: &[AxisKind],
    label: &str,
) -> Result<(), String> {
    if kinds.contains(&axis) {
        return Ok(());
    }
    if let Some(key) = keys.iter().find(|k| is_set(view, k)) {
        return Err(format!(
            "{}: '{}' applies only to {}; this axis is {}",
            view.context(),
            key,
            label,
            axis.label()
        ));
    }
    Ok(())
}

/// Read `date_axis` from the `x_axis` dict before the axes are applied, since
/// it decides what the x2 axis is as well. Refuses it where the chart has no
/// category axis that could become a date axis.
pub(super) fn x_date_axis(
    view: &OptionMap<'_, '_>,
    kind: Kind,
    which: Which,
) -> Result<Option<bool>, String> {
    let date = view.bool("date_axis")?;
    if date.is_some() {
        if which != Which::X {
            return Err(format!(
                "{}: 'date_axis' is accepted on 'x_axis' only; the secondary x axis follows it",
                view.context()
            ));
        }
        kind.require(
            view.context(),
            "date_axis",
            &[Family::Area, Family::Column, Family::Line, Family::Stock],
            "area, column, line and stock",
        )?;
    }
    Ok(date)
}

/// Apply one axis dict. `x_date` is the `date_axis` value read from `x_axis`.
pub(super) fn apply_axis(
    axis_obj: &mut ChartAxis,
    view: &OptionMap<'_, '_>,
    kind: Kind,
    which: Which,
    x_date: Option<bool>,
    legacy_name: Option<&str>,
) -> Result<(), String> {
    view.reject_unknown(AXIS_KEYS)?;
    let axis = axis_kind(kind, which, x_date);
    let ctx = view.context().to_string();

    // A value or date axis has a scale; a category axis does not.
    only_on(
        view,
        axis,
        &["min", "max", "major_unit", "minor_unit"],
        &[AxisKind::Value, AxisKind::Date],
        "a value or date axis",
    )?;
    only_on(
        view,
        axis,
        &["log_base", "display_units", "display_units_visible"],
        &[AxisKind::Value],
        "a value axis",
    )?;
    only_on(
        view,
        axis,
        &["major_unit_type", "minor_unit_type"],
        &[AxisKind::Date],
        "a date axis",
    )?;
    only_on(
        view,
        axis,
        &["label_alignment", "label_interval", "tick_interval"],
        &[AxisKind::Category],
        "a category axis",
    )?;
    only_on(
        view,
        axis,
        &["position_between_ticks", "text_axis"],
        &[AxisKind::Category, AxisKind::Date],
        "a category or date axis",
    )?;

    if let Some(name) = view.string("name")? {
        axis_obj.set_name(super::chart_name(view.context(), &name)?);
    }
    if let Some(font) = font_field(view, "name_font")? {
        // Without a name the writer writes no axis title, so the font would
        // be written nowhere. The chart's 'x_axis_name' or 'y_axis_name' is a
        // name too.
        if legacy_name.is_none() && !is_set(view, "name") {
            return Err(match which {
                Which::X | Which::Y => format!(
                    "{}: 'name_font' needs 'name' (or '{}_axis_name' on the chart)",
                    ctx,
                    if which == Which::X { "x" } else { "y" }
                ),
                _ => format!("{}: 'name_font' needs 'name'", ctx),
            });
        }
        axis_obj.set_name_font(&font);
    }
    if let Some(font) = font_field(view, "font")? {
        axis_obj.set_font(&font);
    }
    if let Some(num_format) = view.string("num_format")? {
        axis_obj.set_num_format(num_format);
    }

    let min = view.finite_f64("min")?;
    let max = view.finite_f64("max")?;
    if let (Some(lo), Some(hi)) = (min, max) {
        if lo >= hi {
            return Err(format!(
                "{}: 'min' ({}) must be less than 'max' ({})",
                ctx, lo, hi
            ));
        }
    }
    if let Some(lo) = min {
        axis_obj.set_min(lo);
    }
    if let Some(hi) = max {
        axis_obj.set_max(hi);
    }
    for key in ["major_unit", "minor_unit"] {
        if let Some(unit) = view.finite_f64(key)? {
            // The writer only refuses a negative unit (on stderr); Excel needs a positive one.
            if unit <= 0.0 {
                return Err(format!(
                    "{}: '{}' must be greater than 0, got {}",
                    ctx, key, unit
                ));
            }
            if key == "major_unit" {
                axis_obj.set_major_unit(unit);
            } else {
                axis_obj.set_minor_unit(unit);
            }
        }
    }
    if let Some(unit) = enum_field(view, "major_unit_type", DATE_UNITS, "date unit")? {
        axis_obj.set_major_unit_date_type(unit);
    }
    if let Some(unit) = enum_field(view, "minor_unit_type", DATE_UNITS, "date unit")? {
        axis_obj.set_minor_unit_date_type(unit);
    }
    if let Some(base) = int_in_range(view, "log_base", 2, 1000)? {
        axis_obj.set_log_base(base as u16);
    }
    if view.bool("reverse")?.unwrap_or(false) {
        axis_obj.set_reverse();
    }
    if let Some(hidden) = view.bool("hidden")? {
        axis_obj.set_hidden(hidden);
    }

    for (on_key, line_key) in [
        ("major_gridlines", "major_gridlines_line"),
        ("minor_gridlines", "minor_gridlines_line"),
    ] {
        let on = view.bool(on_key)?;
        let line = plain_line_field(view, line_key, &format!("'{}': False", on_key))?;
        if on == Some(false) && line.is_some() {
            return Err(format!(
                "{}: '{}' is set but '{}' is False",
                ctx, line_key, on_key
            ));
        }
        let is_major = on_key == "major_gridlines";
        if let Some(on) = on {
            if is_major {
                axis_obj.set_major_gridlines(on);
            } else {
                axis_obj.set_minor_gridlines(on);
            }
        }
        if let Some(line) = line {
            if is_major {
                axis_obj.set_major_gridlines_line(&line);
            } else {
                axis_obj.set_minor_gridlines_line(&line);
            }
        }
    }

    if let Some(p) = enum_field(view, "label_position", LABEL_POSITIONS, "label position")? {
        axis_obj.set_label_position(p);
    }
    if let Some(a) = enum_field(view, "label_alignment", LABEL_ALIGNMENTS, "label alignment")? {
        axis_obj.set_label_alignment(a);
    }
    // Excel's limit for both intervals is 31999.
    if let Some(n) = int_in_range(view, "label_interval", 1, 31999)? {
        axis_obj.set_label_interval(n as u16);
    }
    if let Some(n) = int_in_range(view, "tick_interval", 1, 31999)? {
        axis_obj.set_tick_interval(n as u16);
    }
    if let Some(t) = enum_field(view, "major_tick_type", TICK_TYPES, "tick type")? {
        axis_obj.set_major_tick_type(t);
    }
    if let Some(t) = enum_field(view, "minor_tick_type", TICK_TYPES, "tick type")? {
        axis_obj.set_minor_tick_type(t);
    }

    if let Some(crossing) = crossing_field(view, axis)? {
        axis_obj.set_crossing(crossing);
    }
    if let Some(between) = view.bool("position_between_ticks")? {
        axis_obj.set_position_between_ticks(between);
    }

    let units = enum_field(view, "display_units", DISPLAY_UNITS, "display unit")?;
    let units_visible = view.bool("display_units_visible")?;
    if units.is_none() && units_visible.is_some() {
        return Err(format!(
            "{}: 'display_units_visible' needs 'display_units'",
            ctx
        ));
    }
    if let Some(u) = units {
        axis_obj.set_display_unit_type(u);
    }
    if let Some(visible) = units_visible {
        axis_obj.set_display_units_visible(visible);
    }

    // `date_axis` was validated by `x_date_axis`. `False` matters only on a
    // stock chart, whose x axis is a date axis by default; elsewhere the axis
    // is already a category axis, and the writer's `set_date_axis(false)`
    // would also turn it into a text axis.
    let date = view.bool("date_axis")?;
    let text = view.bool("text_axis")?;
    if date == Some(true) && text == Some(true) {
        return Err(format!(
            "{}: 'date_axis' and 'text_axis' cannot both be True",
            ctx
        ));
    }
    match date {
        Some(true) => {
            axis_obj.set_date_axis(true);
        }
        Some(false) if kind.family == Family::Stock => {
            axis_obj.set_date_axis(false);
        }
        _ => {}
    }
    if text == Some(true) {
        axis_obj.set_text_axis(true);
    }

    if let Some(mut format) = format_field(view)? {
        axis_obj.set_format(&mut format);
    }
    Ok(())
}

/// `crossing`: `'automatic'`, `'min'`, `'max'`, or a number. On a category
/// axis the number is a category position (1 = the first category); on a
/// value or date axis it is a value on that axis.
fn crossing_field(
    view: &OptionMap<'_, '_>,
    axis: AxisKind,
) -> Result<Option<ChartAxisCrossing>, String> {
    let Some(obj) = view.get("crossing") else {
        return Ok(None);
    };
    let bound = obj.bind(view.py());
    if bound.is_none() {
        return Ok(None);
    }
    if bound.is_instance_of::<pyo3::types::PyString>() {
        return enum_field(view, "crossing", CROSSINGS, "crossing");
    }
    let is_number = !bound.is_instance_of::<pyo3::types::PyBool>()
        && (bound.is_instance_of::<pyo3::types::PyInt>()
            || bound.is_instance_of::<pyo3::types::PyFloat>());
    if !is_number {
        return Err(format!(
            "{}: 'crossing' must be 'automatic', 'min', 'max' or a number, got {}",
            view.context(),
            crate::types::pytype_name(bound)
        ));
    }
    let value = view
        .finite_f64("crossing")?
        .expect("checked to be a number above");
    if axis == AxisKind::Category {
        if value.fract() != 0.0 || value < 1.0 || value > f64::from(u32::MAX) {
            return Err(format!(
                "{}: 'crossing' on a category axis is a category position, a whole number from 1, got {}",
                view.context(),
                value
            ));
        }
        return Ok(Some(ChartAxisCrossing::CategoryNumber(value as u32)));
    }
    Ok(Some(ChartAxisCrossing::AxisValue(value)))
}

#[cfg(test)]
mod tests {
    use super::{axis_kind, AxisKind, Which};
    use crate::apply::charts::kind::Kind;
    use rust_xlsxwriter::ChartType;

    #[test]
    fn axis_kinds_follow_the_writers_setup() {
        let cases = [
            (ChartType::Column, Which::X, None, AxisKind::Category),
            (ChartType::Column, Which::Y, None, AxisKind::Value),
            (ChartType::Column, Which::X, Some(true), AxisKind::Date),
            (ChartType::Column, Which::X2, Some(true), AxisKind::Date),
            (ChartType::Line, Which::X, Some(false), AxisKind::Category),
            (ChartType::Bar, Which::X, None, AxisKind::Value),
            (ChartType::Bar, Which::Y, None, AxisKind::Category),
            (ChartType::Bar, Which::X2, None, AxisKind::Value),
            (ChartType::Bar, Which::Y2, None, AxisKind::Category),
            (ChartType::Scatter, Which::X, None, AxisKind::Value),
            (ChartType::ScatterSmooth, Which::Y2, None, AxisKind::Value),
            (ChartType::Stock, Which::X, None, AxisKind::Date),
            (ChartType::Stock, Which::X, Some(false), AxisKind::Category),
            (ChartType::Stock, Which::Y, None, AxisKind::Value),
        ];
        for (chart_type, which, date, expected) in cases {
            assert_eq!(
                axis_kind(Kind::of(chart_type), which, date),
                expected,
                "{:?} {:?} {:?}",
                Kind::of(chart_type).name,
                which,
                date
            );
        }
    }
}
