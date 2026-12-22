//! Conditional formatting application helpers.

use crate::parse::{
    matches_pattern, parse_color, parse_conditional_format, parse_icon_type, WithOptionContext,
};
use crate::types::{pytype_name, reject_array_constant, ConditionalFormatConfigs, OptionMap};
use pyo3::prelude::*;
use rust_xlsxwriter::utility::cell_range;
use rust_xlsxwriter::{
    ConditionalFormat, ConditionalFormat2ColorScale, ConditionalFormat3ColorScale,
    ConditionalFormatAverage, ConditionalFormatAverageRule, ConditionalFormatBlank,
    ConditionalFormatCell, ConditionalFormatCellRule, ConditionalFormatCustomIcon,
    ConditionalFormatDataBar, ConditionalFormatDataBarAxisPosition,
    ConditionalFormatDataBarDirection, ConditionalFormatDate, ConditionalFormatDateRule,
    ConditionalFormatDuplicate, ConditionalFormatError, ConditionalFormatFormula,
    ConditionalFormatIconSet, ConditionalFormatIconType, ConditionalFormatText,
    ConditionalFormatTextRule, ConditionalFormatTop, ConditionalFormatTopRule,
    ConditionalFormatType, ConditionalFormatValue, Format, Formula, Worksheet,
};
use std::collections::HashMap;

/// One conditional format, built and checked but not yet on a worksheet.
///
/// Building is kept apart from writing so that a frame without data rows still
/// has its configs checked: before, both sat behind one "has data rows" test,
/// and a typo in a scheduled export passed on every empty day and failed on
/// the first day with data. An enum rather than a boxed trait object, because
/// `Worksheet::add_conditional_format` takes a sized type.
enum BuiltFormat {
    TwoColorScale(ConditionalFormat2ColorScale),
    ThreeColorScale(ConditionalFormat3ColorScale),
    DataBar(ConditionalFormatDataBar),
    IconSet(ConditionalFormatIconSet),
    Blank(ConditionalFormatBlank, &'static str),
    Error(ConditionalFormatError, &'static str),
    Text(ConditionalFormatText),
    Range(ConditionalFormatCell),
    Cell(ConditionalFormatCell),
    Top(ConditionalFormatTop),
    Average(ConditionalFormatAverage),
    Duplicate(ConditionalFormatDuplicate, &'static str),
    Date(ConditionalFormatDate),
    Formula(ConditionalFormatFormula),
}

impl BuiltFormat {
    /// The name used in the "Failed to add ..." message.
    fn what(&self) -> &'static str {
        match self {
            Self::TwoColorScale(_) => "2_color_scale",
            Self::ThreeColorScale(_) => "3_color_scale",
            Self::DataBar(_) => "data_bar",
            Self::IconSet(_) => "icon_set",
            Self::Blank(_, what) | Self::Error(_, what) | Self::Duplicate(_, what) => what,
            Self::Text(_) => "text rule format",
            Self::Range(_) => "range rule format",
            Self::Cell(_) => "cell format",
            Self::Top(_) => "top/bottom format",
            Self::Average(_) => "average format",
            Self::Date(_) => "time_period format",
            Self::Formula(_) => "formula format",
        }
    }

    /// Run the crate's own check, which `add_conditional_format` would run
    /// at write time, so that a frame with no rows refuses the same configs.
    fn validate(&self) -> Result<(), String> {
        let result = match self {
            Self::TwoColorScale(cf) => cf.validate(),
            Self::ThreeColorScale(cf) => cf.validate(),
            Self::DataBar(cf) => cf.validate(),
            Self::IconSet(cf) => cf.validate(),
            Self::Blank(cf, _) => cf.validate(),
            Self::Error(cf, _) => cf.validate(),
            Self::Text(cf) => cf.validate(),
            Self::Range(cf) | Self::Cell(cf) => cf.validate(),
            Self::Top(cf) => cf.validate(),
            Self::Average(cf) => cf.validate(),
            Self::Duplicate(cf, _) => cf.validate(),
            Self::Date(cf) => cf.validate(),
            Self::Formula(cf) => cf.validate(),
        };
        result.map_err(|e| format!("Failed to add {}: {}", self.what(), e))
    }

    /// Make this one rule over several ranges (`"B2:B4 D2:D4"`), which
    /// [`Self::add`] then writes in place of the range it is given.
    ///
    /// Only the types whose rule compares a cell with the others in its range
    /// take `across_columns`; the key is refused for the rest, so they never
    /// get here.
    fn over_ranges(self, ranges: &str) -> Self {
        match self {
            Self::TwoColorScale(cf) => Self::TwoColorScale(cf.set_multi_range(ranges)),
            Self::ThreeColorScale(cf) => Self::ThreeColorScale(cf.set_multi_range(ranges)),
            Self::DataBar(cf) => Self::DataBar(cf.set_multi_range(ranges)),
            Self::IconSet(cf) => Self::IconSet(cf.set_multi_range(ranges)),
            Self::Top(cf) => Self::Top(cf.set_multi_range(ranges)),
            Self::Average(cf) => Self::Average(cf.set_multi_range(ranges)),
            Self::Duplicate(cf, what) => Self::Duplicate(cf.set_multi_range(ranges), what),
            other => other,
        }
    }

    /// Add the format to the data rows of the columns `first_col` to `last_col`.
    fn add(
        &self,
        worksheet: &mut Worksheet,
        (first_col, last_col): (u16, u16),
        (r0, r1): (u32, u32),
    ) -> Result<(), String> {
        let (c, d) = (first_col, last_col);
        let result = match self {
            Self::TwoColorScale(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::ThreeColorScale(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::DataBar(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::IconSet(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Blank(cf, _) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Error(cf, _) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Text(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Range(cf) | Self::Cell(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Top(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Average(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Duplicate(cf, _) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Date(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
            Self::Formula(cf) => worksheet.add_conditional_format(r0, c, r1, d, cf),
        };
        result
            .map(|_| ())
            .map_err(|e| format!("Failed to add {}: {}", self.what(), e))
    }
}

/// Apply the optional user `format` of a cell-rule conditional format.
/// Visualization types (scales, bars, icons) take none: their look is the format.
macro_rules! with_format {
    ($cf:expr, $fmt:expr) => {
        match $fmt {
            Some(f) => $cf.set_format(f),
            None => $cf,
        }
    };
}

/// Apply the optional `format` and `stop_if_true` of a rule-based format.
/// `stop_if_true` is only set when true, so a rule without it is written as
/// before the key existed.
macro_rules! with_rule_options {
    ($cf:expr, $fmt:expr, $stop:expr) => {{
        let cf = with_format!($cf, $fmt);
        if $stop {
            cf.set_stop_if_true(true)
        } else {
            cf
        }
    }};
}

/// Extract an optional color field from a conditional format config.
/// None values are treated as unset. Wrong types error with context.
fn cf_optional_color(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<u32>, String> {
    let Some(color_str) = view.string(key)? else {
        return Ok(None);
    };
    parse_color(&color_str)
        .in_field(view.context(), key)
        .map(Some)
}

/// Parse the optional `format` dict on a cell-rule conditional format config.
fn parse_cf_format(view: &OptionMap<'_, '_>) -> Result<Option<Format>, String> {
    match view.dict("format")? {
        Some(map) => {
            // Differential styles cannot carry these base-cell properties. An
            // explicit None means "absent", as it does for every other key.
            for key in [
                "font_name",
                "quote_prefix",
                "font_size",
                "align_horizontal",
                "align_vertical",
                "wrap_text",
            ] {
                if map.get(key).is_some_and(|v| !v.bind(view.py()).is_none()) {
                    return Err(format!(
                        "{}: '{}' is not supported in conditional formats; use column_formats instead",
                        view.context(), key
                    ));
                }
            }
            Ok(Some(parse_conditional_format(
                view.py(),
                &map,
                view.context(),
            )?))
        }
        None => Ok(None),
    }
}

/// Which end of a colour scale or data bar a `<end>_type`/`<end>_value` pair
/// sets.
#[derive(Clone, Copy, PartialEq, Eq)]
enum ScaleEnd {
    Min,
    Mid,
    Max,
}

impl ScaleEnd {
    fn prefix(self) -> &'static str {
        match self {
            Self::Min => "min",
            Self::Mid => "mid",
            Self::Max => "max",
        }
    }
}

/// One end of a scale: its rule type, and the value that type takes. The
/// number is kept beside the value for the reversed-pair check.
struct ScalePoint {
    rule: ConditionalFormatType,
    value: ConditionalFormatValue,
    number: Option<f64>,
}

/// Read a threshold of rule type `rule` from `key`: a finite number, between 0
/// and 100 for a percent or percentile, or a formula starting with `=` for the
/// formula type.
///
/// The crate drops a percent outside 0 to 100 with a line on stderr and keeps
/// its default, and drops a string value silently, so both are refused here.
fn cf_threshold(
    view: &OptionMap<'_, '_>,
    key: &str,
    rule: ConditionalFormatType,
) -> Result<(ConditionalFormatValue, Option<f64>), String> {
    if rule == ConditionalFormatType::Formula {
        let text = view.string(key)?.ok_or_else(|| {
            format!(
                "{}: '{}' is required for the 'formula' type",
                view.context(),
                key
            )
        })?;
        return Ok((cf_formula(view, key, &text)?.into(), None));
    }
    let v = view.required_finite_f64(key)?;
    if matches!(
        rule,
        ConditionalFormatType::Percent | ConditionalFormatType::Percentile
    ) && !(0.0..=100.0).contains(&v)
    {
        return Err(format!(
            "{}: '{}' must be between 0 and 100 for a percent or percentile, got {}",
            view.context(),
            key,
            v
        ));
    }
    Ok((v.into(), Some(v)))
}

/// Turn the text of a formula key into a `Formula`: it must start with `=`,
/// hold something after it and no array constant, which Excel refuses in a
/// conditional format.
fn cf_formula(view: &OptionMap<'_, '_>, key: &str, text: &str) -> Result<Formula, String> {
    match text.strip_prefix('=') {
        Some(body) if !body.trim().is_empty() => {
            reject_array_constant(view.context(), key, text, "a conditional format")?;
            Ok(Formula::new(text))
        }
        Some(_) => Err(format!(
            "{}: '{}' is an empty formula; give the expression after '='",
            view.context(),
            key
        )),
        None => Err(format!(
            "{}: '{}' must be a formula starting with '=', got {:?}",
            view.context(),
            key,
            text
        )),
    }
}

/// Read one end of a colour scale or data bar: `<end>_type` and `<end>_value`.
///
/// Without `<end>_type`, `<end>_value` is a finite number mapped to
/// `ConditionalFormatType::Number`, as it was before the type existed.
/// `lowest`, `highest` and `automatic` take no value; on a colour scale
/// `lowest`/`highest` are the defaults, so they return `None` there. The crate
/// ignores a type it does not allow at that end (a colour scale takes no
/// `automatic`, no end takes the other end's extreme), so those are refused.
fn cf_scale_point(
    view: &OptionMap<'_, '_>,
    end: ScaleEnd,
    data_bar: bool,
) -> Result<Option<ScalePoint>, String> {
    let type_key = format!("{}_type", end.prefix());
    let value_key = format!("{}_value", end.prefix());
    let Some(text) = view.string(&type_key)? else {
        return Ok(view.finite_f64(&value_key)?.map(|v| ScalePoint {
            rule: ConditionalFormatType::Number,
            value: v.into(),
            number: Some(v),
        }));
    };
    let rule = match text.to_lowercase().as_str() {
        "number" => ConditionalFormatType::Number,
        "percent" => ConditionalFormatType::Percent,
        "percentile" => ConditionalFormatType::Percentile,
        "formula" => ConditionalFormatType::Formula,
        "lowest" if end == ScaleEnd::Min => ConditionalFormatType::Lowest,
        "highest" if end == ScaleEnd::Max => ConditionalFormatType::Highest,
        "automatic" if data_bar && end != ScaleEnd::Mid => ConditionalFormatType::Automatic,
        _ => {
            let mut valid = vec!["number", "percent", "percentile", "formula"];
            match end {
                ScaleEnd::Min => valid.push("lowest"),
                ScaleEnd::Max => valid.push("highest"),
                ScaleEnd::Mid => {}
            }
            if data_bar && end != ScaleEnd::Mid {
                valid.push("automatic");
            }
            return Err(format!(
                "{}: '{}': Unknown type '{}'. Valid: {}",
                view.context(),
                type_key,
                text,
                valid.join(", ")
            ));
        }
    };
    if matches!(
        rule,
        ConditionalFormatType::Lowest
            | ConditionalFormatType::Highest
            | ConditionalFormatType::Automatic
    ) {
        if view
            .get(&value_key)
            .is_some_and(|v| !v.bind(view.py()).is_none())
        {
            return Err(format!(
                "{}: '{}' takes no '{}'",
                view.context(),
                text,
                value_key
            ));
        }
        if !data_bar || rule == ConditionalFormatType::Automatic {
            // The default of that end already.
            return Ok(None);
        }
        return Ok(Some(ScalePoint {
            rule,
            value: 0.into(),
            number: None,
        }));
    }
    let (value, number) = cf_threshold(view, &value_key, rule)?;
    Ok(Some(ScalePoint {
        rule,
        value,
        number,
    }))
}

/// Read the optional fixed scale of a colour scale or data bar: `min_value`
/// and `max_value`, finite numbers mapped to `ConditionalFormatType::Number`
/// unless `min_type`/`max_type` name another rule type.
///
/// Without them each column scales from its own lowest to its own highest
/// value, so the bars of two columns cannot be compared (issue #67).
///
/// A reversed pair is refused: rust_xlsxwriter writes the two `cfvo` values as
/// given, so `min_value=10, max_value=0` reached the file unchanged, and it is
/// almost always a swapped pair. Equal bounds stay accepted. Only two numbers of
/// the same rule type are compared.
fn cf_scale_bounds(
    view: &OptionMap<'_, '_>,
    data_bar: bool,
) -> Result<(Option<ScalePoint>, Option<ScalePoint>), String> {
    let min = cf_scale_point(view, ScaleEnd::Min, data_bar)?;
    let max = cf_scale_point(view, ScaleEnd::Max, data_bar)?;
    if let (Some(lo), Some(hi)) = (&min, &max) {
        if let (Some(l), Some(h)) = (lo.number, hi.number) {
            if lo.rule == hi.rule && l > h {
                return Err(format!(
                    "{}: 'min_value' ({}) must not be greater than 'max_value' ({})",
                    view.context(),
                    l,
                    h
                ));
            }
        }
    }
    Ok((min, max))
}

/// Build a 2-color-scale conditional format.
fn build_2_color_scale(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let mut cf = ConditionalFormat2ColorScale::new();
    let (min, max) = cf_scale_bounds(view, false)?;
    if let Some(p) = min {
        cf = cf.set_minimum(p.rule, p.value);
    }
    if let Some(p) = max {
        cf = cf.set_maximum(p.rule, p.value);
    }
    if let Some(c) = cf_optional_color(view, "min_color")? {
        cf = cf.set_minimum_color(c);
    }
    if let Some(c) = cf_optional_color(view, "max_color")? {
        cf = cf.set_maximum_color(c);
    }
    Ok(BuiltFormat::TwoColorScale(cf))
}

/// Build a 3-color-scale conditional format.
fn build_3_color_scale(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let mut cf = ConditionalFormat3ColorScale::new();
    let (min, max) = cf_scale_bounds(view, false)?;
    if let Some(p) = min {
        cf = cf.set_minimum(p.rule, p.value);
    }
    if let Some(p) = cf_scale_point(view, ScaleEnd::Mid, false)? {
        cf = cf.set_midpoint(p.rule, p.value);
    }
    if let Some(p) = max {
        cf = cf.set_maximum(p.rule, p.value);
    }
    if let Some(c) = cf_optional_color(view, "min_color")? {
        cf = cf.set_minimum_color(c);
    }
    if let Some(c) = cf_optional_color(view, "mid_color")? {
        cf = cf.set_midpoint_color(c);
    }
    if let Some(c) = cf_optional_color(view, "max_color")? {
        cf = cf.set_maximum_color(c);
    }
    Ok(BuiltFormat::ThreeColorScale(cf))
}

/// Build a data-bar conditional format.
fn build_data_bar(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let mut cf = ConditionalFormatDataBar::new();
    let (min, max) = cf_scale_bounds(view, true)?;
    if let Some(p) = min {
        cf = cf.set_minimum(p.rule, p.value);
    }
    if let Some(p) = max {
        cf = cf.set_maximum(p.rule, p.value);
    }
    if let Some(c) = cf_optional_color(view, "bar_color")? {
        cf = cf.set_fill_color(c);
    }
    // Without a border the crate writes neither border colour, so a colour
    // given together with `show_border=False` would be dropped without a word.
    let show_border = view.bool("show_border")?;
    if show_border == Some(false) {
        for key in ["border_color", "negative_border_color"] {
            if view.get(key).is_some_and(|v| !v.bind(view.py()).is_none()) {
                return Err(format!(
                    "{}: '{}' has no effect with 'show_border' False",
                    view.context(),
                    key
                ));
            }
        }
        cf = cf.set_border_off(true);
    }
    if let Some(c) = cf_optional_color(view, "border_color")? {
        cf = cf.set_border_color(c);
    }
    // After `bar_color`, as `set_negative_fill_color` also sets the negative
    // border, which `negative_border_color` below may then override.
    if let Some(c) = cf_optional_color(view, "negative_bar_color")? {
        cf = cf.set_negative_fill_color(c);
    }
    if let Some(c) = cf_optional_color(view, "negative_border_color")? {
        cf = cf.set_negative_border_color(c);
    }
    let axis_position = match view.string("axis_position")? {
        None => None,
        Some(s) => Some(match s.to_lowercase().as_str() {
            "automatic" => ConditionalFormatDataBarAxisPosition::Automatic,
            "midpoint" => ConditionalFormatDataBarAxisPosition::Midpoint,
            "none" => ConditionalFormatDataBarAxisPosition::None,
            _ => {
                return Err(format!(
                    "{}: 'axis_position': Unknown axis position '{}'. \
                     Valid: automatic, midpoint, none",
                    view.context(),
                    s
                ));
            }
        }),
    };
    // With no axis the crate writes no axis colour.
    if axis_position == Some(ConditionalFormatDataBarAxisPosition::None)
        && view
            .get("axis_color")
            .is_some_and(|v| !v.bind(view.py()).is_none())
    {
        return Err(format!(
            "{}: 'axis_color' has no effect with 'axis_position' 'none'",
            view.context()
        ));
    }
    if let Some(position) = axis_position {
        cf = cf.set_axis_position(position);
    }
    if let Some(c) = cf_optional_color(view, "axis_color")? {
        cf = cf.set_axis_color(c);
    }
    if view.bool("bar_only")?.unwrap_or(false) {
        cf = cf.set_bar_only(true);
    }
    if view.bool("solid")?.unwrap_or(false) {
        cf = cf.set_solid_fill(true);
    }
    if let Some(s) = view.string("direction")? {
        let dir = match s.to_lowercase().as_str() {
            "left_to_right" | "ltr" => ConditionalFormatDataBarDirection::LeftToRight,
            "right_to_left" | "rtl" => ConditionalFormatDataBarDirection::RightToLeft,
            "context" | "" => ConditionalFormatDataBarDirection::Context,
            _ => {
                return Err(format!(
                    "{}: 'direction': Unknown direction '{}'. \
                     Valid: left_to_right, right_to_left, context",
                    view.context(),
                    s
                ));
            }
        };
        cf = cf.set_direction(dir);
    }
    Ok(BuiltFormat::DataBar(cf))
}

/// Build an icon-set conditional format.
fn build_icon_set(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let mut cf = ConditionalFormatIconSet::new();
    if let Some(s) = view.string("icon_type")? {
        cf = cf.set_icon_type(parse_icon_type(&s).in_field(view.context(), "icon_type")?);
    }
    if view.bool("reverse")?.unwrap_or(false) {
        cf = cf.reverse_icons(true);
    }
    if view.bool("icons_only")?.unwrap_or(false) {
        cf = cf.show_icons_only(true);
    }
    if let Some(icons) = cf_custom_icons(view)? {
        cf = cf.set_icons(&icons);
    }
    Ok(BuiltFormat::IconSet(cf))
}

/// How many icons an icon type has.
fn icon_count(icon_type: ConditionalFormatIconType) -> usize {
    use ConditionalFormatIconType as T;
    match icon_type {
        T::ThreeArrows
        | T::ThreeArrowsGray
        | T::ThreeFlags
        | T::ThreeTrafficLights
        | T::ThreeTrafficLightsWithRim
        | T::ThreeSigns
        | T::ThreeStars
        | T::ThreeTriangles
        | T::ThreeSymbolsCircled
        | T::ThreeSymbols => 3,
        T::FourArrows
        | T::FourArrowsGray
        | T::FourRedToBlack
        | T::FourHistograms
        | T::FourTrafficLights => 4,
        T::FiveArrows | T::FiveBoxes | T::FiveArrowsGray | T::FiveHistograms | T::FiveQuadrants => {
            5
        }
    }
}

/// Read the optional `icons` list of an icon set: one dict per icon, lowest
/// band first, each with an optional threshold (`criteria`, `type`, `value`)
/// and an optional replacement icon (`icon_type` and `icon_index`, or
/// `no_icon`).
///
/// The crate checks the number of icons only at save time and drops an out-of-range icon index
/// or percent with a line on stderr; all three are checked here. The first
/// icon has no threshold of its own (it starts at the lowest value, and the
/// crate overwrites whatever is given), so a threshold there is refused.
fn cf_custom_icons(
    view: &OptionMap<'_, '_>,
) -> Result<Option<Vec<ConditionalFormatCustomIcon>>, String> {
    let Some(entry) = view.get("icons") else {
        return Ok(None);
    };
    let bound = entry.bind(view.py());
    if bound.is_none() {
        return Ok(None);
    }
    let list = crate::types::sequence_as_list(bound)
        .ok()
        .flatten()
        .ok_or_else(|| {
            format!(
                "{}: 'icons' must be a list of dicts, got {}",
                view.context(),
                pytype_name(bound)
            )
        })?;
    let set_type = match view.string("icon_type")? {
        Some(s) => parse_icon_type(&s).in_field(view.context(), "icon_type")?,
        None => ConditionalFormatIconType::ThreeTrafficLights,
    };
    let expected = icon_count(set_type);
    if list.len() != expected {
        return Err(format!(
            "{}: 'icons' has {} entries; this icon set has {} icons",
            view.context(),
            list.len(),
            expected
        ));
    }
    let mut icons = Vec::with_capacity(expected);
    for (index, item) in list.iter().enumerate() {
        let context = format!("{}: icons[{}]", view.context(), index);
        let dict = crate::types::mapping_as_dict(&item)
            .ok()
            .flatten()
            .ok_or_else(|| format!("{}: must be a dict, got {}", context, pytype_name(&item)))?;
        let map = crate::types::pydict_to_hashmap_str(&dict, &context)?;
        let icon_view = OptionMap::new(view.py(), &map, context);
        icon_view.reject_unknown(&[
            "criteria",
            "type",
            "value",
            "icon_type",
            "icon_index",
            "no_icon",
        ])?;
        icons.push(cf_custom_icon(&icon_view, index == 0)?);
    }
    Ok(Some(icons))
}

/// Build one entry of an icon set's `icons` list.
fn cf_custom_icon(
    view: &OptionMap<'_, '_>,
    first: bool,
) -> Result<ConditionalFormatCustomIcon, String> {
    let present = |k: &str| view.get(k).is_some_and(|v| !v.bind(view.py()).is_none());
    let mut icon = ConditionalFormatCustomIcon::new();
    if first {
        if let Some(key) = ["criteria", "type", "value"]
            .into_iter()
            .find(|k| present(k))
        {
            return Err(format!(
                "{}: '{}' is not allowed on the first icon, which covers everything \
                 below the second icon's threshold",
                view.context(),
                key
            ));
        }
    } else {
        let rule = match view.string("type")?.as_deref().map(str::to_lowercase) {
            None => ConditionalFormatType::Percent,
            Some(t) => match t.as_str() {
                "number" => ConditionalFormatType::Number,
                "percent" => ConditionalFormatType::Percent,
                "percentile" => ConditionalFormatType::Percentile,
                "formula" => ConditionalFormatType::Formula,
                _ => {
                    return Err(format!(
                        "{}: 'type': Unknown type '{}'. Valid: number, percent, percentile, formula",
                        view.context(),
                        t
                    ));
                }
            },
        };
        let (value, _) = cf_threshold(view, "value", rule)?;
        icon = icon.set_rule(rule, value);
        match view.string("criteria")?.as_deref() {
            None | Some(">=") => {}
            Some(">") => icon = icon.set_greater_than(true),
            Some(other) => {
                return Err(format!(
                    "{}: 'criteria': Unknown criteria '{}'. Valid: '>=', '>'",
                    view.context(),
                    other
                ));
            }
        }
    }
    let no_icon = view.bool("no_icon")?.unwrap_or(false);
    match (view.string("icon_type")?, present("icon_index")) {
        (Some(_), _) | (None, true) if no_icon => {
            return Err(format!(
                "{}: 'no_icon' cannot be combined with 'icon_type' or 'icon_index'",
                view.context()
            ));
        }
        (Some(s), _) => {
            let icon_type = parse_icon_type(&s).in_field(view.context(), "icon_type")?;
            let count = icon_count(icon_type);
            let index = view.u32("icon_index")?.ok_or_else(|| {
                format!(
                    "{}: 'icon_type' needs 'icon_index', the position of the icon in that set (0 to {})",
                    view.context(),
                    count - 1
                )
            })?;
            if index as usize >= count {
                return Err(format!(
                    "{}: 'icon_index' must be 0 to {} for '{}', got {}",
                    view.context(),
                    count - 1,
                    s,
                    index
                ));
            }
            icon = icon.set_icon_type(icon_type, index as u8);
        }
        (None, true) => {
            return Err(format!(
                "{}: 'icon_index' needs 'icon_type'",
                view.context()
            ));
        }
        (None, false) => {}
    }
    if no_icon {
        icon = icon.set_no_icon(true);
    }
    Ok(icon)
}

/// Build a cell-rule conditional format, dispatching by criteria family.
fn build_cell_conditional(
    view: &OptionMap<'_, '_>,
    col_pattern: &str,
) -> Result<BuiltFormat, String> {
    // `string()` rather than a hand-rolled `extract()`: a raw `PyErr` flattened
    // into this layer's `String` channel renders as "<class>: <message>", so the
    // caller reads a `TypeError:` prefix inside a `ConfigurationError`. The
    // missing-key wording stays bespoke -- it names the format type that
    // requires the key, which the generic "missing 'criteria' key" would drop.
    let criteria: String = view.string("criteria")?.ok_or_else(|| {
        format!(
            "conditional_formats['{}']: 'cell' type requires 'criteria' key",
            col_pattern
        )
    })?;

    let fmt = parse_cf_format(view)?;
    let stop = view.bool("stop_if_true")?.unwrap_or(false);
    let criteria_lower = criteria.to_lowercase();

    // Blank / no-blank, and error / no-error, which take no value either.
    match criteria_lower.as_str() {
        "blanks" | "blank" => {
            return Ok(BuiltFormat::Blank(
                with_rule_options!(ConditionalFormatBlank::new(), fmt, stop),
                "blanks format",
            ));
        }
        "no_blanks" | "no blanks" | "not_blank" | "not blank" => {
            return Ok(BuiltFormat::Blank(
                with_rule_options!(ConditionalFormatBlank::new().invert(), fmt, stop),
                "no_blanks format",
            ));
        }
        "errors" | "error" => {
            return Ok(BuiltFormat::Error(
                with_rule_options!(ConditionalFormatError::new(), fmt, stop),
                "errors format",
            ));
        }
        "no_errors" | "no errors" | "not_error" | "not error" => {
            return Ok(BuiltFormat::Error(
                with_rule_options!(ConditionalFormatError::new().invert(), fmt, stop),
                "no_errors format",
            ));
        }
        _ => {}
    }

    // Text rules (require string 'value')
    if let Some(rule) = match criteria_lower.as_str() {
        "containing" | "contains" | "text_contains" => Some(ConditionalFormatTextRule::Contains(
            view.required_string("value")?,
        )),
        "not_containing" | "not containing" | "does_not_contain" | "does not contain" => Some(
            ConditionalFormatTextRule::DoesNotContain(view.required_string("value")?),
        ),
        "begins_with" | "begins with" | "starts_with" | "starts with" => Some(
            ConditionalFormatTextRule::BeginsWith(view.required_string("value")?),
        ),
        "ends_with" | "ends with" => Some(ConditionalFormatTextRule::EndsWith(
            view.required_string("value")?,
        )),
        _ => None,
    } {
        return Ok(BuiltFormat::Text(with_rule_options!(
            ConditionalFormatText::new().set_rule(rule),
            fmt,
            stop
        )));
    }

    // Range rules (require numeric min_value/max_value)
    if let Some(rule) = match criteria_lower.as_str() {
        "between" => Some(ConditionalFormatCellRule::Between(
            view.required_finite_f64("min_value")?,
            view.required_finite_f64("max_value")?,
        )),
        "not_between" | "not between" => Some(ConditionalFormatCellRule::NotBetween(
            view.required_finite_f64("min_value")?,
            view.required_finite_f64("max_value")?,
        )),
        _ => None,
    } {
        return Ok(BuiltFormat::Range(with_rule_options!(
            ConditionalFormatCell::new().set_rule(rule),
            fmt,
            stop
        )));
    }

    // Single-value comparison rules. Preserve numeric vs string in the Excel rule
    // so "ERROR" matches as text and 100 matches as number.
    let value_obj = view.get("value").ok_or_else(|| {
        format!(
            "conditional_formats['{}']: missing 'value' key",
            col_pattern
        )
    })?;
    let bound = value_obj.bind(view.py());
    // A Python bool extracts as f64, so `value=True` used to become the rule
    // `= 1`. Refused, as `OptionMap`'s numeric accessors refuse it for
    // `min_value`/`max_value` on the same dict.
    let value_type_error = || {
        format!(
            "{}: 'value' must be a string or number, got {}",
            view.context(),
            pytype_name(bound)
        )
    };
    if bound.is_instance_of::<pyo3::types::PyBool>() {
        return Err(value_type_error());
    }

    macro_rules! make_rule {
        ($variant:ident) => {
            if let Ok(v) = bound.extract::<f64>() {
                if !v.is_finite() {
                    return Err(format!(
                        "{}: 'value' must be a finite number, got {}",
                        view.context(),
                        v
                    ));
                }
                ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::$variant(v))
            } else if let Ok(s) = bound.extract::<String>() {
                // The writer accepts an already-quoted Excel operand. Encode the
                // literal here so even empty strings and outer quotes retain their meaning.
                let literal = format!("\"{}\"", s.replace('"', "\"\""));
                ConditionalFormatCell::new().set_rule(ConditionalFormatCellRule::$variant(literal))
            } else {
                return Err(value_type_error());
            }
        };
    }

    let cf = match criteria_lower.as_str() {
        "equal_to" | "equal to" | "==" | "eq" => make_rule!(EqualTo),
        "not_equal_to" | "not equal to" | "!=" | "ne" => make_rule!(NotEqualTo),
        "greater_than" | "greater than" | ">" | "gt" => make_rule!(GreaterThan),
        "less_than" | "less than" | "<" | "lt" => make_rule!(LessThan),
        "greater_than_or_equal_to" | "greater than or equal to" | ">=" | "gte" => {
            make_rule!(GreaterThanOrEqualTo)
        }
        "less_than_or_equal_to" | "less than or equal to" | "<=" | "lte" => {
            make_rule!(LessThanOrEqualTo)
        }
        _ => {
            return Err(format!(
                "{}: 'criteria': Unknown criteria '{}'. Valid: equal_to, not_equal_to, \
                 greater_than, less_than, greater_than_or_equal_to, \
                 less_than_or_equal_to, between, not_between, \
                 containing, not_containing, begins_with, ends_with, \
                 blanks, no_blanks, errors, no_errors",
                view.context(),
                criteria
            ));
        }
    };

    Ok(BuiltFormat::Cell(with_rule_options!(cf, fmt, stop)))
}

/// Excel's limit on the length of a formula, in characters.
const MAX_FORMULA_CHARS: usize = 8192;

/// The keys every rule-based type (not the scales, bars and icon sets, whose
/// look is the format and which Excel never stops at) takes besides its own.
const RULE_OPTION_KEYS: [&str; 3] = ["type", "format", "stop_if_true"];

/// Makes one rule over all matched columns instead of one per column. Taken by
/// the types whose rule compares a cell with the others in its range.
const ACROSS_COLUMNS: &str = "across_columns";

/// `RULE_OPTION_KEYS` plus a type's own keys.
fn rule_keys(extra: &[&'static str]) -> Vec<&'static str> {
    let mut keys = RULE_OPTION_KEYS.to_vec();
    keys.extend_from_slice(extra);
    keys
}

/// Build a `top` or `bottom` rule: the highest or lowest `value` items, or
/// `value` percent of them with `percent`.
///
/// The crate takes the count as a `u16` and checks its range only at save
/// time; it is checked here, before the conversion could wrap.
fn build_top(view: &OptionMap<'_, '_>, bottom: bool) -> Result<BuiltFormat, String> {
    let fmt = parse_cf_format(view)?;
    let stop = view.bool("stop_if_true")?.unwrap_or(false);
    let percent = view.bool("percent")?.unwrap_or(false);
    let value = view
        .i64("value")?
        .ok_or_else(|| format!("{}: missing 'value' key", view.context()))?;
    let limit = if percent { 100 } else { 1000 };
    if !(1..=limit).contains(&value) {
        return Err(format!(
            "{}: 'value' must be 1 to {}{}, got {}",
            view.context(),
            limit,
            if percent { " with 'percent'" } else { "" },
            value
        ));
    }
    let n = value as u16; // in 1..=1000, checked above
    let rule = match (bottom, percent) {
        (false, false) => ConditionalFormatTopRule::Top(n),
        (true, false) => ConditionalFormatTopRule::Bottom(n),
        (false, true) => ConditionalFormatTopRule::TopPercent(n),
        (true, true) => ConditionalFormatTopRule::BottomPercent(n),
    };
    Ok(BuiltFormat::Top(with_rule_options!(
        ConditionalFormatTop::new().set_rule(rule),
        fmt,
        stop
    )))
}

/// Build an `average` rule: above or below the column's average, or a number
/// of standard deviations from it. `criteria` defaults to `above`, as in Excel.
fn build_average(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let fmt = parse_cf_format(view)?;
    let stop = view.bool("stop_if_true")?.unwrap_or(false);
    let rule = match view.string("criteria")? {
        None => ConditionalFormatAverageRule::AboveAverage,
        Some(text) => match text.to_lowercase().replace(' ', "_").as_str() {
            "above" => ConditionalFormatAverageRule::AboveAverage,
            "below" => ConditionalFormatAverageRule::BelowAverage,
            "equal_or_above" => ConditionalFormatAverageRule::EqualOrAboveAverage,
            "equal_or_below" => ConditionalFormatAverageRule::EqualOrBelowAverage,
            "1_std_dev_above" => ConditionalFormatAverageRule::OneStandardDeviationAbove,
            "1_std_dev_below" => ConditionalFormatAverageRule::OneStandardDeviationBelow,
            "2_std_dev_above" => ConditionalFormatAverageRule::TwoStandardDeviationsAbove,
            "2_std_dev_below" => ConditionalFormatAverageRule::TwoStandardDeviationsBelow,
            "3_std_dev_above" => ConditionalFormatAverageRule::ThreeStandardDeviationsAbove,
            "3_std_dev_below" => ConditionalFormatAverageRule::ThreeStandardDeviationsBelow,
            _ => {
                return Err(format!(
                    "{}: 'criteria': Unknown criteria '{}'. Valid: above, below, \
                     equal_or_above, equal_or_below, 1_std_dev_above, 1_std_dev_below, \
                     2_std_dev_above, 2_std_dev_below, 3_std_dev_above, 3_std_dev_below",
                    view.context(),
                    text
                ));
            }
        },
    };
    Ok(BuiltFormat::Average(with_rule_options!(
        ConditionalFormatAverage::new().set_rule(rule),
        fmt,
        stop
    )))
}

/// Build a `duplicate` or `unique` rule.
fn build_duplicate(view: &OptionMap<'_, '_>, unique: bool) -> Result<BuiltFormat, String> {
    let fmt = parse_cf_format(view)?;
    let stop = view.bool("stop_if_true")?.unwrap_or(false);
    let cf = ConditionalFormatDuplicate::new();
    Ok(if unique {
        BuiltFormat::Duplicate(with_rule_options!(cf.invert(), fmt, stop), "unique format")
    } else {
        BuiltFormat::Duplicate(with_rule_options!(cf, fmt, stop), "duplicate format")
    })
}

/// Build a `time_period` rule: dates occurring yesterday, this month and so on,
/// relative to the day the workbook is opened.
fn build_time_period(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let fmt = parse_cf_format(view)?;
    let stop = view.bool("stop_if_true")?.unwrap_or(false);
    let text = view.required_string("criteria")?;
    let rule = match text.to_lowercase().replace(' ', "_").as_str() {
        "yesterday" => ConditionalFormatDateRule::Yesterday,
        "today" => ConditionalFormatDateRule::Today,
        "tomorrow" => ConditionalFormatDateRule::Tomorrow,
        "last_7_days" => ConditionalFormatDateRule::Last7Days,
        "last_week" => ConditionalFormatDateRule::LastWeek,
        "this_week" => ConditionalFormatDateRule::ThisWeek,
        "next_week" => ConditionalFormatDateRule::NextWeek,
        "last_month" => ConditionalFormatDateRule::LastMonth,
        "this_month" => ConditionalFormatDateRule::ThisMonth,
        "next_month" => ConditionalFormatDateRule::NextMonth,
        _ => {
            return Err(format!(
                "{}: 'criteria': Unknown criteria '{}'. Valid: yesterday, today, tomorrow, \
                 last_7_days, last_week, this_week, next_week, last_month, this_month, \
                 next_month",
                view.context(),
                text
            ));
        }
    };
    Ok(BuiltFormat::Date(with_rule_options!(
        ConditionalFormatDate::new().set_rule(rule),
        fmt,
        stop
    )))
}

/// Build a `formula` rule: cells for which `formula` is true. Relative
/// references are relative to the first data cell of each column the pattern
/// matches.
fn build_formula(view: &OptionMap<'_, '_>) -> Result<BuiltFormat, String> {
    let fmt = parse_cf_format(view)?;
    let stop = view.bool("stop_if_true")?.unwrap_or(false);
    let text = view.required_string("formula")?;
    let formula = cf_formula(view, "formula", &text)?;
    let length = text[1..].encode_utf16().count();
    if length > MAX_FORMULA_CHARS {
        return Err(format!(
            "{}: 'formula' is {} characters long; Excel allows at most {}",
            view.context(),
            length,
            MAX_FORMULA_CHARS
        ));
    }
    Ok(BuiltFormat::Formula(with_rule_options!(
        ConditionalFormatFormula::new().set_rule(formula),
        fmt,
        stop
    )))
}

/// Build and check a single conditional format config.
/// Dispatches by `type` to a family-specific helper. Unlike `validations`,
/// conditional format configs are dispatched to one of five type-specific
/// families with disjoint key sets, so the valid-keys list — and thus the
/// unknown-key error — is per-type; the resolved format type is passed to
/// `OptionMap::reject_unknown_for` as its qualifier.
fn build_single_conditional_format(
    py: Python<'_>,
    col_pattern: &str,
    config: &HashMap<String, Py<PyAny>>,
) -> Result<(BuiltFormat, bool), String> {
    let view = OptionMap::new(
        py,
        config,
        format!("conditional_formats['{}']", col_pattern),
    );

    // Through the `OptionMap` accessor, not a hand-rolled `extract()`: a raw
    // `PyErr` flattened into this layer's `String` channel carries its own class
    // name into the message of whatever the boundary raises. `required_string`
    // produces the same missing-key wording this site used before.
    let format_type: String = view.required_string("type")?;

    let built = match format_type.to_lowercase().as_str() {
        "2_color_scale" | "2colorscale" | "two_color_scale" => {
            view.reject_unknown_for(
                &format_type,
                &[
                    "type",
                    "min_color",
                    "max_color",
                    "min_value",
                    "max_value",
                    "min_type",
                    "max_type",
                    ACROSS_COLUMNS,
                ],
            )?;
            build_2_color_scale(&view)
        }
        "3_color_scale" | "3colorscale" | "three_color_scale" => {
            view.reject_unknown_for(
                &format_type,
                &[
                    "type",
                    "min_color",
                    "mid_color",
                    "max_color",
                    "min_value",
                    "mid_value",
                    "max_value",
                    "min_type",
                    "mid_type",
                    "max_type",
                    ACROSS_COLUMNS,
                ],
            )?;
            build_3_color_scale(&view)
        }
        "data_bar" | "databar" => {
            view.reject_unknown_for(
                &format_type,
                &[
                    "type",
                    "bar_color",
                    "border_color",
                    "solid",
                    "direction",
                    "min_value",
                    "max_value",
                    "min_type",
                    "max_type",
                    "negative_bar_color",
                    "negative_border_color",
                    "show_border",
                    "axis_position",
                    "axis_color",
                    "bar_only",
                    ACROSS_COLUMNS,
                ],
            )?;
            build_data_bar(&view)
        }
        "icon_set" | "iconset" => {
            view.reject_unknown_for(
                &format_type,
                &[
                    "type",
                    "icon_type",
                    "reverse",
                    "icons_only",
                    "icons",
                    ACROSS_COLUMNS,
                ],
            )?;
            build_icon_set(&view)
        }
        "cell" => {
            view.reject_unknown_for(
                &format_type,
                &[
                    "type",
                    "criteria",
                    "format",
                    "value",
                    "min_value",
                    "max_value",
                    "stop_if_true",
                ],
            )?;
            build_cell_conditional(&view, col_pattern)
        }
        "top" | "bottom" => {
            view.reject_unknown_for(
                &format_type,
                &rule_keys(&["value", "percent", ACROSS_COLUMNS]),
            )?;
            build_top(&view, format_type.eq_ignore_ascii_case("bottom"))
        }
        "average" => {
            view.reject_unknown_for(&format_type, &rule_keys(&["criteria", ACROSS_COLUMNS]))?;
            build_average(&view)
        }
        "duplicate" | "unique" => {
            view.reject_unknown_for(&format_type, &rule_keys(&[ACROSS_COLUMNS]))?;
            build_duplicate(&view, format_type.eq_ignore_ascii_case("unique"))
        }
        "time_period" => {
            view.reject_unknown_for(&format_type, &rule_keys(&["criteria"]))?;
            build_time_period(&view)
        }
        "formula" => {
            view.reject_unknown_for(&format_type, &rule_keys(&["formula"]))?;
            build_formula(&view)
        }
        _ => Err(format!(
            "{}: 'type': Unknown conditional format type '{}'. Valid types: \
             2_color_scale, 3_color_scale, data_bar, icon_set, cell, top, bottom, \
             average, duplicate, unique, time_period, formula",
            view.context(),
            format_type
        )),
    }?;
    built.validate()?;
    let across_columns = view.bool(ACROSS_COLUMNS)?.unwrap_or(false);
    Ok((built, across_columns))
}

/// Group sorted column indices into runs of neighbours, `(first, last)` each.
fn column_runs(columns: &[u16]) -> Vec<(u16, u16)> {
    let mut runs: Vec<(u16, u16)> = Vec::new();
    for &column in columns {
        match runs.last_mut() {
            Some((_, last)) if *last + 1 == column => *last = column,
            _ => runs.push((column, column)),
        }
    }
    runs
}

/// Apply conditional formats to a worksheet
/// Supports: 2_color_scale, 3_color_scale, data_bar, icon_set, cell, top,
/// bottom, average, duplicate, unique, time_period, formula
/// Uses IndexMap to preserve pattern order (first match wins for overlapping patterns)
///
/// `data_rows` is the inclusive `(first, last)` range of data rows, or `None`
/// for a frame without any: every config is then still matched against the
/// columns and checked, and only the write is skipped.
pub(crate) fn apply_conditional_formats(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    columns: &[String],
    data_rows: Option<(u32, u32)>,
    cond_formats: &ConditionalFormatConfigs,
) -> Result<(), String> {
    for (col_pattern, configs) in cond_formats {
        let col_indices: Vec<u16> = columns
            .iter()
            .enumerate()
            .filter(|(_, name)| matches_pattern(name, col_pattern))
            .map(|(idx, _)| idx as u16) // safe: col_count already validated via u16::try_from
            .collect();

        if col_indices.is_empty() {
            return Err(format!(
                "conditional_formats['{}']: pattern matched no columns",
                col_pattern
            ));
        }

        // Built once per config, as validations are: the format is the same
        // for every column the pattern matches, only the range differs. The
        // loop order (config, then column) is the order rules are written in,
        // and so their priority.
        for config in configs {
            let (built, across_columns) = build_single_conditional_format(py, col_pattern, config)?;
            let Some(rows) = data_rows else {
                continue;
            };
            if !across_columns {
                for &col_idx in &col_indices {
                    built.add(worksheet, (col_idx, col_idx), rows)?;
                }
                continue;
            }
            let runs = column_runs(&col_indices);
            if let [run] = runs[..] {
                built.add(worksheet, run, rows)?;
            } else {
                let ranges: Vec<String> = runs
                    .iter()
                    .map(|&(first, last)| cell_range(rows.0, first, rows.1, last))
                    .collect();
                built
                    .over_ranges(&ranges.join(" "))
                    .add(worksheet, runs[0], rows)?;
            }
        }
    }

    Ok(())
}

// Unknown-key rejection policy (including the qualifier/"Valid for <type>"
// phrasing) is unit-tested once, without a Python interpreter, in
// `types::reject_unknown_keys_tests` — the single source of truth this
// module's `OptionMap::reject_unknown_for` calls delegate to.
