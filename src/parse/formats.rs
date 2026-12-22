use crate::types::{pytype_name, OptionMap};
use indexmap::IndexMap;
use pyo3::{prelude::*, Py};
use rust_xlsxwriter::{
    ConditionalFormatIconType, Format, FormatAlign, FormatBorder, FormatDiagonalBorder,
    FormatPattern, FormatScript, FormatUnderline,
};
use std::collections::HashMap;

use super::colors::parse_color;
use super::context::WithOptionContext;
use super::patterns::matches_pattern;

/// Parse icon type string into `ConditionalFormatIconType`
pub(crate) fn parse_icon_type(icon_type: &str) -> Result<ConditionalFormatIconType, String> {
    match icon_type.to_lowercase().as_str() {
        "3_arrows" | "3arrows" => Ok(ConditionalFormatIconType::ThreeArrows),
        "3_arrows_gray" | "3arrowsgray" => Ok(ConditionalFormatIconType::ThreeArrowsGray),
        "3_flags" | "3flags" => Ok(ConditionalFormatIconType::ThreeFlags),
        "3_traffic_lights" | "3trafficlights" | "traffic_lights" => {
            Ok(ConditionalFormatIconType::ThreeTrafficLights)
        }
        "3_traffic_lights_rimmed" | "3trafficlightsrimmed" => {
            Ok(ConditionalFormatIconType::ThreeTrafficLightsWithRim)
        }
        "3_signs" | "3signs" => Ok(ConditionalFormatIconType::ThreeSigns),
        "3_symbols" | "3symbols" => Ok(ConditionalFormatIconType::ThreeSymbolsCircled),
        "3_symbols_uncircled" | "3symbolsuncircled" => {
            Ok(ConditionalFormatIconType::ThreeSymbols)
        }
        "4_arrows" | "4arrows" => Ok(ConditionalFormatIconType::FourArrows),
        "4_arrows_gray" | "4arrowsgray" => Ok(ConditionalFormatIconType::FourArrowsGray),
        "4_rating" | "4rating" => Ok(ConditionalFormatIconType::FourHistograms),
        "4_traffic_lights" | "4trafficlights" => {
            Ok(ConditionalFormatIconType::FourTrafficLights)
        }
        "5_arrows" | "5arrows" => Ok(ConditionalFormatIconType::FiveArrows),
        "5_arrows_gray" | "5arrowsgray" => Ok(ConditionalFormatIconType::FiveArrowsGray),
        "5_rating" | "5rating" => Ok(ConditionalFormatIconType::FiveHistograms),
        "5_quarters" | "5quarters" => Ok(ConditionalFormatIconType::FiveQuadrants),
        _ => Err(format!(
            "Unknown icon_type '{}'. Valid types: 3_arrows, 3_arrows_gray, 3_flags, 3_traffic_lights, 3_traffic_lights_rimmed, 3_signs, 3_symbols, 3_symbols_uncircled, 4_arrows, 4_arrows_gray, 4_rating, 4_traffic_lights, 5_arrows, 5_arrows_gray, 5_quarters, 5_rating",
            icon_type
        )),
    }
}

/// Parse border style string into `FormatBorder` enum value.
pub(crate) fn parse_border_style(style: &str) -> Result<FormatBorder, String> {
    match style.to_lowercase().as_str() {
        "thin" => Ok(FormatBorder::Thin),
        "medium" => Ok(FormatBorder::Medium),
        "thick" => Ok(FormatBorder::Thick),
        "dashed" => Ok(FormatBorder::Dashed),
        "dotted" => Ok(FormatBorder::Dotted),
        "double" => Ok(FormatBorder::Double),
        "hair" => Ok(FormatBorder::Hair),
        "medium_dashed" | "mediumdashed" => Ok(FormatBorder::MediumDashed),
        "dash_dot" | "dashdot" => Ok(FormatBorder::DashDot),
        "medium_dash_dot" | "mediumdashdot" => Ok(FormatBorder::MediumDashDot),
        "dash_dot_dot" | "dashdotdot" => Ok(FormatBorder::DashDotDot),
        "medium_dash_dot_dot" | "mediumdashdotdot" => Ok(FormatBorder::MediumDashDotDot),
        "slant_dash_dot" | "slantdashdot" => Ok(FormatBorder::SlantDashDot),
        _ => Err(format!(
            "Unknown border style '{}'. Valid styles: thin, medium, thick, dashed, dotted, \
             double, hair, medium_dashed, dash_dot, medium_dash_dot, dash_dot_dot, \
             medium_dash_dot_dot, slant_dash_dot",
            style
        )),
    }
}

/// Parse horizontal alignment string into `FormatAlign` enum value.
pub(crate) fn parse_horizontal_alignment(align: &str) -> Result<FormatAlign, String> {
    match align.to_lowercase().as_str() {
        "left" => Ok(FormatAlign::Left),
        "center" => Ok(FormatAlign::Center),
        "right" => Ok(FormatAlign::Right),
        "fill" => Ok(FormatAlign::Fill),
        "justify" => Ok(FormatAlign::Justify),
        "center_across" => Ok(FormatAlign::CenterAcross),
        "distributed" => Ok(FormatAlign::Distributed),
        _ => Err(format!(
            "Unknown horizontal alignment '{}'. Valid values: left, center, right, \
             fill, justify, center_across, distributed",
            align
        )),
    }
}

/// Parse vertical alignment string into `FormatAlign` enum value.
pub(crate) fn parse_vertical_alignment(align: &str) -> Result<FormatAlign, String> {
    match align.to_lowercase().as_str() {
        "top" => Ok(FormatAlign::Top),
        "center" => Ok(FormatAlign::VerticalCenter),
        "bottom" => Ok(FormatAlign::Bottom),
        "justify" => Ok(FormatAlign::VerticalJustify),
        "distributed" => Ok(FormatAlign::VerticalDistributed),
        _ => Err(format!(
            "Unknown vertical alignment '{}'. Valid values: top, center, bottom, \
             justify, distributed",
            align
        )),
    }
}

/// Parse an underline style name into `FormatUnderline`.
///
/// `underline=True` stays the single underline it always was; these names are
/// the additional string form.
fn parse_underline_style(style: &str) -> Result<FormatUnderline, String> {
    match style.to_lowercase().as_str() {
        "single" => Ok(FormatUnderline::Single),
        "double" => Ok(FormatUnderline::Double),
        "single_accounting" => Ok(FormatUnderline::SingleAccounting),
        "double_accounting" => Ok(FormatUnderline::DoubleAccounting),
        _ => Err(format!(
            "Unknown underline style '{}'. Valid styles: single, double, \
             single_accounting, double_accounting",
            style
        )),
    }
}

/// Parse a `font_script` name into `FormatScript`.
fn parse_font_script(script: &str) -> Result<FormatScript, String> {
    match script.to_lowercase().as_str() {
        "superscript" => Ok(FormatScript::Superscript),
        "subscript" => Ok(FormatScript::Subscript),
        _ => Err(format!(
            "Unknown font script '{}'. Valid values: superscript, subscript",
            script
        )),
    }
}

/// Parse a fill `pattern` name into `FormatPattern`.
///
/// `none` is not offered: it is what a format without `pattern` already is.
fn parse_fill_pattern(pattern: &str) -> Result<FormatPattern, String> {
    match pattern.to_lowercase().as_str() {
        "solid" => Ok(FormatPattern::Solid),
        "medium_gray" => Ok(FormatPattern::MediumGray),
        "dark_gray" => Ok(FormatPattern::DarkGray),
        "light_gray" => Ok(FormatPattern::LightGray),
        "dark_horizontal" => Ok(FormatPattern::DarkHorizontal),
        "dark_vertical" => Ok(FormatPattern::DarkVertical),
        "dark_down" => Ok(FormatPattern::DarkDown),
        "dark_up" => Ok(FormatPattern::DarkUp),
        "dark_grid" => Ok(FormatPattern::DarkGrid),
        "dark_trellis" => Ok(FormatPattern::DarkTrellis),
        "light_horizontal" => Ok(FormatPattern::LightHorizontal),
        "light_vertical" => Ok(FormatPattern::LightVertical),
        "light_down" => Ok(FormatPattern::LightDown),
        "light_up" => Ok(FormatPattern::LightUp),
        "light_grid" => Ok(FormatPattern::LightGrid),
        "light_trellis" => Ok(FormatPattern::LightTrellis),
        "gray125" => Ok(FormatPattern::Gray125),
        "gray0625" => Ok(FormatPattern::Gray0625),
        _ => Err(format!(
            "Unknown fill pattern '{}'. Valid patterns: solid, medium_gray, dark_gray, \
             light_gray, dark_horizontal, dark_vertical, dark_down, dark_up, dark_grid, \
             dark_trellis, light_horizontal, light_vertical, light_down, light_up, \
             light_grid, light_trellis, gray125, gray0625",
            pattern
        )),
    }
}

/// Parse a `border_diagonal_type` name into `FormatDiagonalBorder`.
fn parse_diagonal_type(diagonal: &str) -> Result<FormatDiagonalBorder, String> {
    match diagonal.to_lowercase().as_str() {
        "up" => Ok(FormatDiagonalBorder::BorderUp),
        "down" => Ok(FormatDiagonalBorder::BorderDown),
        "up_down" => Ok(FormatDiagonalBorder::BorderUpDown),
        _ => Err(format!(
            "Unknown diagonal border type '{}'. Valid values: up, down, up_down",
            diagonal
        )),
    }
}

/// Parse a `reading_order` name into the crate's 0/1/2 reading direction.
fn parse_reading_order(order: &str) -> Result<u8, String> {
    match order.to_lowercase().as_str() {
        "context" => Ok(0),
        "left_to_right" => Ok(1),
        "right_to_left" => Ok(2),
        _ => Err(format!(
            "Unknown reading order '{}'. Valid values: context, left_to_right, right_to_left",
            order
        )),
    }
}

/// Parse header format dictionary into rust_xlsxwriter Format
/// Delegates to parse_format_dict at cell scope (no `num_format`).
/// `context` (e.g. `"header_format"` or `"merged_ranges['A1:B1']"`) is
/// prepended to any error so it can be traced back to its source option.
pub(crate) fn parse_header_format(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
) -> Result<Format, String> {
    parse_format_dict(py, fmt_dict, FormatScope::Cell, context)
}

/// Parse a rich text segment format dictionary into rust_xlsxwriter Format.
///
/// Rich text segments are inline runs inside one cell, so only font-level
/// properties reach the XML — borders, alignment and wrapping are cell-level
/// and Excel drops them. They are rejected rather than accepted-and-ignored,
/// so a caller finds out instead of wondering why nothing rendered.
/// `context` (e.g. `"rich_text['A1']"`) is prepended to any error.
pub(crate) fn parse_rich_text_format(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
) -> Result<Format, String> {
    parse_format_dict(py, fmt_dict, FormatScope::Font, context)
}

/// Keys a cell format takes that a conditional format's differential style
/// (`<dxf>`) cannot carry. rust_xlsxwriter writes a dxf's font effects,
/// colours, fill and four side borders, and drops the rest without a word:
/// no `<alignment>`, no `<protection>`, no diagonal border, and `vertAlign`
/// only when some other font property happens to be set.
///
/// The keys the caller in `apply/conditional_formats.rs` already refuses
/// (font name and size, alignment, wrapping, quote prefix) are not repeated.
const FORMAT_KEYS_NOT_IN_DXF: &[&str] = &[
    "font_script",
    "rotation",
    "indent",
    "shrink",
    "reading_order",
    "locked",
    "hidden",
    "border_diagonal",
    "border_diagonal_color",
    "border_diagonal_type",
];

/// Parse the `format` dict of a conditional format rule.
///
/// The same keys as a column format, less those a differential style cannot
/// carry ([`FORMAT_KEYS_NOT_IN_DXF`]) and less the two accounting underlines,
/// which Excel's conditional format dialog does not offer.
pub(crate) fn parse_conditional_format(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
) -> Result<Format, String> {
    for key in FORMAT_KEYS_NOT_IN_DXF {
        if fmt_dict.get(*key).is_some_and(|v| !v.bind(py).is_none()) {
            return Err(format!(
                "{}: '{}' is not supported in conditional formats; use column_formats instead",
                context, key
            ));
        }
    }
    if let Some(FormatUnderline::SingleAccounting | FormatUnderline::DoubleAccounting) =
        get_underline_field(py, fmt_dict, context)?
    {
        return Err(format!(
            "{}: 'underline' accounting styles are not supported in conditional formats; \
             use 'single' or 'double'",
            context
        ));
    }
    parse_format_dict(py, fmt_dict, FormatScope::Column, context)
}

/// Which format keys are meaningful for the thing being formatted.
///
/// The distinction is what Excel actually honours: an inline text run carries
/// font properties only, a cell adds geometry (borders/alignment/wrap), and a
/// column/conditional/checkbox format adds a number format on top.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum FormatScope {
    /// Inline text runs (`rich_text` segments) — font properties only.
    Font,
    /// Cell formats without a number format (`header_format`, merged ranges).
    Cell,
    /// Cell formats that also accept `num_format`.
    Column,
}

impl FormatScope {
    /// The keys this scope accepts, in the order they should be listed to a
    /// user whose typo just got rejected.
    ///
    /// Composed rather than listed per scope: the scopes nest, so a key
    /// declared once cannot end up in one of them and not the other.
    fn valid_keys(self) -> Vec<&'static str> {
        let mut keys = FORMAT_KEYS_FONT.to_vec();
        if self == FormatScope::Font {
            return keys;
        }
        keys.extend_from_slice(FORMAT_KEYS_CELL);
        if self == FormatScope::Column {
            keys.extend_from_slice(FORMAT_KEYS_COLUMN);
        }
        keys
    }
}

/// Font-level keys — the only ones an inline text run can carry. Kept in sync
/// with the `RichTextFormat` TypedDict in `python/xlsxturbo/types.py`.
///
/// `bg_color` is a cell fill, not a font property: an inline run has no fill in
/// OOXML, and until 1.6.0 a segment's `bg_color` was accepted and written
/// nowhere. It belongs with the cell keys below.
const FORMAT_KEYS_FONT: &[&str] = &[
    "bold",
    "italic",
    "underline",
    "font_color",
    "font_size",
    "font_name",
    "strikethrough",
    "font_script",
];

/// Cell geometry — what `Cell` scope and above add to the font keys. The font
/// keys are not restated here; [`FormatScope::valid_keys`] concatenates them.
const FORMAT_KEYS_CELL: &[&str] = &[
    "bg_color",
    "border",
    "border_left",
    "border_right",
    "border_top",
    "border_bottom",
    "border_color",
    "align_horizontal",
    "align_vertical",
    "wrap_text",
    "quote_prefix",
    "border_left_color",
    "border_right_color",
    "border_top_color",
    "border_bottom_color",
    "border_diagonal",
    "border_diagonal_color",
    "border_diagonal_type",
    "pattern",
    "fg_color",
    "rotation",
    "indent",
    "shrink",
    "reading_order",
    "locked",
    "hidden",
];

/// Keys accepted only at `Column` scope.
const FORMAT_KEYS_COLUMN: &[&str] = &["num_format"];

/// Extract a border field accepting bool (True=thin) or a style name string.
/// None, missing, or `false` return Ok(None). Unknown types error.
///
/// `OptionMap` has no "bool-or-string" accessor (this is the only field that
/// needs one), so this binds and inspects the raw entry directly rather than
/// forcing a single type through `.string`/`.bool`.
fn get_border_field(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
    key: &str,
) -> Result<Option<FormatBorder>, String> {
    let Some(obj) = fmt_dict.get(key) else {
        return Ok(None);
    };
    let bound = obj.bind(py);
    if bound.is_none() {
        return Ok(None);
    }
    if let Ok(style_str) = bound.extract::<String>() {
        return Ok(Some(parse_border_style(&style_str).in_field(context, key)?));
    }
    if let Ok(flag) = bound.extract::<bool>() {
        return Ok(if flag { Some(FormatBorder::Thin) } else { None });
    }
    Err(format!(
        "{}: '{}' must be a bool or a style name string, got {}",
        context,
        key,
        pytype_name(bound)
    ))
}

/// Extract `underline`: a bool (True = single, the only form before the
/// style names were added) or an underline style name. None, missing or
/// `false` return Ok(None).
fn get_underline_field(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
) -> Result<Option<FormatUnderline>, String> {
    let Some(obj) = fmt_dict.get("underline") else {
        return Ok(None);
    };
    let bound = obj.bind(py);
    if bound.is_none() {
        return Ok(None);
    }
    if let Ok(style_str) = bound.extract::<String>() {
        return Ok(Some(
            parse_underline_style(&style_str).in_field(context, "underline")?,
        ));
    }
    if let Ok(flag) = bound.extract::<bool>() {
        return Ok(flag.then_some(FormatUnderline::Single));
    }
    Err(format!(
        "{}: 'underline' must be a bool or an underline style name string, got {}",
        context,
        pytype_name(bound)
    ))
}

/// Which border sides end up with a style, for refusing a side colour that
/// would colour nothing. `border` covers all four; a per-side key adds one.
fn side_has_border(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
    side_key: &str,
) -> Result<bool, String> {
    Ok(get_border_field(py, fmt_dict, context, "border")?.is_some()
        || get_border_field(py, fmt_dict, context, side_key)?.is_some())
}

/// The cell-level keys added after the original set: per-side and diagonal
/// border colours, pattern fills, text orientation and protection flags.
///
/// Each pairing the crate would write but Excel would not show is refused
/// here, before anything reaches the XML: a side colour with no border on that
/// side, a diagonal without a direction (or the reverse), a pattern colour
/// without a pattern, a shrink the crate drops silently next to wrapping or a
/// fill-type alignment, and an indent beside an alignment the crate would
/// overwrite with `left`.
fn apply_cell_extras(
    view: &OptionMap<'_, '_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    mut format: Format,
) -> Result<Format, String> {
    let py = view.py();
    let context = view.context();

    // Applied after `border_color` (in `parse_format_dict`), so a side colour
    // overrides the all-sides one.
    type ColorSetter = fn(Format, u32) -> Format;
    let side_setters: [(&str, &str, ColorSetter); 4] = [
        ("border_left_color", "border_left", |f, c| {
            f.set_border_left_color(c)
        }),
        ("border_right_color", "border_right", |f, c| {
            f.set_border_right_color(c)
        }),
        ("border_top_color", "border_top", |f, c| {
            f.set_border_top_color(c)
        }),
        ("border_bottom_color", "border_bottom", |f, c| {
            f.set_border_bottom_color(c)
        }),
    ];
    for (key, side_key, setter) in side_setters {
        if let Some(color_str) = view.string(key)? {
            let color = parse_color(&color_str).in_field(context, key)?;
            if !side_has_border(py, fmt_dict, context, side_key)? {
                return Err(format!(
                    "{}: '{}' needs a border on that side; set 'border' or '{}'",
                    context, key, side_key
                ));
            }
            format = setter(format, color);
        }
    }

    let diagonal = get_border_field(py, fmt_dict, context, "border_diagonal")?;
    let diagonal_type = view
        .string("border_diagonal_type")?
        .map(|s| parse_diagonal_type(&s).in_field(context, "border_diagonal_type"))
        .transpose()?;
    let diagonal_color = view
        .string("border_diagonal_color")?
        .map(|s| parse_color(&s).in_field(context, "border_diagonal_color"))
        .transpose()?;
    match (diagonal, diagonal_type) {
        (Some(style), Some(kind)) => {
            format = format
                .set_border_diagonal(style)
                .set_border_diagonal_type(kind);
        }
        (Some(_), None) => {
            return Err(format!(
                "{}: 'border_diagonal' needs 'border_diagonal_type' ('up', 'down' or \
                 'up_down'); without it no diagonal is drawn",
                context
            ));
        }
        (None, Some(_)) => {
            return Err(format!(
                "{}: 'border_diagonal_type' needs 'border_diagonal' (True or a border style)",
                context
            ));
        }
        (None, None) => {}
    }
    if let Some(color) = diagonal_color {
        if diagonal.is_none() {
            return Err(format!(
                "{}: 'border_diagonal_color' needs 'border_diagonal' and 'border_diagonal_type'",
                context
            ));
        }
        format = format.set_border_diagonal_color(color);
    }

    let pattern = view
        .string("pattern")?
        .map(|s| parse_fill_pattern(&s).in_field(context, "pattern"))
        .transpose()?;
    if let Some(pattern) = pattern {
        format = format.set_pattern(pattern);
    }
    if let Some(color_str) = view.string("fg_color")? {
        let color = parse_color(&color_str).in_field(context, "fg_color")?;
        if pattern.is_none() {
            return Err(format!(
                "{}: 'fg_color' is the colour of a fill pattern and needs 'pattern'; \
                 use 'bg_color' for a plain fill",
                context
            ));
        }
        // A solid fill has one colour. The writer swaps the two colours of a
        // solid cell fill, so `fg_color` beside `bg_color` would not be shown.
        if matches!(pattern, Some(FormatPattern::Solid)) {
            return Err(format!(
                "{}: 'fg_color' has no effect on a 'solid' pattern; give the fill colour as 'bg_color'",
                context
            ));
        }
        format = format.set_foreground_color(color);
    }

    if let Some(rotation) = view.i64("rotation")? {
        if !((-90..=90).contains(&rotation) || rotation == 270) {
            return Err(format!(
                "{}: 'rotation' must be between -90 and 90, or 270 for vertical text, got {}",
                context, rotation
            ));
        }
        // The range check above keeps the value inside i16.
        format = format.set_rotation(rotation as i16);
    }

    let align_horizontal = view.string("align_horizontal")?.map(|s| s.to_lowercase());
    if let Some(indent) = view.i64("indent")? {
        if !(0..=250).contains(&indent) {
            return Err(format!(
                "{}: 'indent' must be between 0 and 250, got {}",
                context, indent
            ));
        }
        if indent > 0 {
            match align_horizontal.as_deref() {
                None => format = format.set_align(FormatAlign::Left),
                Some("left" | "right" | "distributed") => {}
                Some(other) => {
                    return Err(format!(
                        "{}: 'indent' needs align_horizontal 'left', 'right' or \
                         'distributed', got '{}'",
                        context, other
                    ));
                }
            }
            // The range check above keeps the value inside u8.
            format = format.set_indent(indent as u8);
        }
    }

    if view.bool("shrink")?.unwrap_or(false) {
        if view.bool("wrap_text")?.unwrap_or(false) {
            return Err(format!(
                "{}: 'shrink' cannot be combined with 'wrap_text'; Excel applies only one",
                context
            ));
        }
        if let Some(align @ ("fill" | "justify" | "distributed")) = align_horizontal.as_deref() {
            return Err(format!(
                "{}: 'shrink' cannot be combined with align_horizontal '{}'",
                context, align
            ));
        }
        format = format.set_shrink();
    }

    if let Some(order_str) = view.string("reading_order")? {
        let order = parse_reading_order(&order_str).in_field(context, "reading_order")?;
        format = format.set_reading_direction(order);
    }

    if view.bool("locked")? == Some(false) {
        format = format.set_unlocked();
    }
    if view.bool("hidden")?.unwrap_or(false) {
        format = format.set_hidden();
    }

    Ok(format)
}

/// Shared format parser for header, column, and rich-text formats.
/// `scope` decides which keys are accepted (see [`FormatScope`]).
/// Unknown keys produce a clear error listing the valid options. `context`
/// (e.g. `"header_format"` or `"column_formats['price_*']"`) is prepended to
/// every error so it can be traced back to its source option.
fn parse_format_dict(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    scope: FormatScope,
    context: &str,
) -> Result<Format, String> {
    let view = OptionMap::new(py, fmt_dict, context.to_string());

    // Reject unknown keys so typos (e.g. 'color' vs 'font_color') surface
    // immediately rather than silently producing unformatted output. Keys that
    // are valid at a wider scope are rejected here too — an alignment on a rich
    // text run is a typo in the sense that matters: it will never render.
    view.reject_unknown(&scope.valid_keys())?;

    let mut format = Format::new();

    if view.bool("bold")?.unwrap_or(false) {
        format = format.set_bold();
    }

    if view.bool("italic")?.unwrap_or(false) {
        format = format.set_italic();
    }

    if let Some(style) = get_underline_field(py, fmt_dict, context)? {
        format = format.set_underline(style);
    }

    if view.bool("strikethrough")?.unwrap_or(false) {
        format = format.set_font_strikethrough();
    }

    if let Some(script_str) = view.string("font_script")? {
        format = format
            .set_font_script(parse_font_script(&script_str).in_field(context, "font_script")?);
    }

    if let Some(color_str) = view.string("bg_color")? {
        format =
            format.set_background_color(parse_color(&color_str).in_field(context, "bg_color")?);
    }

    if let Some(color_str) = view.string("font_color")? {
        format = format.set_font_color(parse_color(&color_str).in_field(context, "font_color")?);
    }

    if let Some(size) = view.non_negative_f64("font_size")? {
        format = format.set_font_size(size);
    }

    if let Some(name) = view.string("font_name")? {
        format = format.set_font_name(&name);
    }

    if view.bool("quote_prefix")?.unwrap_or(false) {
        format = format.set_quote_prefix();
    }

    if scope == FormatScope::Column {
        if let Some(num_fmt_str) = view.string("num_format")? {
            format = format.set_num_format(&num_fmt_str);
        }
    }

    // Borders: `border` applies to all four sides; per-side keys override.
    if let Some(style) = get_border_field(py, fmt_dict, context, "border")? {
        format = format.set_border(style);
    }

    for (key, setter) in [
        (
            "border_left",
            Format::set_border_left as fn(Format, FormatBorder) -> Format,
        ),
        (
            "border_right",
            Format::set_border_right as fn(Format, FormatBorder) -> Format,
        ),
        (
            "border_top",
            Format::set_border_top as fn(Format, FormatBorder) -> Format,
        ),
        (
            "border_bottom",
            Format::set_border_bottom as fn(Format, FormatBorder) -> Format,
        ),
    ] {
        if let Some(style) = get_border_field(py, fmt_dict, context, key)? {
            format = setter(format, style);
        }
    }

    if let Some(color_str) = view.string("border_color")? {
        format =
            format.set_border_color(parse_color(&color_str).in_field(context, "border_color")?);
    }

    if let Some(align_str) = view.string("align_horizontal")? {
        format = format.set_align(
            parse_horizontal_alignment(&align_str).in_field(context, "align_horizontal")?,
        );
    }

    if let Some(align_str) = view.string("align_vertical")? {
        format = format
            .set_align(parse_vertical_alignment(&align_str).in_field(context, "align_vertical")?);
    }

    if view.bool("wrap_text")?.unwrap_or(false) {
        format = format.set_text_wrap();
    }

    if scope != FormatScope::Font {
        format = apply_cell_extras(&view, fmt_dict, format)?;
    }

    Ok(format)
}

/// Parse column format dictionary into rust_xlsxwriter Format
/// Delegates to parse_format_dict with column-specific options enabled.
/// `context` (e.g. `"column_formats['price_*']"`) is prepended to every error.
pub(crate) fn parse_column_format(
    py: Python<'_>,
    fmt_dict: &HashMap<String, Py<PyAny>>,
    context: &str,
) -> Result<Format, String> {
    parse_format_dict(py, fmt_dict, FormatScope::Column, context)
}

/// Put the keys of `over` on top of those of `base`, one by one. A `None` in
/// `over` keeps the base value; any other value, `False` included, replaces it.
pub(crate) fn merge_format_dicts(
    py: Python<'_>,
    base: Option<&HashMap<String, Py<PyAny>>>,
    over: &HashMap<String, Py<PyAny>>,
) -> HashMap<String, Py<PyAny>> {
    let mut merged: HashMap<String, Py<PyAny>> = HashMap::new();
    for (key, value) in base.into_iter().flatten() {
        merged.insert(key.clone(), value.clone_ref(py));
    }
    for (key, value) in over {
        // A `None` under an unknown key still has to reach the key check.
        if !value.bind(py).is_none() || !merged.contains_key(key) {
            merged.insert(key.clone(), value.clone_ref(py));
        }
    }
    merged
}

/// The format dict a column name takes from a pattern-keyed option: that of the
/// first matching pattern, as [`build_column_formats`] decides it.
pub(crate) fn first_matching_format<'a>(
    name: &str,
    formats: Option<&'a IndexMap<String, HashMap<String, Py<PyAny>>>>,
) -> Option<&'a HashMap<String, Py<PyAny>>> {
    formats?
        .iter()
        .find(|(pattern, _)| matches_pattern(name, pattern))
        .map(|(_, dict)| dict)
}

/// Build the header format of each name in `names`: the frame's columns, then
/// the formula columns.
///
/// The first matching pattern of `overrides` wins, as in
/// [`build_column_formats`]. Its keys replace those of `base` one by one, a
/// `None` keeping the base value, and only the merged dict is parsed: a key such
/// as `border_left_color` may rest on a border that `base` sets.
pub(crate) fn build_header_formats(
    py: Python<'_>,
    names: &[&str],
    base: Option<&HashMap<String, Py<PyAny>>>,
    overrides: Option<&IndexMap<String, HashMap<String, Py<PyAny>>>>,
) -> Result<Vec<Option<Format>>, String> {
    let base_format = base
        .map(|dict| parse_header_format(py, dict, "header_format"))
        .transpose()?;
    let mut formats = vec![base_format; names.len()];
    let Some(overrides) = overrides else {
        return Ok(formats);
    };

    let mut decided = vec![false; names.len()];
    for (pattern, dict) in overrides {
        let context = format!("header_formats['{pattern}']");
        let merged = merge_format_dicts(py, base, dict);
        let format = parse_header_format(py, &merged, &context)?;

        let mut matched = false;
        for (index, name) in names.iter().enumerate() {
            if matches_pattern(name, pattern) {
                matched = true;
                if !decided[index] {
                    decided[index] = true;
                    formats[index] = Some(format.clone());
                }
            }
        }
        if !matched {
            return Err(format!("{context}: pattern matched no columns"));
        }
    }
    Ok(formats)
}

/// Build a vector of column formats, one for each column.
/// Returns None for columns with no matching pattern.
/// Uses IndexMap to preserve pattern order - first matching pattern wins.
pub(crate) fn build_column_formats(
    py: Python<'_>,
    columns: &[String],
    column_formats: &IndexMap<String, HashMap<String, Py<PyAny>>>,
) -> Result<Vec<Option<Format>>, String> {
    let mut parsed_formats = Vec::with_capacity(column_formats.len());
    for (pattern, fmt_dict) in column_formats {
        let format = parse_column_format(py, fmt_dict, &format!("column_formats['{}']", pattern))?;
        if !columns
            .iter()
            .any(|column| matches_pattern(column, pattern))
        {
            return Err(format!(
                "column_formats['{}']: pattern matched no columns",
                pattern
            ));
        }
        parsed_formats.push((pattern, format));
    }

    let mut formats = Vec::with_capacity(columns.len());

    for col_name in columns {
        // Find the first matching pattern (order preserved by IndexMap)
        let mut matched_format = None;
        for (pattern, format) in &parsed_formats {
            if matches_pattern(col_name, pattern) {
                matched_format = Some(format.clone());
                break;
            }
        }
        formats.push(matched_format);
    }

    Ok(formats)
}
