//! Image, checkbox, and textbox application helpers.

use crate::parse::{
    parse_anchored_cell_ref, parse_cell_ref, parse_color_enum, parse_column_format,
    WithOptionContext,
};
use crate::types::{pytype_name, CheckboxConfig, ImageConfig, OptionMap, TextboxConfig};
use indexmap::IndexMap;
use pyo3::prelude::*;
use rust_xlsxwriter::{
    Color, Image, ObjectMovement, Shape, ShapeFont, ShapeFormat, ShapeGradientFill,
    ShapeGradientFillType, ShapeGradientStop, ShapeLine, ShapeLineDashType, ShapePatternFill,
    ShapePatternFillType, ShapeSolidFill, ShapeText, ShapeTextDirection,
    ShapeTextHorizontalAlignment, ShapeTextVerticalAlignment, Url, Worksheet,
};
use std::collections::HashMap;

/// Read `key` as one of the names in `table`, case-insensitively.
fn choice<T: Clone>(
    view: &OptionMap<'_, '_>,
    key: &str,
    table: &[(&str, T)],
) -> Result<Option<T>, String> {
    let Some(value) = view.string(key)? else {
        return Ok(None);
    };
    let wanted = value.to_lowercase();
    table
        .iter()
        .find(|(name, _)| *name == wanted)
        .map(|(_, v)| Some(v.clone()))
        .ok_or_else(|| {
            let names: Vec<&str> = table.iter().map(|(name, _)| *name).collect();
            format!(
                "{}: unknown '{}' value '{}'. Valid: {}",
                view.context(),
                key,
                value,
                names.join(", ")
            )
        })
}

/// Read the `alt_text` of an image or textbox. A text over Excel's limit is
/// left out with a `RuntimeWarning`; the writer would drop it with a message on
/// stderr only. Refusing it, as comments and charts do, would fail exports that
/// work in 1.x.
fn alt_text(view: &OptionMap<'_, '_>) -> Result<Option<String>, String> {
    let Some(alt) = view.string("alt_text")? else {
        return Ok(None);
    };
    let units = alt.encode_utf16().count();
    if units > 255 {
        crate::errors::runtime_warning(
            view.py(),
            format!(
                "{}: 'alt_text' was not written: it must be at most 255 characters, got {}",
                view.context(),
                units
            ),
        )?;
        return Ok(None);
    }
    Ok(Some(alt))
}

/// The names of the `object_movement` key shared by charts, images and textboxes.
const OBJECT_MOVEMENTS: &[(&str, ObjectMovement)] = &[
    ("move_and_size", ObjectMovement::MoveAndSizeWithCells),
    (
        "move_but_dont_size",
        ObjectMovement::MoveButDontSizeWithCells,
    ),
    ("dont_move_or_size", ObjectMovement::DontMoveOrSizeWithCells),
    (
        "move_and_size_after",
        ObjectMovement::MoveAndSizeWithCellsAfter,
    ),
];

/// The `object_movement` key of a chart, image or textbox, case-insensitive.
/// One function for all three, so the value names and the message agree.
pub(super) fn object_movement(view: &OptionMap<'_, '_>) -> Result<Option<ObjectMovement>, String> {
    let Some(value) = view.string("object_movement")? else {
        return Ok(None);
    };
    let wanted = value.to_lowercase();
    OBJECT_MOVEMENTS
        .iter()
        .find(|(name, _)| *name == wanted)
        .map(|(_, movement)| Some(*movement))
        .ok_or_else(|| {
            let names: Vec<&str> = OBJECT_MOVEMENTS.iter().map(|(name, _)| *name).collect();
            format!(
                "Unknown object movement '{}'. Valid: {}",
                value,
                names.join(", ")
            )
        })
        .in_field(view.context(), "object_movement")
}

/// The largest size or offset, in pixels, that the pixel keys of a chart,
/// image or comment take.
///
/// rust_xlsxwriter turns a pixel position into a cell anchor by stepping
/// over the columns one at a time, with no bound: a far larger value anchors
/// the object past Excel's last column (XFD), and the time grows with the
/// value: a chart scale of 1e10 took 48 s in that loop (measured with
/// rust_xlsxwriter 0.105.0), 1e12 would take over an hour. 100,000 pixels is about 1,500 default columns,
/// far beyond any object a sheet shows and far inside the last column.
pub(super) const MAX_OBJECT_PIXELS: u32 = 100_000;

/// Refuse a pixel value above [`MAX_OBJECT_PIXELS`].
pub(super) fn check_object_pixels(
    view: &OptionMap<'_, '_>,
    key: &str,
    pixels: f64,
) -> Result<(), String> {
    if pixels > f64::from(MAX_OBJECT_PIXELS) {
        return Err(format!(
            "{}: '{}' must be at most {} pixels, got {}",
            view.context(),
            key,
            MAX_OBJECT_PIXELS,
            pixels
        ));
    }
    Ok(())
}

/// A pixel offset, 0 to [`MAX_OBJECT_PIXELS`].
fn pixel_offset(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<u32>, String> {
    let value = view.u32(key)?;
    if let Some(v) = value {
        check_object_pixels(view, key, f64::from(v))?;
    }
    Ok(value)
}

/// A size in pixels, 1 to [`MAX_OBJECT_PIXELS`]. rust_xlsxwriter ignores a
/// zero image size without a word and draws a zero-size note, so 0 is refused.
pub(super) fn pixel_size(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<u32>, String> {
    let value = pixel_offset(view, key)?;
    if value == Some(0) {
        return Err(format!(
            "{}: '{}' must be at least 1, got 0",
            view.context(),
            key
        ));
    }
    Ok(value)
}

/// A finite number above zero (a font size).
pub(super) fn positive_f64(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<f64>, String> {
    let value = view.finite_f64(key)?;
    if let Some(v) = value.filter(|&v| v <= 0.0) {
        return Err(format!(
            "{}: '{}' must be greater than 0, got {}",
            view.context(),
            key,
            v
        ));
    }
    Ok(value)
}

/// An integer percentage, 0 to 100. rust_xlsxwriter ignores a transparency
/// or gradient position above 100 silently, so it is refused here.
fn percent(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<u8>, String> {
    match view.i64(key)? {
        None => Ok(None),
        Some(v) if (0..=100).contains(&v) => Ok(Some(v as u8)),
        Some(v) => Err(format!(
            "{}: '{}' must be in the range 0-100, got {}",
            view.context(),
            key,
            v
        )),
    }
}

/// Refuse `key` alongside `other` when both are given.
fn refuse_together(view: &OptionMap<'_, '_>, key: &str, other: &str) -> Result<(), String> {
    let present = |k: &str| view.get(k).is_some_and(|v| !v.bind(view.py()).is_none());
    if present(key) && present(other) {
        return Err(format!(
            "{}: '{}' cannot be combined with '{}'",
            view.context(),
            key,
            other
        ));
    }
    Ok(())
}

/// Build the link of an image or textbox from `url` and `tip`.
fn object_url(view: &OptionMap<'_, '_>) -> Result<Option<Url>, String> {
    let url = view.string("url")?;
    let tip = view.string("tip")?;
    match (url, tip) {
        (Some(url), tip) => {
            let mut link = Url::new(url);
            if let Some(tip) = tip {
                link = link.set_tip(tip);
            }
            Ok(Some(link))
        }
        (None, Some(_)) => Err(format!("{}: 'tip' needs 'url'", view.context())),
        (None, None) => Ok(None),
    }
}

/// The image bytes of the `data` key.
fn image_data(view: &OptionMap<'_, '_>) -> Result<Vec<u8>, String> {
    let obj = view
        .get("data")
        .ok_or_else(|| format!("{}: missing 'data' key", view.context()))?
        .bind(view.py());
    if let Ok(bytes) = obj.cast::<pyo3::types::PyBytes>() {
        return Ok(bytes.as_bytes().to_vec());
    }
    if let Ok(array) = obj.cast::<pyo3::types::PyByteArray>() {
        return Ok(array.to_vec());
    }
    Err(format!(
        "{}: 'data' must be bytes, got {}",
        view.context(),
        pytype_name(obj)
    ))
}

/// How a `fit_to_cell` image is scaled into its cell.
///
/// Centred placement requires 0.106.0. In a zero-height row, older versions of
/// the writer underflowed there and anchored the image past Excel's last row.
#[derive(Clone, Copy)]
enum FitToCell {
    Stretch,
    KeepAspectRatio,
    Centered,
}

/// Where an image goes in its anchor cell.
enum Placement {
    /// At this pixel offset from the cell's top left corner.
    Offset(u32, u32),
    /// Scaled to the cell.
    Fit(FitToCell),
}

/// Keys that place or size an image a fit-to-cell insert computes itself.
const FIT_TO_CELL_CONFLICTS: &[&str] = &[
    "x_offset",
    "y_offset",
    "scale_width",
    "scale_height",
    "width",
    "height",
    "keep_aspect_ratio",
];

/// Apply images to worksheet
pub(crate) fn apply_images(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    images: &IndexMap<String, ImageConfig>,
) -> Result<(), String> {
    // The first three keep their place: the unknown-key message lists them first.
    const IMAGE_KEYS: &[&str] = &[
        "scale_width",
        "scale_height",
        "alt_text",
        "data",
        "x_offset",
        "y_offset",
        "width",
        "height",
        "keep_aspect_ratio",
        "fit_to_cell",
        "url",
        "tip",
        "decorative",
        "object_movement",
    ];

    for (cell_ref, config) in images {
        let context = format!("images['{}']", cell_ref);
        let (row, col) = parse_cell_ref(cell_ref).in_option(&context)?;
        let view = config
            .options
            .as_ref()
            .map(|opts| OptionMap::new(py, opts, context.clone()));

        let mut image = match &config.path {
            Some(path) => Image::new(path).map_err(|e| {
                format!(
                    "images['{}']: Failed to load image '{}': {}",
                    cell_ref, path, e
                )
            })?,
            None => {
                // `extract_images` admits a dict without `path` only when it
                // has `data`, so the options are present here.
                let view = view
                    .as_ref()
                    .ok_or_else(|| format!("{}: missing 'path' key", context))?;
                view.reject_unknown(IMAGE_KEYS)?;
                Image::new_from_buffer(&image_data(view)?).map_err(|e| {
                    format!(
                        "images['{}']: Failed to load image from 'data': {}",
                        cell_ref, e
                    )
                })?
            }
        };

        let mut placement = Placement::Offset(0, 0);
        // Apply options if provided
        if let Some(view) = &view {
            view.reject_unknown(IMAGE_KEYS)?;
            if let Some(scale) = view.finite_f64("scale_width")? {
                image = image.set_scale_width(scale);
            }
            if let Some(scale) = view.finite_f64("scale_height")? {
                image = image.set_scale_height(scale);
            }
            if let Some(alt) = alt_text(view)? {
                image = image.set_alt_text(&alt);
            }
            (image, placement) = apply_image_options(view, image)?;
        }

        match placement {
            Placement::Offset(x, y) => worksheet.insert_image_with_offset(row, col, &image, x, y),
            Placement::Fit(FitToCell::Centered) => {
                worksheet.insert_image_fit_to_cell_centered(row, col, &image)
            }
            Placement::Fit(FitToCell::Stretch) => {
                worksheet.insert_image_fit_to_cell(row, col, &image, false)
            }
            Placement::Fit(FitToCell::KeepAspectRatio) => {
                worksheet.insert_image_fit_to_cell(row, col, &image, true)
            }
        }
        .map_err(|e| format!("images['{}']: Failed to insert image: {}", cell_ref, e))?;
    }

    Ok(())
}

/// The image keys added after `scale_width`, `scale_height` and `alt_text`.
///
/// Returns the image and where it goes in its anchor cell.
fn apply_image_options(
    view: &OptionMap<'_, '_>,
    mut image: Image,
) -> Result<(Image, Placement), String> {
    refuse_together(view, "width", "scale_width")?;
    refuse_together(view, "height", "scale_height")?;

    let fit = choice(
        view,
        "fit_to_cell",
        &[
            ("stretch", FitToCell::Stretch),
            ("keep_aspect_ratio", FitToCell::KeepAspectRatio),
            ("centered", FitToCell::Centered),
        ],
    )?;
    if fit.is_some() {
        for key in FIT_TO_CELL_CONFLICTS {
            refuse_together(view, "fit_to_cell", key)?;
        }
    }

    // A size in pixels. Computed from the image's own size and DPI, as
    // `set_scale_to_size` does: `Image::set_width` divides by the pixel width
    // alone, so a 72 dpi image came out a third larger than asked.
    let width = pixel_size(view, "width")?;
    let height = pixel_size(view, "height")?;
    let keep = view.bool("keep_aspect_ratio")?;
    if keep.is_some() && (width.is_none() || height.is_none()) {
        return Err(format!(
            "{}: 'keep_aspect_ratio' needs both 'width' and 'height'",
            view.context()
        ));
    }
    match (width, height) {
        (Some(w), Some(h)) => {
            image = image.set_scale_to_size(w, h, keep.unwrap_or(false));
        }
        (w, h) => {
            if let Some(w) = w {
                let scale = f64::from(w) / image.width() * (image.width_dpi() / 96.0);
                image = image.set_scale_width(scale);
            }
            if let Some(h) = h {
                let scale = f64::from(h) / image.height() * (image.height_dpi() / 96.0);
                image = image.set_scale_height(scale);
            }
        }
    }

    if let Some(decorative) = view.bool("decorative")? {
        image = image.set_decorative(decorative);
    }
    if let Some(link) = object_url(view)? {
        image = image
            .set_url(link)
            .map_err(|e| format!("{}: 'url': {}", view.context(), e))?;
    }
    if let Some(movement) = object_movement(view)? {
        image = image.set_object_movement(movement);
    }

    let x = pixel_offset(view, "x_offset")?.unwrap_or(0);
    let y = pixel_offset(view, "y_offset")?.unwrap_or(0);
    let placement = match fit {
        Some(fit) => Placement::Fit(fit),
        None => Placement::Offset(x, y),
    };
    Ok((image, placement))
}

/// Apply checkboxes to worksheet
pub(crate) fn apply_checkboxes(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    checkboxes: &IndexMap<String, CheckboxConfig>,
) -> Result<(), String> {
    for (cell_ref, config) in checkboxes {
        let (row, col) =
            parse_cell_ref(cell_ref).in_option(&format!("checkboxes['{}']", cell_ref))?;

        if let Some(fmt_dict) = &config.format {
            let fmt = parse_column_format(py, fmt_dict, &format!("checkboxes['{}']", cell_ref))?;
            worksheet
                .insert_checkbox_with_format(row, col, config.checked, &fmt)
                .map_err(|e| format!("checkboxes['{}']: {}", cell_ref, e))?;
        } else {
            worksheet
                .insert_checkbox(row, col, config.checked)
                .map_err(|e| format!("checkboxes['{}']: {}", cell_ref, e))?;
        }
    }

    Ok(())
}

/// Build a `ShapeFont` from a font option dict, validating keys.
fn build_shape_font(
    py: Python<'_>,
    cell_ref: &str,
    font_dict: &HashMap<String, Py<PyAny>>,
) -> Result<ShapeFont, String> {
    const FONT_KEYS: &[&str] = &[
        "name",
        "size",
        "bold",
        "italic",
        "underline",
        "color",
        "strikethrough",
    ];
    let view = OptionMap::new(py, font_dict, format!("textboxes['{}']: 'font'", cell_ref));
    view.reject_unknown(FONT_KEYS)?;

    let mut font = ShapeFont::new();
    if let Some(name) = view.string("name")? {
        font = font.set_name(&name);
    }
    if let Some(size) = view.non_negative_f64("size")? {
        font = font.set_size(size);
    }
    if view.bool("bold")?.unwrap_or(false) {
        font = font.set_bold();
    }
    if view.bool("italic")?.unwrap_or(false) {
        font = font.set_italic();
    }
    if view.bool("underline")?.unwrap_or(false) {
        font = font.set_underline();
    }
    if let Some(s) = view.string("color")? {
        let color = parse_color_enum(&s).in_field(view.context(), "color")?;
        font = font.set_color(color);
    }
    if view.bool("strikethrough")?.unwrap_or(false) {
        font = font.set_strikethrough();
    }
    // `ShapeFont::set_right_to_left` is not offered: rust_xlsxwriter 0.105.0
    // stores it but writes nothing for it in a textbox, so it would change
    // nothing in the file.
    Ok(font)
}

/// Pattern names, as XlsxWriter for Python spells them, and the pattern each
/// stands for. The names follow Excel's pattern dialog; the order is Excel's.
const PATTERNS: &[(&str, ShapePatternFillType)] = &[
    ("percent_5", ShapePatternFillType::Dotted5Percent),
    ("percent_10", ShapePatternFillType::Dotted10Percent),
    ("percent_20", ShapePatternFillType::Dotted20Percent),
    ("percent_25", ShapePatternFillType::Dotted25Percent),
    ("percent_30", ShapePatternFillType::Dotted30Percent),
    ("percent_40", ShapePatternFillType::Dotted40Percent),
    ("percent_50", ShapePatternFillType::Dotted50Percent),
    ("percent_60", ShapePatternFillType::Dotted60Percent),
    ("percent_70", ShapePatternFillType::Dotted70Percent),
    ("percent_75", ShapePatternFillType::Dotted75Percent),
    ("percent_80", ShapePatternFillType::Dotted80Percent),
    ("percent_90", ShapePatternFillType::Dotted90Percent),
    (
        "light_downward_diagonal",
        ShapePatternFillType::DiagonalStripesLightDownwards,
    ),
    (
        "light_upward_diagonal",
        ShapePatternFillType::DiagonalStripesLightUpwards,
    ),
    (
        "dark_downward_diagonal",
        ShapePatternFillType::DiagonalStripesDarkDownwards,
    ),
    (
        "dark_upward_diagonal",
        ShapePatternFillType::DiagonalStripesDarkUpwards,
    ),
    (
        "wide_downward_diagonal",
        ShapePatternFillType::DiagonalStripesWideDownwards,
    ),
    (
        "wide_upward_diagonal",
        ShapePatternFillType::DiagonalStripesWideUpwards,
    ),
    ("light_vertical", ShapePatternFillType::VerticalStripesLight),
    (
        "light_horizontal",
        ShapePatternFillType::HorizontalStripesLight,
    ),
    (
        "narrow_vertical",
        ShapePatternFillType::VerticalStripesNarrow,
    ),
    (
        "narrow_horizontal",
        ShapePatternFillType::HorizontalStripesNarrow,
    ),
    ("dark_vertical", ShapePatternFillType::VerticalStripesDark),
    (
        "dark_horizontal",
        ShapePatternFillType::HorizontalStripesDark,
    ),
    (
        "dashed_downward_diagonal",
        ShapePatternFillType::StripesBackslashes,
    ),
    (
        "dashed_upward_diagonal",
        ShapePatternFillType::StripesForwardSlashes,
    ),
    (
        "dashed_horizontal",
        ShapePatternFillType::HorizontalStripesAlternating,
    ),
    (
        "dashed_vertical",
        ShapePatternFillType::VerticalStripesAlternating,
    ),
    ("small_confetti", ShapePatternFillType::SmallConfetti),
    ("large_confetti", ShapePatternFillType::LargeConfetti),
    ("zigzag", ShapePatternFillType::Zigzag),
    ("wave", ShapePatternFillType::Wave),
    ("diagonal_brick", ShapePatternFillType::DiagonalBrick),
    ("horizontal_brick", ShapePatternFillType::HorizontalBrick),
    ("weave", ShapePatternFillType::Weave),
    ("plaid", ShapePatternFillType::Plaid),
    ("divot", ShapePatternFillType::Divot),
    ("dotted_grid", ShapePatternFillType::DottedGrid),
    ("dotted_diamond", ShapePatternFillType::DottedDiamond),
    ("shingle", ShapePatternFillType::Shingle),
    ("trellis", ShapePatternFillType::Trellis),
    ("sphere", ShapePatternFillType::Sphere),
    ("small_grid", ShapePatternFillType::SmallGrid),
    ("large_grid", ShapePatternFillType::LargeGrid),
    ("small_check", ShapePatternFillType::SmallCheckerboard),
    ("large_check", ShapePatternFillType::LargeCheckerboard),
    (
        "outlined_diamond",
        ShapePatternFillType::OutlinedDiamondGrid,
    ),
    ("solid_diamond", ShapePatternFillType::SolidDiamondGrid),
];

/// Build the `fill_pattern` of a textbox.
fn build_pattern_fill(
    py: Python<'_>,
    context: &str,
    fill: &HashMap<String, Py<PyAny>>,
) -> Result<ShapePatternFill, String> {
    let view = OptionMap::new(py, fill, format!("{}: 'fill_pattern'", context));
    view.reject_unknown(&["pattern", "fg_color", "bg_color"])?;
    let pattern = choice(&view, "pattern", PATTERNS)?
        .ok_or_else(|| format!("{}: missing 'pattern' key", view.context()))?;
    let mut out = ShapePatternFill::new().set_pattern(pattern);
    if let Some(s) = view.string("fg_color")? {
        out = out.set_foreground_color(parse_color_enum(&s).in_field(view.context(), "fg_color")?);
    }
    if let Some(s) = view.string("bg_color")? {
        out = out.set_background_color(parse_color_enum(&s).in_field(view.context(), "bg_color")?);
    }
    Ok(out)
}

/// Build the `fill_gradient` of a textbox.
///
/// rust_xlsxwriter only prints a warning to stderr for a stop count outside
/// 2-10, a position above 100 or an angle of 360 or more, and then writes the
/// gradient without them, so each is refused here.
fn build_gradient_fill(
    py: Python<'_>,
    context: &str,
    fill: &HashMap<String, Py<PyAny>>,
) -> Result<ShapeGradientFill, String> {
    let view = OptionMap::new(py, fill, format!("{}: 'fill_gradient'", context));
    view.reject_unknown(&["colors", "positions", "type", "angle"])?;
    let ctx = view.context().to_string();

    let colors: Vec<Color> = view
        .list("colors")?
        .ok_or_else(|| format!("{}: missing 'colors' key", ctx))?
        .iter()
        .enumerate()
        .map(|(i, item)| {
            let s: String = item.extract().map_err(|_| {
                format!(
                    "{}: 'colors'[{}] must be a string, got {}",
                    ctx,
                    i,
                    pytype_name(item)
                )
            })?;
            parse_color_enum(&s).map_err(|e| format!("{}: 'colors'[{}]: {}", ctx, i, e))
        })
        .collect::<Result<_, _>>()?;
    if !(2..=10).contains(&colors.len()) {
        return Err(format!(
            "{}: 'colors' must hold 2 to 10 colors, got {}",
            ctx,
            colors.len()
        ));
    }

    let positions: Vec<u8> = match view.list("positions")? {
        Some(items) => {
            let mut positions = Vec::with_capacity(items.len());
            for (i, item) in items.iter().enumerate() {
                let position = if item.is_instance_of::<pyo3::types::PyBool>() {
                    None
                } else {
                    item.extract::<i64>().ok()
                };
                match position {
                    Some(p) if (0..=100).contains(&p) => positions.push(p as u8),
                    Some(p) => {
                        return Err(format!(
                            "{}: 'positions'[{}] must be in the range 0-100, got {}",
                            ctx, i, p
                        ))
                    }
                    None => {
                        return Err(format!(
                            "{}: 'positions'[{}] must be an integer, got {}",
                            ctx,
                            i,
                            pytype_name(item)
                        ))
                    }
                }
            }
            if positions.len() != colors.len() {
                return Err(format!(
                    "{}: 'positions' must have one entry per color: {} colors, {} positions",
                    ctx,
                    colors.len(),
                    positions.len()
                ));
            }
            if positions.windows(2).any(|w| w[0] > w[1]) {
                return Err(format!(
                    "{}: 'positions' must be in ascending order, got {:?}",
                    ctx, positions
                ));
            }
            positions
        }
        // The defaults XlsxWriter for Python uses; beyond four colors the
        // positions have to be given.
        None => match colors.len() {
            2 => vec![0, 100],
            3 => vec![0, 50, 100],
            4 => vec![0, 33, 66, 100],
            n => {
                return Err(format!(
                    "{}: 'positions' is required with more than 4 colors, got {} colors",
                    ctx, n
                ))
            }
        },
    };

    let stops: Vec<ShapeGradientStop> = colors
        .into_iter()
        .zip(positions)
        .map(|(color, position)| ShapeGradientStop::new(color, position))
        .collect();
    let mut gradient = ShapeGradientFill::new().set_gradient_stops(&stops);

    let gradient_type = choice(
        &view,
        "type",
        &[
            ("linear", ShapeGradientFillType::Linear),
            ("radial", ShapeGradientFillType::Radial),
            ("rectangular", ShapeGradientFillType::Rectangular),
            ("path", ShapeGradientFillType::Path),
        ],
    )?;
    if let Some(t) = gradient_type {
        gradient = gradient.set_type(t);
    }
    if let Some(angle) = view.i64("angle")? {
        if !matches!(gradient_type, None | Some(ShapeGradientFillType::Linear)) {
            return Err(format!(
                "{}: 'angle' applies only to a 'linear' gradient",
                ctx
            ));
        }
        if !(0..360).contains(&angle) {
            return Err(format!(
                "{}: 'angle' must be in the range 0-359, got {}",
                ctx, angle
            ));
        }
        gradient = gradient.set_angle(angle as u16);
    }
    Ok(gradient)
}

/// Check a `text_link` value: a cell reference, optionally with a sheet name
/// and `$` signs, like `A1`, `=$B$2` or `'My Sheet'!C3`.
fn check_text_link(context: &str, link: &str) -> Result<(), String> {
    let body = link.strip_prefix('=').unwrap_or(link);
    let (sheet, cell) = match body.rsplit_once('!') {
        Some((sheet, cell)) => (Some(sheet), cell),
        None => (None, body),
    };
    let bad = || {
        format!(
            "{}: 'text_link' must be a cell reference such as 'A1' or 'Sheet1!$B$2', got '{}'",
            context, link
        )
    };
    if sheet.is_some_and(|s| s.is_empty() || s == "''") {
        return Err(bad());
    }
    parse_anchored_cell_ref(cell).map(|_| ()).map_err(|_| bad())
}

/// Keys that describe a textbox outline; `show_line: False` removes it.
const LINE_KEYS: &[&str] = &[
    "line_color",
    "line_width",
    "line_dash_type",
    "line_transparency",
];

/// Build the textbox outline and fill, or `None` when no key asks for one, so
/// a textbox without them keeps the format it had before they existed.
fn build_shape_format(
    py: Python<'_>,
    view: &OptionMap<'_, '_>,
) -> Result<Option<ShapeFormat>, String> {
    let context = view.context().to_string();
    let mut format = ShapeFormat::new();
    let mut used = false;

    // Fill: at most one kind, because Excel writes only one.
    let fill_kinds = ["fill_color", "fill_pattern", "fill_gradient"];
    for (i, a) in fill_kinds.iter().enumerate() {
        for b in &fill_kinds[i + 1..] {
            refuse_together(view, a, b)?;
        }
    }
    let show_fill = view.bool("show_fill")?;
    if show_fill == Some(false) {
        for key in fill_kinds.iter().chain(&["fill_transparency"]) {
            refuse_together(view, "show_fill", key)?;
        }
        format = format.set_no_fill();
        used = true;
    }
    let fill_transparency = percent(view, "fill_transparency")?;
    if let Some(s) = view.string("fill_color")? {
        let color = parse_color_enum(&s).in_field(&context, "fill_color")?;
        let mut fill = ShapeSolidFill::new().set_color(color);
        if let Some(t) = fill_transparency {
            fill = fill.set_transparency(t);
        }
        format = format.set_solid_fill(&fill);
        used = true;
    } else if fill_transparency.is_some() {
        return Err(format!(
            "{}: 'fill_transparency' needs 'fill_color'",
            context
        ));
    }
    if let Some(pattern) = view.dict("fill_pattern")? {
        format = format.set_pattern_fill(&build_pattern_fill(py, &context, &pattern)?);
        used = true;
    }
    if let Some(gradient) = view.dict("fill_gradient")? {
        format = format.set_gradient_fill(&build_gradient_fill(py, &context, &gradient)?);
        used = true;
    }

    // Line.
    if view.bool("show_line")? == Some(false) {
        for key in LINE_KEYS {
            refuse_together(view, "show_line", key)?;
        }
        format = format.set_no_line();
        used = true;
    }
    let mut line = ShapeLine::new();
    let mut line_used = false;
    let line_color = view.string("line_color")?;
    if let Some(s) = &line_color {
        line = line.set_color(parse_color_enum(s).in_field(&context, "line_color")?);
        line_used = true;
    }
    if let Some(width) = view.non_negative_f64("line_width")? {
        // rust_xlsxwriter ignores a width above Excel's 1584 points silently.
        if width > 1584.0 {
            return Err(format!(
                "{}: 'line_width' must be at most 1584 points, got {}",
                context, width
            ));
        }
        line = line.set_width(width);
        line_used = true;
    }
    let dash = choice(
        view,
        "line_dash_type",
        &[
            ("solid", ShapeLineDashType::Solid),
            ("round_dot", ShapeLineDashType::RoundDot),
            ("square_dot", ShapeLineDashType::SquareDot),
            ("dash", ShapeLineDashType::Dash),
            ("dash_dot", ShapeLineDashType::DashDot),
            ("long_dash", ShapeLineDashType::LongDash),
            ("long_dash_dot", ShapeLineDashType::LongDashDot),
            ("long_dash_dot_dot", ShapeLineDashType::LongDashDotDot),
        ],
    )?;
    if let Some(dash) = dash {
        line = line.set_dash_type(dash);
        line_used = true;
    }
    if let Some(t) = percent(view, "line_transparency")? {
        // The crate writes a line transparency only inside an explicit line
        // colour, so without one it would be dropped from the file.
        if line_color.is_none() {
            return Err(format!(
                "{}: 'line_transparency' needs 'line_color'",
                context
            ));
        }
        line = line.set_transparency(t);
    }
    if line_used {
        format = format.set_line(&line);
        used = true;
    }

    Ok(used.then_some(format))
}

/// Build the text alignment and direction, or `None` when no key asks for one.
fn build_text_options(view: &OptionMap<'_, '_>) -> Result<Option<ShapeText>, String> {
    let horizontal = choice(
        view,
        "align_horizontal",
        &[
            ("left", ShapeTextHorizontalAlignment::Left),
            ("center", ShapeTextHorizontalAlignment::Center),
            ("right", ShapeTextHorizontalAlignment::Right),
        ],
    )?;
    let vertical = choice(
        view,
        "align_vertical",
        &[
            ("top", ShapeTextVerticalAlignment::Top),
            ("middle", ShapeTextVerticalAlignment::Middle),
            ("bottom", ShapeTextVerticalAlignment::Bottom),
            ("top_centered", ShapeTextVerticalAlignment::TopCentered),
            (
                "middle_centered",
                ShapeTextVerticalAlignment::MiddleCentered,
            ),
            (
                "bottom_centered",
                ShapeTextVerticalAlignment::BottomCentered,
            ),
        ],
    )?;
    let direction = choice(
        view,
        "text_direction",
        &[
            ("horizontal", ShapeTextDirection::Horizontal),
            ("rotate_90", ShapeTextDirection::Rotate90),
            ("rotate_270", ShapeTextDirection::Rotate270),
            (
                "rotate_90_east_asian",
                ShapeTextDirection::Rotate90EastAsian,
            ),
            ("stacked", ShapeTextDirection::Stacked),
        ],
    )?;
    if horizontal.is_none() && vertical.is_none() && direction.is_none() {
        return Ok(None);
    }
    let mut text = ShapeText::new();
    if let Some(h) = horizontal {
        text = text.set_horizontal_alignment(h);
    }
    if let Some(v) = vertical {
        text = text.set_vertical_alignment(v);
    }
    if let Some(d) = direction {
        text = text.set_direction(d);
    }
    Ok(Some(text))
}

/// Apply textboxes (floating text shapes) to worksheet
pub(crate) fn apply_textboxes(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    textboxes: &IndexMap<String, TextboxConfig>,
) -> Result<(), String> {
    const TEXTBOX_KEYS: &[&str] = &[
        "text",
        "width",
        "height",
        "x_offset",
        "y_offset",
        "font",
        "fill_color",
        "line_color",
        "alt_text",
        "align_horizontal",
        "align_vertical",
        "text_direction",
        "line_width",
        "line_dash_type",
        "line_transparency",
        "show_line",
        "fill_transparency",
        "show_fill",
        "fill_pattern",
        "fill_gradient",
        "url",
        "tip",
        "text_link",
        "object_movement",
    ];

    for (cell_ref, config) in textboxes {
        let (row, col) =
            parse_cell_ref(cell_ref).in_option(&format!("textboxes['{}']", cell_ref))?;

        let mut shape = Shape::textbox().set_text(config.text.as_str());

        let (x_offset, y_offset) = if let Some(opts) = &config.options {
            let view = OptionMap::new(py, opts, format!("textboxes['{}']", cell_ref));
            view.reject_unknown(TEXTBOX_KEYS)?;

            if let Some(w) = view.u32("width")? {
                shape = shape.set_width(w);
            }
            if let Some(h) = view.u32("height")? {
                shape = shape.set_height(h);
            }
            if let Some(alt) = alt_text(&view)? {
                shape = shape.set_alt_text(&alt);
            }

            // `view.dict` is the accessor for a nested dict: it produces the
            // same `textboxes['B2']: 'font'` context this site built by hand,
            // and names the type it actually received.
            if let Some(font_map) = view.dict("font")? {
                let font = build_shape_font(py, cell_ref, &font_map)?;
                shape = shape.set_font(&font);
            }

            if let Some(format) = build_shape_format(py, &view)? {
                shape = shape.set_format(&format);
            }
            if let Some(text_options) = build_text_options(&view)? {
                shape = shape.set_text_options(&text_options);
            }
            if let Some(link) = view.string("text_link")? {
                check_text_link(view.context(), &link)?;
                shape = shape.set_text_link(link.as_str());
            }
            if let Some(link) = object_url(&view)? {
                shape = shape
                    .set_url(link)
                    .map_err(|e| format!("{}: 'url': {}", view.context(), e))?;
            }
            if let Some(movement) = object_movement(&view)? {
                shape = shape.set_object_movement(movement);
            }

            let x = view.u32("x_offset")?.unwrap_or(0);
            let y = view.u32("y_offset")?.unwrap_or(0);
            (x, y)
        } else {
            (0, 0)
        };

        // insert_shape itself delegates to insert_shape_with_offset(row, col, shape, 0, 0),
        // so one call handles both offset and no-offset paths.
        worksheet
            .insert_shape_with_offset(row, col, &shape, x_offset, y_offset)
            .map_err(|e| format!("textboxes['{}']: {}", cell_ref, e))?;
    }

    Ok(())
}
