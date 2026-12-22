//! Python extraction functions for converting Python objects to Rust types

use crate::parse::{
    parse_cell_ref, parse_color, parse_horizontal_alignment, parse_vertical_alignment,
    MAX_COLUMN_1BASED, MAX_ROW_1BASED,
};
use crate::types::{
    mapping_as_dict, pydict_to_hashmap, pytype_name,
    reject_unknown_keys as types_reject_unknown_keys, sequence_as_list, CellWrite, ChartConfig,
    CheckboxConfig, Comment, ConditionalFormatConfigs, CustomPropertyValue, DocumentProperties,
    FreezePanes, HeaderFooter, Hyperlink, ImageConfig, MergedRange, OutlineGroup, PageSetup,
    PageView, PivotTableConfig, PrintImage, RichTextSegment, SheetConfig, SheetProtection,
    SheetView, SheetVisibility, SparklineConfig, TableColumnTotal, TableOptions, TextboxConfig,
    TotalFunction, UnprotectedRange, UtcSecond, ValidationConfig, PRINT_SECTIONS,
};
use indexmap::IndexMap;
use pyo3::prelude::*;
use std::collections::{BTreeMap, HashMap};

const SHEET_OPTION_NAMES: &[&str] = &[
    "header",
    "autofit",
    "table_style",
    "freeze_panes",
    "autofilter",
    "tab_color",
    "startrow",
    "column_widths",
    "row_heights",
    "table_name",
    "header_format",
    "column_formats",
    "conditional_formats",
    "formula_columns",
    "merged_ranges",
    "hyperlinks",
    "comments",
    "validations",
    "rich_text",
    "images",
    "checkboxes",
    "textboxes",
    "charts",
    "sparklines",
    "pivot_tables",
    "cells",
    "page_setup",
    "sheet_view",
    "protection",
    "table_options",
    "row_groups",
    "column_groups",
    "ignore_errors",
    "array_formulas",
    "header_formats",
];

/// Helper: extract a nested option value, classifying a conversion failure as a
/// `ConfigurationTypeError` that names the option and what was expected.
///
/// Exists because a bare `extract()?` propagates PyO3's own `TypeError`, which is
/// *outside* the public hierarchy. Until 0.19.1 that made `docs/errors.md`'s
/// promise — "every failure xlsxturbo itself raises is an `XlsxTurboError`" —
/// false for every nested key and value: a non-string `column_formats` key, a
/// non-string `formula_columns` value, a bad `merged_ranges` tuple element and
/// several more all escaped unclassified.
///
/// The reachability tests in `tests/test_errors.py` could not catch that. They
/// exercise one trigger per exported class, which proves those five paths reach
/// the hierarchy and says nothing about the population of extraction paths — a
/// consistency check proves agreement, never completeness. The guard that does
/// catch it is `TestNestedExtractionStaysInTheHierarchy` in that same file,
/// which drives a negative-input matrix across every extractor family.
///
/// Takes `$value` by reference so a temporary (`item.get_item(0)?`) lives to the
/// end of the macro's block and the caller's binding is not moved.
macro_rules! extract_typed {
    ($value:expr, $type_desc:literal, $($context:tt)+) => {{
        let value = &$value;
        value.extract().map_err(|_| {
            crate::errors::configuration_type(format!(
                "{}: expected {}, got {}",
                format!($($context)+),
                $type_desc,
                pytype_name(value)
            ))
        })?
    }};
}

/// Extract an optional scalar per-sheet option. A typed dict lookup reads only
/// supplied keys, even when a dict subclass implements `__missing__`.
macro_rules! extract_scalar {
    ($opts:expr, $config:expr, $key:literal, $field:ident, $type_desc:literal) => {
        if let Some(val) = $opts.get_item($key)?.filter(|v| !v.is_none()) {
            $config.$field = Some(val.extract().map_err(|_| {
                crate::errors::configuration_type(format!(
                    "sheet option '{}' must be {}, got {}",
                    $key,
                    $type_desc,
                    pytype_name(&val)
                ))
            })?);
        }
    };
}

/// Extract an optional mapping. An explicitly empty mapping overrides a
/// workbook-wide default for this sheet, while None inherits it.
macro_rules! extract_dict_field {
    ($opts:expr, $config:expr, $key:literal, $field:ident, $extractor:expr) => {
        if let Some(val) = $opts.get_item($key)?.filter(|v| !v.is_none()) {
            let dict = mapping_as_dict(&val)?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "sheet option '{}' must be a dict, got {}",
                    $key,
                    pytype_name(&val)
                ))
            })?;
            $config.$field = Some($extractor(&dict)?);
        }
    };
}

/// Extract an optional sequence, preserving an explicit empty sequence.
macro_rules! extract_list_field {
    ($opts:expr, $config:expr, $key:literal, $field:ident, $extractor:expr) => {
        if let Some(val) = $opts.get_item($key)?.filter(|v| !v.is_none()) {
            let list = sequence_as_list(&val)?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "sheet option '{}' must be a list, got {}",
                    $key,
                    pytype_name(&val)
                ))
            })?;
            $config.$field = Some($extractor(&list)?);
        }
    };
}

fn validate_sheet_option_keys(opts: &Bound<'_, pyo3::types::PyDict>) -> PyResult<()> {
    for key in opts.keys().iter() {
        let key_str: String = key.extract().map_err(|_| {
            crate::errors::configuration_type(format!(
                "Sheet option keys must be strings, got {}",
                pytype_name(&key)
            ))
        })?;
        if !SHEET_OPTION_NAMES.contains(&key_str.as_str()) {
            return Err(crate::errors::configuration(format!(
                "Unknown sheet option '{}'. Valid keys: {}",
                key_str,
                SHEET_OPTION_NAMES.join(", ")
            )));
        }
    }
    Ok(())
}

/// Reject any dict key not in `allowed`. Shared by the dict-form extractors
/// (comments, checkboxes, cells) that accept a handful of recognized keys and
/// previously dropped anything else silently. Delegates the actual
/// unknown-key policy to `types::reject_unknown_keys` (this crate's single
/// source of truth for that phrasing); this wrapper only does the PyO3 key
/// extraction.
fn reject_unknown_dict_keys(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
    allowed: &[&str],
) -> PyResult<()> {
    let mut key_strs: Vec<String> = Vec::with_capacity(dict.len());
    for key in dict.keys().iter() {
        let key_str: String = key.extract().map_err(|_| {
            crate::errors::configuration_type(format!(
                "{}: keys must be strings, got {}",
                context,
                pytype_name(&key)
            ))
        })?;
        key_strs.push(key_str);
    }
    types_reject_unknown_keys(key_strs.iter().map(String::as_str), context, None, allowed)
        .map_err(crate::errors::configuration)
}

/// Refuse a list item that is not a tuple before `len()` and `get_item(0)`
/// reach it.
///
/// Those two calls propagate PyO3's own error unclassified, so an item of the
/// wrong shape escaped the hierarchy entirely: measured through the shipped
/// 1.3.0 wheel, `dfs_to_xlsx([5], p)` raised
/// `builtins.TypeError: object of type 'int' has no len()` and
/// `dfs_to_xlsx([{"a": 1, "b": 2}], p)` raised `builtins.KeyError: 0` -- and a
/// `KeyError` is not caught by the `except (XlsxTurboError, TypeError)` that
/// `docs/errors.md` recommends, so it escapes even the documented catch. The
/// same pair of calls sits in `extract_merged_ranges` and `extract_hyperlinks`.
///
/// A `list` is accepted beside a `tuple` because both index the same way and
/// callers write either; a `str` is refused although it has `len()` and
/// indexes, since a two-character string would otherwise be silently read as a
/// two-element spec. `PyTuple` covers `namedtuple`, which is a subclass.
fn require_tuple_item(item: &Bound<'_, PyAny>, context: &str, shape: &str) -> PyResult<()> {
    if item.is_instance_of::<pyo3::types::PyTuple>() || item.is_instance_of::<pyo3::types::PyList>()
    {
        return Ok(());
    }
    Err(crate::errors::configuration_type(format!(
        "{}: expected {}, got {}",
        context,
        shape,
        pytype_name(item)
    )))
}

/// Extract sheet info from a Python tuple (supports both 2-tuple and 3-tuple formats)
/// 2-tuple: (df, sheet_name)
/// 3-tuple: (df, sheet_name, options_dict)
///
/// `index` is the item's position in the caller's `sheets` list, so a
/// wrong-shaped item can be pointed at rather than merely described.
pub(crate) fn extract_sheet_info<'py>(
    sheet_tuple: &Bound<'py, PyAny>,
    index: usize,
) -> PyResult<(Bound<'py, PyAny>, String, SheetConfig)> {
    require_tuple_item(
        sheet_tuple,
        &format!("sheets[{}]", index),
        "a (df, sheet_name[, options]) tuple",
    )?;
    let len: usize = sheet_tuple.len()?;

    if !(2..=3).contains(&len) {
        return Err(crate::errors::configuration(
            format!(
                "Sheet tuple must have exactly 2 or 3 elements, got {}: (df, sheet_name[, options_dict])",
                len
            ),
        ));
    }

    let df = sheet_tuple.get_item(0)?;
    let sheet_name: String = extract_typed!(
        sheet_tuple.get_item(1)?,
        "a string",
        "sheet tuple element 1 (sheet name)"
    );

    let config = if len >= 3 {
        let opts = sheet_tuple.get_item(2)?;
        if opts.is_none() {
            return Ok((df, sheet_name, SheetConfig::default()));
        }
        let opts = opts.cast::<pyo3::types::PyDict>().map_err(|_| {
            crate::errors::configuration_type(format!(
                "Sheet options must be a dict, got {}",
                pytype_name(&opts)
            ))
        })?;
        validate_sheet_option_keys(opts)?;
        let mut config = SheetConfig::default();

        // Extract scalar fields
        extract_scalar!(opts, config, "header", header, "a bool");
        extract_scalar!(opts, config, "autofit", autofit, "a bool");
        extract_scalar!(opts, config, "autofilter", autofilter, "a bool");
        if let Some(val) = opts.get_item("freeze_panes")?.filter(|v| !v.is_none()) {
            config.freeze_panes = Some(extract_freeze_panes(&val, "sheet option 'freeze_panes'")?);
        }
        // An explicitly supplied None disables the workbook-wide colour or style.
        if let Some(val) = opts.get_item("tab_color")? {
            config.tab_color = Some(if val.is_none() {
                None
            } else {
                Some(extract_tab_color(&val, "sheet option 'tab_color'")?)
            });
        }
        extract_scalar!(opts, config, "table_name", table_name, "a string");
        if let Some(val) = opts.get_item("startrow")?.filter(|v| !v.is_none()) {
            config.startrow = Some(extract_startrow(&val, "sheet option 'startrow'")?);
        }
        if let Some(val) = opts.get_item("table_style")? {
            config.table_style = Some(if val.is_none() {
                None
            } else {
                Some(extract_typed!(
                    val,
                    "a string",
                    "sheet option 'table_style'"
                ))
            });
        }

        // Extract complex dict fields
        extract_dict_field!(
            opts,
            config,
            "column_widths",
            column_widths,
            extract_column_widths
        );
        // Through the same extractor as the top-level kwarg, so a bool key, a
        // negative index or a non-finite height is refused identically wherever
        // it is written. Before this it went through `extract_scalar!`, which
        // let PyO3's `HashMap<u32, f64>` conversion decide -- and whose
        // wrong-type message read "must be a dict ..., got dict".
        extract_dict_field!(
            opts,
            config,
            "row_heights",
            row_heights,
            extract_row_heights
        );
        extract_dict_field!(
            opts,
            config,
            "header_format",
            header_format,
            extract_header_format
        );
        extract_dict_field!(
            opts,
            config,
            "header_formats",
            header_formats,
            extract_header_formats
        );
        extract_dict_field!(
            opts,
            config,
            "column_formats",
            column_formats,
            extract_column_formats
        );
        extract_dict_field!(
            opts,
            config,
            "conditional_formats",
            conditional_formats,
            extract_conditional_formats
        );
        extract_dict_field!(
            opts,
            config,
            "formula_columns",
            formula_columns,
            extract_formula_columns
        );
        extract_dict_field!(opts, config, "comments", comments, extract_comments);
        extract_dict_field!(
            opts,
            config,
            "validations",
            validations,
            extract_validations
        );
        extract_dict_field!(opts, config, "rich_text", rich_text, extract_rich_text);
        extract_dict_field!(opts, config, "images", images, extract_images);
        extract_dict_field!(opts, config, "checkboxes", checkboxes, extract_checkboxes);
        extract_dict_field!(opts, config, "textboxes", textboxes, extract_textboxes);
        extract_dict_field!(opts, config, "charts", charts, extract_charts);
        extract_dict_field!(opts, config, "sparklines", sparklines, extract_sparklines);
        extract_dict_field!(
            opts,
            config,
            "pivot_tables",
            pivot_tables,
            extract_pivot_tables
        );

        extract_dict_field!(opts, config, "cells", cells, extract_cells);
        extract_dict_field!(
            opts,
            config,
            "array_formulas",
            array_formulas,
            extract_array_formulas
        );
        extract_dict_field!(
            opts,
            config,
            "ignore_errors",
            ignore_errors,
            extract_ignore_errors
        );

        // Extract complex list fields
        extract_list_field!(
            opts,
            config,
            "merged_ranges",
            merged_ranges,
            extract_merged_ranges
        );
        extract_list_field!(opts, config, "hyperlinks", hyperlinks, extract_hyperlinks);
        extract_list_field!(opts, config, "row_groups", row_groups, extract_row_groups);
        extract_list_field!(
            opts,
            config,
            "column_groups",
            column_groups,
            extract_column_groups
        );

        // Through the same extractor as the keyword, with a context that names
        // the entry, since a failure here is about this sheet only.
        if let Some(val) = opts.get_item("page_setup")?.filter(|v| !v.is_none()) {
            let context = format!("sheets[{}] ('{}'): page_setup", index, sheet_name);
            let dict = mapping_as_dict(&val)?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "{} must be a dict, got {}",
                    context,
                    pytype_name(&val)
                ))
            })?;
            config.page_setup = Some(extract_page_setup(&dict, &context)?);
        }
        if let Some(val) = opts.get_item("sheet_view")?.filter(|v| !v.is_none()) {
            let context = format!("sheets[{}] ('{}'): sheet_view", index, sheet_name);
            let dict = mapping_as_dict(&val)?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "{} must be a dict, got {}",
                    context,
                    pytype_name(&val)
                ))
            })?;
            config.sheet_view = Some(extract_sheet_view(&dict, &context)?);
        }
        if let Some(val) = opts.get_item("protection")?.filter(|v| !v.is_none()) {
            let context = format!("sheets[{}] ('{}'): protection", index, sheet_name);
            config.protection = Some(extract_protection(&val, &context)?);
        }
        if let Some(val) = opts.get_item("table_options")?.filter(|v| !v.is_none()) {
            let context = format!("sheets[{}] ('{}'): table_options", index, sheet_name);
            let dict = mapping_as_dict(&val)?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "{} must be a dict, got {}",
                    context,
                    pytype_name(&val)
                ))
            })?;
            config.table_options = Some(extract_table_options(&dict, &context)?);
        }

        config
    } else {
        SheetConfig::default()
    };

    Ok((df, sheet_name, config))
}

/// Excel's maximum column index (zero-based; column XFD is the 16384th column).
const MAX_COLUMN_INDEX: i64 = 16_383;

/// Excel's maximum row index (zero-based; the grid holds 1,048,576 rows).
const MAX_ROW_INDEX: i64 = 1_048_575;

/// Extract `startrow`: an integer sheet row, never a `bool`, within Excel's grid.
///
/// `bool` is refused for the reason `row_heights` keys are: it subclasses `int`,
/// so `startrow=True` would otherwise place the frame one row down. Whether the
/// frame itself still fits below the offset is checked when it is written,
/// where the row count is known.
pub(crate) fn extract_startrow(value: &Bound<'_, PyAny>, context: &str) -> PyResult<u32> {
    // Safe: `extract_grid_index` bounds it by 0..=MAX_ROW_INDEX.
    extract_grid_index(value, context, MAX_ROW_INDEX).map(|row| row as u32)
}

/// Extract `compression_level`: an integer from 1 to 9, never a `bool`.
pub(crate) fn extract_compression_level(value: &Bound<'_, PyAny>) -> PyResult<u8> {
    let wrong_type = || {
        crate::errors::configuration_type(format!(
            "compression_level must be an integer from 1 to 9, got {}",
            pytype_name(value)
        ))
    };
    if value.is_instance_of::<pyo3::types::PyBool>() {
        return Err(wrong_type());
    }
    let Ok(level) = value.extract::<i64>() else {
        return Err(wrong_type());
    };
    match u8::try_from(level) {
        Ok(level) if (1..=9).contains(&level) => Ok(level),
        _ => Err(crate::errors::configuration(format!(
            "compression_level must be between 1 and 9, got {}",
            level
        ))),
    }
}

/// Extract `defined_names`: name -> Excel reference, both strings.
///
/// The parameter was a `HashMap<String, String>` in the PyO3 signature until it
/// began to take any mapping, so the binding converted it and a wrong inner
/// type raised PyO3's own `TypeError`. That is still a `TypeError` here, and
/// now one inside the hierarchy that names the entry.
pub(crate) fn extract_defined_names(
    dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<BTreeMap<String, String>> {
    // The writer sorts by local name and formula. Qualified names with the same
    // formula tie across sheets, so give it a stable order for that tie.
    let mut names = BTreeMap::new();
    for (key, value) in dict.iter() {
        let name: String = extract_typed!(key, "a string", "defined_names: name");
        let reference: String = extract_typed!(value, "a string", "defined_names['{}']", name);
        names.insert(name, reference);
    }
    Ok(names)
}

/// Extract a zero-based row or column index: an integer, never a `bool`,
/// between 0 and `max`.
fn extract_grid_index(value: &Bound<'_, PyAny>, context: &str, max: i64) -> PyResult<i64> {
    let wrong_type = || {
        crate::errors::configuration_type(format!(
            "{} must be a non-negative integer, got {}",
            context,
            pytype_name(value)
        ))
    };
    if value.is_instance_of::<pyo3::types::PyBool>() {
        return Err(wrong_type());
    }
    let Ok(index) = value.extract::<i64>() else {
        return Err(wrong_type());
    };
    if !(0..=max).contains(&index) {
        return Err(crate::errors::configuration(format!(
            "{} must be between 0 and {}, got {}",
            context, max, index
        )));
    }
    Ok(index)
}

/// Extract `freeze_panes`: a bool, or `(row, col)` as XlsxWriter's
/// `freeze_panes(row, col)` takes it -- the zero-based top-left cell of the
/// scrolling area, so `(4, 1)` keeps four rows and one column in view.
///
/// The limits are checked here because rust_xlsxwriter reports a position
/// outside the grid with a message that names neither the option nor the
/// value. A `bool` inside the tuple is refused for the reason `startrow`
/// refuses one: `(True, 0)` would otherwise freeze one row.
pub(crate) fn extract_freeze_panes(
    value: &Bound<'_, PyAny>,
    context: &str,
) -> PyResult<FreezePanes> {
    if value.is_instance_of::<pyo3::types::PyTuple>()
        || value.is_instance_of::<pyo3::types::PyList>()
    {
        let len = value.len()?;
        if len != 2 {
            return Err(crate::errors::configuration(format!(
                "{} must be a bool or a (row, col) pair, got {} elements",
                context, len
            )));
        }
        let row = extract_grid_index(
            &value.get_item(0)?,
            &format!("{} row", context),
            MAX_ROW_INDEX,
        )?;
        let col = extract_grid_index(
            &value.get_item(1)?,
            &format!("{} column", context),
            MAX_COLUMN_INDEX,
        )?;
        // Safe: both bounded just above.
        return Ok(FreezePanes::At(row as u32, col as u16));
    }
    // `extract::<bool>` rather than a `PyBool` check: it is what the option
    // accepted while it was bool-only, `numpy.bool_` included.
    match value.extract::<bool>() {
        Ok(true) => Ok(FreezePanes::Header),
        Ok(false) => Ok(FreezePanes::Off),
        Err(_) => Err(crate::errors::configuration_type(format!(
            "{} must be a bool or a (row, col) tuple, got {}",
            context,
            pytype_name(value)
        ))),
    }
}

/// Extract `tab_color` as `0xRRGGBB`: `'#RRGGBB'` or one of the named colours
/// every other colour option takes.
///
/// Parsed here, not left to the writer: `Worksheet::set_tab_color` ignores a
/// colour it cannot use, so a typo would give an uncoloured tab and no error.
pub(crate) fn extract_tab_color(value: &Bound<'_, PyAny>, context: &str) -> PyResult<u32> {
    let color: String = value.extract().map_err(|_| {
        crate::errors::configuration_type(format!(
            "{} must be a color string, got {}",
            context,
            pytype_name(value)
        ))
    })?;
    parse_color(&color).map_err(|e| crate::errors::configuration(format!("{}: {}", context, e)))
}

/// Extract a `column_widths` or `row_heights` value: a real number, never a
/// `bool`, and finite and non-negative.
///
/// Three defects in one place, all measured through the shipped 1.3.0 wheel:
///
/// * `bool` subclasses `int` in Python, so `{0: True}` extracted as `1.0` and
///   silently sized a column or row -- the same shape 1.2.0 closed for
///   `column_widths` *keys*.
/// * A negative value reached rust_xlsxwriter, which does `round() as u32`
///   internally: `column_widths={0: -5}` wrote
///   `<col min="1" max="1" width="0" hidden="1" customWidth="1"/>`, so an
///   off-by-sign in a caller's width calculation made the column *disappear*
///   rather than raising.
/// * NaN and infinity produced arbitrary output: widths of 0.7109375 and
///   0.5703125 characters, and `row_heights={0: inf}` a row height of
///   3,221,225,471.25 points against Excel's 409.5-point maximum.
///
/// `noun` is "width" or "height", so the two options read naturally; `label` is
/// the key as the caller wrote it, so the message points at one entry.
fn extract_dimension_value(
    value: &Bound<'_, PyAny>,
    option: &str,
    label: &str,
    noun: &str,
) -> PyResult<f64> {
    if value.is_instance_of::<pyo3::types::PyBool>() {
        return Err(crate::errors::configuration_type(format!(
            "{}['{}']: expected a number, got {}",
            option,
            label,
            pytype_name(value)
        )));
    }
    let number: f64 = value.extract().map_err(|_| {
        crate::errors::configuration_type(format!(
            "{}['{}']: expected a number, got {}",
            option,
            label,
            pytype_name(value)
        ))
    })?;
    if !number.is_finite() || number < 0.0 {
        return Err(crate::errors::configuration(format!(
            "{}['{}']: {} must be a finite, non-negative number, got {}",
            option, label, noun, number
        )));
    }
    Ok(number)
}

/// Validate a resolved column_widths integer key against Excel's column range
/// (0..=16383). `label` is the key's original representation — the int
/// restringified, or the source string key — used to build the
/// `column_widths['<label>']: ...` context-rich error so int and string keys
/// share identical messages modulo that label.
fn validate_column_widths_index(i: i64, label: &str) -> PyResult<()> {
    if i < 0 {
        return Err(crate::errors::configuration(format!(
            "column_widths['{}']: must be a non-negative column index",
            label
        )));
    }
    if i > MAX_COLUMN_INDEX {
        return Err(crate::errors::configuration(format!(
            "column_widths['{}']: exceeds Excel's maximum column index ({}, i.e. column XFD)",
            label, MAX_COLUMN_INDEX
        )));
    }
    Ok(())
}

/// Extract column_widths from Python dict, supporting both integer and string keys.
/// Integer keys are column indices and are validated against Excel's column range
/// (0..=16383, i.e. up to XFD); the literal string key `"_all"` is a special
/// global-width cap applied to every data column (see `apply_column_widths`).
/// A string key other than `"_all"` must itself parse as an integer column
/// index and passes through the same range validation — it is not merely
/// forwarded verbatim, since the backend only recognizes numeric-string keys
/// and `"_all"`.
///
/// A Python `bool` key is refused before the integer branch: `bool` subclasses
/// `int`, so `{True: 20}` used to extract as column index 1 and silently size
/// column B.
pub(crate) fn extract_column_widths(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<HashMap<String, f64>> {
    let mut widths: HashMap<String, f64> = HashMap::new();
    for (k, v) in py_dict.iter() {
        if k.is_instance_of::<pyo3::types::PyBool>() {
            return Err(crate::errors::configuration_type(format!(
                "column_widths['{}']: must be an integer column index or the string '_all', got {}",
                k.str()
                    .map(|s| s.to_string())
                    .unwrap_or_else(|_| "?".into()),
                pytype_name(&k)
            )));
        }
        let key_str = if let Ok(i) = k.extract::<i64>() {
            validate_column_widths_index(i, &i.to_string())?;
            i.to_string()
        } else if let Ok(s) = k.extract::<String>() {
            if s == "_all" {
                s
            } else {
                let i: i64 = s.parse().map_err(|_| {
                    crate::errors::configuration_type(format!(
                        "column_widths['{}']: must be an integer column index or the string \
                         '_all', got a non-numeric string",
                        s
                    ))
                })?;
                validate_column_widths_index(i, &s)?;
                i.to_string()
            }
        } else {
            let key_repr = k
                .str()
                .map(|s| s.to_string())
                .unwrap_or_else(|_| "?".to_string());
            return Err(crate::errors::configuration_type(format!(
                "column_widths['{}']: must be an integer column index or the string '_all', got {}",
                key_repr,
                pytype_name(&k)
            )));
        };
        let width = extract_dimension_value(&v, "column_widths", &key_str, "width")?;
        widths.insert(key_str, width);
    }
    Ok(widths)
}

/// Extract row_heights from a Python dict of row index (int) to height (points).
///
/// Mirrors `extract_column_widths`, and exists because until this extractor was
/// written `row_heights` was the one dict option typed straight into the PyO3
/// signature as `HashMap<u32, f64>`, so the binding's conversion decided
/// everything and none of the validation its neighbours got in 1.2.0 applied.
/// Measured through the shipped 1.3.0 wheel: `{True: 40}` sized row 2
/// (`ht="39.75"`), `{0: True}` set a height of one point, and `{-1: 20}` or
/// `{2**40: 20}` raised `builtins.OverflowError` -- an `ArithmeticError`, so
/// outside the exception hierarchy *and* outside the
/// `except (XlsxTurboError, TypeError)` that `docs/errors.md` recommends for
/// option mistakes.
///
/// Narrower than `extract_column_widths` in one deliberate way: there is no
/// `"_all"` equivalent and no numeric-string key form, because the stub
/// declares `dict[int, int | float]` and the backend takes a `u32`. A string
/// key is a `ConfigurationTypeError` naming the option.
pub(crate) fn extract_row_heights(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<HashMap<u32, f64>> {
    let mut heights: HashMap<u32, f64> = HashMap::new();
    for (k, v) in py_dict.iter() {
        let key_repr = k
            .str()
            .map(|s| s.to_string())
            .unwrap_or_else(|_| "?".to_string());
        if k.is_instance_of::<pyo3::types::PyBool>() {
            return Err(crate::errors::configuration_type(format!(
                "row_heights['{}']: must be an integer row index, got {}",
                key_repr,
                pytype_name(&k)
            )));
        }
        let Ok(index) = k.extract::<i64>() else {
            return Err(crate::errors::configuration_type(format!(
                "row_heights['{}']: must be an integer row index, got {}",
                key_repr,
                pytype_name(&k)
            )));
        };
        if index < 0 {
            return Err(crate::errors::configuration(format!(
                "row_heights['{}']: must be a non-negative row index",
                index
            )));
        }
        if index > MAX_ROW_INDEX {
            return Err(crate::errors::configuration(format!(
                "row_heights['{}']: exceeds Excel's maximum row index ({})",
                index, MAX_ROW_INDEX
            )));
        }
        let height = extract_dimension_value(&v, "row_heights", &index.to_string(), "height")?;
        // Safe: `index` is bounded above by MAX_ROW_INDEX and below by zero.
        heights.insert(index as u32, height);
    }
    Ok(heights)
}

/// Extract header_format from Python dict
pub(crate) fn extract_header_format(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<HashMap<String, Py<PyAny>>> {
    pydict_to_hashmap(py_dict, "header_format")
}

/// Extract column_formats from Python dict (pattern -> format dict)
/// Uses IndexMap to preserve insertion order from Python dict
pub(crate) fn extract_column_formats(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, HashMap<String, Py<PyAny>>>> {
    extract_pattern_formats(py_dict, "column_formats")
}

/// Extract header_formats from Python dict (pattern -> header format dict)
pub(crate) fn extract_header_formats(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, HashMap<String, Py<PyAny>>>> {
    extract_pattern_formats(py_dict, "header_formats")
}

/// Extract a dict of column name or pattern -> format dict, naming `option` in
/// every error. The order is kept: the first matching pattern wins.
fn extract_pattern_formats(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
    option: &str,
) -> PyResult<IndexMap<String, HashMap<String, Py<PyAny>>>> {
    let mut col_fmts: IndexMap<String, HashMap<String, Py<PyAny>>> = IndexMap::new();
    for (pattern, fmt_dict) in py_dict.iter() {
        let pattern_str: String =
            extract_typed!(pattern, "a string column name or pattern", "{} key", option);
        let inner_dict = fmt_dict.cast::<pyo3::types::PyDict>().map_err(|_| {
            crate::errors::configuration_type(format!(
                "{}['{}']: expected dict, got {}",
                option,
                pattern_str,
                pytype_name(&fmt_dict)
            ))
        })?;
        let inner = pydict_to_hashmap(inner_dict, &format!("{}['{}']", option, pattern_str))?;
        col_fmts.insert(pattern_str, inner);
    }
    Ok(col_fmts)
}

/// Extract conditional_formats from Python dict (column/pattern -> config dict or list of dicts)
/// Uses IndexMap to preserve insertion order for pattern matching (first match wins)
pub(crate) fn extract_conditional_formats(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<ConditionalFormatConfigs> {
    let mut cond_fmts: ConditionalFormatConfigs = IndexMap::new();
    for (col_name, fmt_value) in py_dict.iter() {
        let col_str: String = extract_typed!(
            col_name,
            "a string column name or pattern",
            "conditional_formats key"
        );
        // Accept either a single dict or a list (any sequence) of dicts
        if let Some(list) = sequence_as_list(&fmt_value)? {
            let mut configs = Vec::new();
            for (i, item) in list.iter().enumerate() {
                let d = item.cast::<pyo3::types::PyDict>().map_err(|_| {
                    crate::errors::configuration_type(format!(
                        "conditional_formats['{}']: list item {} must be a dict",
                        col_str, i
                    ))
                })?;
                configs.push(pydict_to_hashmap(
                    d,
                    &format!("conditional_formats['{}'] list item {}", col_str, i),
                )?);
            }
            cond_fmts.insert(col_str, configs);
        } else if let Ok(inner_dict) = fmt_value.cast::<pyo3::types::PyDict>() {
            let inner =
                pydict_to_hashmap(inner_dict, &format!("conditional_formats['{}']", col_str))?;
            cond_fmts.insert(col_str, vec![inner]);
        } else {
            return Err(crate::errors::configuration_type(format!(
                "conditional_formats['{}']: value must be a dict or list of dicts",
                col_str
            )));
        }
    }
    Ok(cond_fmts)
}

/// Extract formula_columns from Python dict (column name -> formula template)
/// Uses IndexMap to preserve column order
pub(crate) fn extract_formula_columns(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, String>> {
    let mut formulas: IndexMap<String, String> = IndexMap::new();
    for (col_name, formula) in py_dict.iter() {
        let col_str: String =
            extract_typed!(col_name, "a string column name", "formula_columns key");
        let formula_str: String = extract_typed!(
            formula,
            "a string formula template",
            "formula_columns['{}']",
            col_str
        );
        formulas.insert(col_str, formula_str);
    }
    Ok(formulas)
}

/// An array formula has a literal output address, independent of startrow.
pub(crate) fn extract_array_formulas(
    dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, crate::types::ArrayFormula>> {
    let mut arrays = IndexMap::with_capacity(dict.len());
    for (key, value) in dict.iter() {
        let address = option_text(&key, "array_formulas", "range")?;
        let context = format!("array_formulas['{address}']");
        let area = crate::parse::parse_anchored_range(&address)
            .map_err(|e| crate::errors::configuration(format!("{context}: {e}")))?;
        let (formula, dynamic) = if let Some(options) = mapping_as_dict(&value)? {
            reject_unknown_dict_keys(&options, &context, &["formula", "dynamic"])?;
            let text = options.get_item("formula")?.ok_or_else(|| {
                crate::errors::configuration_type(format!("{context}: missing 'formula' key"))
            })?;
            (
                option_text(&text, &context, "'formula'")?,
                page_setup_bool(&options, &context, "dynamic")?.unwrap_or(false),
            )
        } else {
            (option_text(&value, &context, "formula")?, false)
        };
        if !formula
            .strip_prefix('=')
            .is_some_and(|body| !body.trim().is_empty())
        {
            return Err(crate::errors::configuration(format!(
                "{context}: expected '=' followed by a formula, without enclosing braces"
            )));
        }
        if formula.encode_utf16().count() > MAX_FORMULA_LEN
            || forbidden_property_char(&formula, true).is_some()
        {
            return Err(crate::errors::configuration(format!(
                "{context}: formula must fit in {MAX_FORMULA_LEN} UTF-16 units and contain no invalid XML characters"
            )));
        }
        arrays.insert(
            address,
            crate::types::ArrayFormula {
                area,
                formula,
                dynamic,
            },
        );
    }
    Ok(arrays)
}

/// Excel can store only one ignored error rule per cell. The writer catches
/// exact duplicates but lets partial overlaps through.
pub(crate) fn extract_ignore_errors(
    dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, crate::types::IgnoredError>> {
    use crate::types::IgnoredError;
    use rust_xlsxwriter::IgnoreError::*;
    const RULES: &[(&str, rust_xlsxwriter::IgnoreError)] = &[
        ("number_stored_as_text", NumberStoredAsText),
        ("formula_error", FormulaError),
        ("formula_differs", FormulaDiffers),
        ("formula_refers_to_empty_cells", FormulaRefersToEmptyCells),
        ("formula_omits_cells", FormulaOmitsCells),
        ("data_validation_error", DataValidationError),
        ("two_digit_text_year", TwoDigitTextYear),
        ("unlocked_cells_with_formula", UnlockedCellsWithFormula),
        ("inconsistent_column_formula", InconsistentColumnFormula),
    ];
    let mut rules = IndexMap::with_capacity(dict.len());
    for (key, value) in dict.iter() {
        let address = option_text(&key, "ignore_errors", "range")?;
        let name = option_text(&value, "ignore_errors", &format!("'{address}'"))?;
        let area = crate::parse::parse_anchored_range(&address).map_err(|e| {
            crate::errors::configuration(format!("ignore_errors['{address}']: {e}"))
        })?;
        let kind = RULES
            .iter()
            .find_map(|&(label, kind)| (label == name).then_some(kind))
            .ok_or_else(|| {
                let allowed = RULES.iter().map(|r| r.0).collect::<Vec<_>>().join(", ");
                crate::errors::configuration(format!(
                    "ignore_errors['{address}']: unknown rule '{name}'. Valid: {allowed}"
                ))
            })?;
        rules.insert(address, IgnoredError { area, kind });
    }
    crate::parse::check_disjoint_ranges(
        "ignore_errors",
        rules.iter().map(|(key, rule)| (key.as_str(), rule.area)),
    )
    .map_err(crate::errors::configuration)?;
    Ok(rules)
}

/// Which grid axis an outline option groups: rows of `row_groups` or columns
/// of `column_groups`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum OutlineAxis {
    Rows,
    Columns,
}

impl OutlineAxis {
    fn option(self) -> &'static str {
        match self {
            OutlineAxis::Rows => "row_groups",
            OutlineAxis::Columns => "column_groups",
        }
    }

    /// The dict key that holds the range.
    fn key(self) -> &'static str {
        match self {
            OutlineAxis::Rows => "rows",
            OutlineAxis::Columns => "columns",
        }
    }

    fn unit(self) -> &'static str {
        match self {
            OutlineAxis::Rows => "row",
            OutlineAxis::Columns => "column",
        }
    }

    fn example(self) -> &'static str {
        match self {
            OutlineAxis::Rows => "'5:20' or '5'",
            OutlineAxis::Columns => "'C:E' or 'C'",
        }
    }

    /// The zero-based index of one end of a range: a row number from 1 to
    /// 1048576, or column letters from A to XFD. Digits or letters only, so
    /// "A5" is neither a row nor a column.
    fn index(self, token: &str) -> Option<u32> {
        let token = token.trim();
        match self {
            OutlineAxis::Rows => {
                if token.is_empty() || !token.bytes().all(|b| b.is_ascii_digit()) {
                    return None;
                }
                let row = parse_cell_ref(&format!("A{}", token)).ok()?.0;
                (row < MAX_ROW_1BASED).then_some(row)
            }
            OutlineAxis::Columns => column_letter_index(token)?.ok().map(u32::from),
        }
    }

    fn range(self, text: &str, context: &str) -> PyResult<(u32, u32)> {
        let (first_text, last_text) = text.split_once(':').unwrap_or((text, text));
        let (Some(first), Some(last)) = (self.index(first_text), self.index(last_text)) else {
            return Err(crate::errors::configuration(format!(
                "{}: '{}' is not a {} range such as {}",
                context,
                text,
                self.unit(),
                self.example()
            )));
        };
        if first > last {
            return Err(crate::errors::configuration(format!(
                "{}: '{}' ends before it starts",
                context, text
            )));
        }
        Ok((first, last))
    }

    /// A zero-based index as Excel writes it: `5` or `C`.
    fn name(self, index: u32) -> String {
        match self {
            OutlineAxis::Rows => (index + 1).to_string(),
            OutlineAxis::Columns => {
                let mut n = index + 1;
                let mut letters = Vec::new();
                while n > 0 {
                    let rem = (n - 1) % 26;
                    letters.push(b'A' + rem as u8);
                    n = (n - 1) / 26;
                }
                letters.reverse();
                String::from_utf8(letters).unwrap_or_default()
            }
        }
    }

    fn range_name(self, group: &OutlineGroup) -> String {
        format!("{}:{}", self.name(group.first), self.name(group.last))
    }

    /// The last index of Excel's grid on this axis.
    fn last_index(self) -> u32 {
        match self {
            OutlineAxis::Rows => MAX_ROW_1BASED - 1,
            OutlineAxis::Columns => MAX_COLUMN_1BASED - 1,
        }
    }
}

/// A bare column has no row digits. Reuse the A1 parser for the XFD bound.
fn column_letter_index(token: &str) -> Option<Result<u16, String>> {
    if token.is_empty() || !token.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    Some(parse_cell_ref(&format!("{token}1")).map(|(_, col)| col))
}

/// A mixed reference like A:B2 must go through the ordinary cell range parser.
fn page_setup_columns(text: &str) -> Option<Result<(u16, u16), String>> {
    let (left, right) = text.split_once(':')?;
    let first = column_letter_index(left.trim())?;
    let last = column_letter_index(right.trim())?;
    Some(match (first, last) {
        (Ok(a), Ok(b)) if a <= b => Ok((a, b)),
        (Ok(_), Ok(_)) => Err(format!("first column '{left}' must not follow '{right}'")),
        (Err(e), _) | (_, Err(e)) => Err(e),
    })
}

/// Excel's deepest outline: eight levels, the sheet's own included, so seven
/// nested groups.
pub(crate) const MAX_OUTLINE_DEPTH: usize = 7;

/// Extract `row_groups`.
pub(crate) fn extract_row_groups(
    py_list: &Bound<'_, pyo3::types::PyList>,
) -> PyResult<Vec<OutlineGroup>> {
    extract_outline_groups(py_list, OutlineAxis::Rows)
}

/// Extract `column_groups`.
pub(crate) fn extract_column_groups(
    py_list: &Bound<'_, pyo3::types::PyList>,
) -> PyResult<Vec<OutlineGroup>> {
    extract_outline_groups(py_list, OutlineAxis::Columns)
}

/// Extract a list of outline groups. Each item is a range in Excel's notation
/// (`'5:20'`, `'C:E'`, or one row or column), which opens expanded, or a dict
/// `{'rows': '5:20', 'collapsed': True}` (`'columns'` for `column_groups`).
fn extract_outline_groups(
    py_list: &Bound<'_, pyo3::types::PyList>,
    axis: OutlineAxis,
) -> PyResult<Vec<OutlineGroup>> {
    let option = axis.option();
    let mut groups = Vec::with_capacity(py_list.len());
    for (index, item) in py_list.iter().enumerate() {
        let context = format!("{}[{}]", option, index);
        let (range_item, collapsed) = if let Ok(dict) = item.cast::<pyo3::types::PyDict>() {
            reject_unknown_dict_keys(dict, &context, &[axis.key(), "collapsed"])?;
            let range_item = dict.get_item(axis.key())?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "{}: missing '{}' key",
                    context,
                    axis.key()
                ))
            })?;
            let collapsed = match dict.get_item("collapsed")? {
                Some(v) if !v.is_none() => {
                    if !v.is_instance_of::<pyo3::types::PyBool>() {
                        return Err(crate::errors::configuration_type(format!(
                            "{}: 'collapsed' must be a bool, got {}",
                            context,
                            pytype_name(&v)
                        )));
                    }
                    v.extract::<bool>()?
                }
                _ => false,
            };
            (range_item, collapsed)
        } else {
            (item, false)
        };
        let text: String = range_item.extract().map_err(|_| {
            crate::errors::configuration_type(format!(
                "{}: expected a {} range such as {}, or a dict with '{}', got {}",
                context,
                axis.unit(),
                axis.example(),
                axis.key(),
                pytype_name(&range_item)
            ))
        })?;
        let (first, last) = axis.range(&text, &context)?;
        groups.push(OutlineGroup {
            first,
            last,
            collapsed,
        });
    }
    check_outline_groups(&groups, axis).map_err(crate::errors::configuration)?;
    Ok(groups)
}

/// Check that a list of outline groups is one Excel can show as given.
///
/// Excel stores an outline as one level per row or column, so the groups a
/// user sees are the runs of equal or deeper level. Two groups that partly
/// overlap, two identical groups, and two groups of the same depth with no row
/// or column between them would each be shown as some other group. A group
/// may be at most `MAX_OUTLINE_DEPTH` deep. A collapsed column group may not end on
/// the last column: the writer stores its columns as one `<col>` element, and
/// Excel's outline buttons then leave column XFD hidden (measured in Excel
/// 16.0.20625, also with a file Excel wrote). Rows do not have this fault.
pub(crate) fn check_outline_groups(
    groups: &[OutlineGroup],
    axis: OutlineAxis,
) -> Result<(), String> {
    let option = axis.option();
    let name = |i: usize| format!("{}[{}] ('{}')", option, i, axis.range_name(&groups[i]));
    let contains = |outer: &OutlineGroup, inner: &OutlineGroup| {
        outer.first <= inner.first && inner.last <= outer.last
    };
    for (i, a) in groups.iter().enumerate() {
        for (j, b) in groups.iter().enumerate().skip(i + 1) {
            if a.first == b.first && a.last == b.last {
                return Err(format!("{} repeats {}", name(j), name(i)));
            }
            let overlap = a.first <= b.last && b.first <= a.last;
            if overlap && !contains(a, b) && !contains(b, a) {
                return Err(format!(
                    "{} and {} overlap without one containing the other; Excel shows nested \
                     groups only",
                    name(i),
                    name(j)
                ));
            }
        }
    }
    let depth = |g: &OutlineGroup| groups.iter().filter(|o| contains(o, g)).count();
    for (i, a) in groups.iter().enumerate() {
        let level = depth(a);
        if level > MAX_OUTLINE_DEPTH {
            return Err(format!(
                "{} is nested {} deep; Excel allows {} levels of groups",
                name(i),
                level,
                MAX_OUTLINE_DEPTH
            ));
        }
        for (j, b) in groups.iter().enumerate() {
            if a.last.checked_add(1) == Some(b.first) && depth(b) == level {
                return Err(format!(
                    "{} and {} touch at the same level, so Excel would show them as one \
                     group; leave a {} between them",
                    name(i),
                    name(j),
                    axis.unit()
                ));
            }
        }
        if axis == OutlineAxis::Columns && a.collapsed && a.last == axis.last_index() {
            return Err(format!(
                "{} cannot open collapsed: it ends on Excel's last column, which Excel's outline \
                 buttons do not show again",
                name(i)
            ));
        }
    }
    Ok(())
}

/// Extract merged_ranges from Python list of tuples
/// Each tuple: (range_str, text) or (range_str, text, format_dict)
pub(crate) fn extract_merged_ranges(
    py_list: &Bound<'_, pyo3::types::PyList>,
) -> PyResult<Vec<MergedRange>> {
    let mut ranges = Vec::new();

    for (index, item) in py_list.iter().enumerate() {
        require_tuple_item(
            &item,
            &format!("merged_ranges[{}]", index),
            "a (range, text[, format]) tuple",
        )?;
        let tuple_len = item.len()?;
        if !(2..=3).contains(&tuple_len) {
            return Err(crate::errors::configuration(format!(
                "merged_ranges tuple must have exactly 2 or 3 elements, got {}",
                tuple_len
            )));
        }

        let range_str: String = extract_typed!(
            item.get_item(0)?,
            "a string range",
            "merged_ranges tuple element 0"
        );
        let text: String = extract_typed!(
            item.get_item(1)?,
            "a string",
            "merged_ranges['{}'] element 1 (text)",
            range_str
        );

        let format_dict = if tuple_len >= 3 {
            let fmt_item = item.get_item(2)?;
            if !fmt_item.is_none() {
                let dict = fmt_item.cast::<pyo3::types::PyDict>().map_err(|_| {
                    crate::errors::configuration_type(format!(
                        "merged_ranges['{}']: format must be a dict, got {}",
                        range_str,
                        pytype_name(&fmt_item)
                    ))
                })?;
                Some(pydict_to_hashmap(
                    dict,
                    &format!("merged_ranges['{}'] format", range_str),
                )?)
            } else {
                None
            }
        } else {
            None
        };

        ranges.push((range_str, text, format_dict));
    }

    Ok(ranges)
}

/// Extract hyperlinks from Python list of tuples or dicts
/// Each tuple: (cell_ref, url) or (cell_ref, url, display_text)
/// Each dict: {'cell': ..., 'url': ..., 'text': ..., 'tip': ..., 'format': {...}}
pub(crate) fn extract_hyperlinks(
    py_list: &Bound<'_, pyo3::types::PyList>,
) -> PyResult<Vec<Hyperlink>> {
    let mut links = Vec::new();

    for (index, item) in py_list.iter().enumerate() {
        // The dict form carries keys a tuple cannot grow (`tip`, `format`).
        // `cell`, `url` and `text` are typed here like the tuple's elements;
        // the rest stays a blob that `apply_hyperlinks` validates.
        if let Ok(inner_dict) = item.cast::<pyo3::types::PyDict>() {
            let context = format!("hyperlinks[{}]", index);
            // A dict without `cell` or `url` is not a hyperlink entry at all,
            // so it stays the `TypeError` every dict raised before the dict
            // form existed. An unknown key in a complete dict is a
            // `ValueError`, as in every other option dict.
            let cell_item = inner_dict.get_item("cell")?.ok_or_else(|| {
                crate::errors::configuration_type(format!("{}: missing 'cell' key", context))
            })?;
            let url_item = inner_dict.get_item("url")?.ok_or_else(|| {
                crate::errors::configuration_type(format!("{}: missing 'url' key", context))
            })?;
            reject_unknown_dict_keys(
                inner_dict,
                &context,
                &["cell", "url", "text", "tip", "format"],
            )?;
            let cell_ref: String =
                extract_typed!(cell_item, "a string cell reference", "{}['cell']", context);
            let url: String = extract_typed!(
                url_item,
                "a string URL",
                "hyperlinks['{}']['url']",
                cell_ref
            );
            let display_text = match inner_dict.get_item("text")? {
                Some(text_item) if !text_item.is_none() => Some(extract_typed!(
                    text_item,
                    "a string",
                    "hyperlinks['{}']['text']",
                    cell_ref
                )),
                _ => None,
            };
            let mut options = pydict_to_hashmap(inner_dict, &context)?;
            for key in ["cell", "url", "text"] {
                options.remove(key);
            }
            links.push((cell_ref, url, display_text, Some(options)));
            continue;
        }
        require_tuple_item(
            &item,
            &format!("hyperlinks[{}]", index),
            "a (cell_ref, url[, display_text]) tuple or a dict with 'cell' and 'url' keys",
        )?;
        let tuple_len = item.len()?;
        if !(2..=3).contains(&tuple_len) {
            return Err(crate::errors::configuration(format!(
                "hyperlinks tuple must have exactly 2 or 3 elements, got {}",
                tuple_len
            )));
        }

        let cell_ref: String = extract_typed!(
            item.get_item(0)?,
            "a string cell reference",
            "hyperlinks tuple element 0"
        );
        let url: String = extract_typed!(
            item.get_item(1)?,
            "a string URL",
            "hyperlinks['{}'] element 1 (url)",
            cell_ref
        );

        let display_text = if tuple_len >= 3 {
            let text_item = item.get_item(2)?;
            if !text_item.is_none() {
                Some(extract_typed!(
                    text_item,
                    "a string",
                    "hyperlinks['{}'] element 2 (display text)",
                    cell_ref
                ))
            } else {
                None
            }
        } else {
            None
        };

        links.push((cell_ref, url, display_text, None));
    }

    Ok(links)
}

/// Extract comments from Python dict
/// Supports: {'A1': 'text'} or {'A1': {'text': 'note', 'author': 'John'}}
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_comments(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, Comment>> {
    // `text` and `author` are typed here; `apply_comments` validates the
    // others and refuses any it does not know, so a key added here alone fails.
    const COMMENT_KEYS: &[&str] = &[
        "text",
        "author",
        "visible",
        "width",
        "height",
        "font_name",
        "font_size",
        "bg_color",
        "show_author_prefix",
        "alt_text",
    ];
    let mut comments: IndexMap<String, Comment> = IndexMap::new();

    for (cell_ref, value) in py_dict.iter() {
        let cell_str: String = extract_typed!(cell_ref, "a string cell reference", "comments key");

        // Check if value is a dict or simple string
        if let Ok(inner_dict) = value.cast::<pyo3::types::PyDict>() {
            reject_unknown_dict_keys(
                inner_dict,
                &format!("comments['{}']", cell_str),
                COMMENT_KEYS,
            )?;
            // Dict format: {'text': '...', 'author': '...'}
            let text_item = inner_dict.get_item("text")?.ok_or_else(|| {
                crate::errors::configuration(format!(
                    "Comment at '{}' missing 'text' key",
                    cell_str
                ))
            })?;
            let text: String =
                extract_typed!(text_item, "a string", "comments['{}']['text']", cell_str);
            let author: Option<String> = if let Ok(Some(a)) = inner_dict.get_item("author") {
                if !a.is_none() {
                    Some(extract_typed!(
                        a,
                        "a string",
                        "comments['{}']['author']",
                        cell_str
                    ))
                } else {
                    None
                }
            } else {
                None
            };
            // The keys beyond text and author stay a blob for `apply_comments`,
            // which validates them; `None` when there are none keeps the plain
            // path identical to what it was before they existed.
            let mut options = pydict_to_hashmap(inner_dict, &format!("comments['{}']", cell_str))?;
            options.remove("text");
            options.remove("author");
            let options = (!options.is_empty()).then_some(options);
            comments.insert(cell_str, (text, author, options));
        } else {
            // Simple string format
            let text: String = extract_typed!(
                value,
                "a string or a dict with a 'text' key",
                "comments['{}']",
                cell_str
            );
            comments.insert(cell_str, (text, None, None));
        }
    }

    Ok(comments)
}

/// Extract validations from Python dict (column name/pattern -> validation config)
pub(crate) fn extract_validations(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, ValidationConfig>> {
    let mut validations: IndexMap<String, ValidationConfig> = IndexMap::new();
    for (col_name, config) in py_dict.iter() {
        let col_str: String = extract_typed!(
            col_name,
            "a string column name or pattern",
            "validations key"
        );
        if let Ok(inner_dict) = config.cast::<pyo3::types::PyDict>() {
            let inner = pydict_to_hashmap(inner_dict, &format!("validations['{}']", col_str))?;
            validations.insert(col_str, inner);
        } else {
            return Err(crate::errors::configuration_type(format!(
                "validations['{}']: expected dict, got {}",
                col_str,
                pytype_name(&config)
            )));
        }
    }
    Ok(validations)
}

/// Extract rich_text from Python dict (cell_ref -> list of segments)
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_rich_text(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, Vec<RichTextSegment>>> {
    let mut rich_text: IndexMap<String, Vec<RichTextSegment>> = IndexMap::new();

    for (cell_ref, segments_list) in py_dict.iter() {
        let cell_str: String = extract_typed!(cell_ref, "a string cell reference", "rich_text key");
        let mut segments: Vec<RichTextSegment> = Vec::new();

        if let Some(list) = sequence_as_list(&segments_list)? {
            for (idx, item) in list.iter().enumerate() {
                // Check if item is a tuple (text, format_dict) or just a string
                if let Ok(tuple) = item.cast::<pyo3::types::PyTuple>() {
                    if tuple.len() != 2 {
                        return Err(crate::errors::configuration(format!(
                            "rich_text['{}']: segment {} tuple must have exactly 2 elements, got {}",
                            cell_str,
                            idx,
                            tuple.len()
                        )));
                    }
                    let text: String = extract_typed!(
                        tuple.get_item(0)?,
                        "a string",
                        "rich_text['{}']: segment {} text",
                        cell_str,
                        idx
                    );
                    let fmt_item = tuple.get_item(1)?;
                    let format_dict = if fmt_item.is_none() {
                        None
                    } else {
                        let dict = fmt_item.cast::<pyo3::types::PyDict>().map_err(|_| {
                            crate::errors::configuration_type(format!(
                                "rich_text['{}']: segment {} format must be a dict, got {}",
                                cell_str,
                                idx,
                                pytype_name(&fmt_item)
                            ))
                        })?;
                        Some(pydict_to_hashmap(
                            dict,
                            &format!("rich_text['{}'] segment {} format", cell_str, idx),
                        )?)
                    };
                    segments.push((text, format_dict));
                } else if let Ok(text) = item.extract::<String>() {
                    // Plain string segment
                    segments.push((text, None));
                } else {
                    return Err(crate::errors::configuration_type(format!(
                        "rich_text['{}']: segment {} must be a string or tuple (text, format_dict), got {}",
                        cell_str,
                        idx,
                        pytype_name(&item)
                    )));
                }
            }
        } else {
            return Err(crate::errors::configuration_type(format!(
                "rich_text['{}']: expected list of segments, got {}",
                cell_str,
                pytype_name(&segments_list)
            )));
        }

        // An empty list used to be dropped here, so `{'A1': []}` produced a
        // workbook with nothing at A1 and no indication why. Refuse it, as
        // `charts[...]['series']` does for the same shape.
        if segments.is_empty() {
            return Err(crate::errors::configuration(format!(
                "rich_text['{}']: must not be empty, expected at least one segment",
                cell_str
            )));
        }
        rich_text.insert(cell_str, segments);
    }

    Ok(rich_text)
}

/// Extract images from Python dict (cell_ref -> path or config dict)
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_images(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, ImageConfig>> {
    let mut images: IndexMap<String, ImageConfig> = IndexMap::new();

    for (cell_ref, value) in py_dict.iter() {
        let cell_str: String = extract_typed!(cell_ref, "a string cell reference", "images key");

        // Check if value is a dict or simple string (path)
        if let Ok(inner_dict) = value.cast::<pyo3::types::PyDict>() {
            // Dict format: {'path': '...', 'scale_width': 0.5, ...}, or
            // {'data': b'...', ...} with the image bytes in place of a path.
            // `data` stays in the options blob for `apply_images`.
            let path_item = inner_dict.get_item("path")?;
            let has_data = inner_dict.get_item("data")?.is_some();
            let path: Option<String> = match path_item {
                Some(_) if has_data => {
                    return Err(crate::errors::configuration(format!(
                        "images['{}']: give either 'path' or 'data', not both",
                        cell_str
                    )));
                }
                Some(path_item) => Some(extract_typed!(
                    path_item,
                    "a string path",
                    "images['{}']['path']",
                    cell_str
                )),
                None if has_data => None,
                None => {
                    return Err(crate::errors::configuration(format!(
                        "Image at '{}' missing 'path' key (or 'data' with the image bytes)",
                        cell_str
                    )));
                }
            };
            let mut options = pydict_to_hashmap(inner_dict, &format!("images['{}']", cell_str))?;
            options.remove("path");
            images.insert(
                cell_str,
                ImageConfig {
                    path,
                    options: Some(options),
                },
            );
        } else {
            // Simple string format (just path)
            let path: String = extract_typed!(
                value,
                "a string path or a dict with a 'path' key",
                "images['{}']",
                cell_str
            );
            images.insert(
                cell_str,
                ImageConfig {
                    path: Some(path),
                    options: None,
                },
            );
        }
    }

    Ok(images)
}

/// Extract checkboxes from Python dict (cell_ref -> bool or config dict)
/// Simple form: {'A1': True}
/// Dict form: {'A1': {'checked': True, 'format': {...}}}
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_checkboxes(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, CheckboxConfig>> {
    let mut checkboxes: IndexMap<String, CheckboxConfig> = IndexMap::new();

    for (cell_ref, value) in py_dict.iter() {
        let cell_str: String =
            extract_typed!(cell_ref, "a string cell reference", "checkboxes key");

        // Dict form must be tried before bool, since a dict would extract as False for bool otherwise.
        if let Ok(inner_dict) = value.cast::<pyo3::types::PyDict>() {
            reject_unknown_dict_keys(
                inner_dict,
                &format!("checkboxes['{}']", cell_str),
                &["checked", "format"],
            )?;
            let checked_item = inner_dict.get_item("checked")?.ok_or_else(|| {
                crate::errors::configuration(format!(
                    "checkboxes['{}'] dict missing 'checked' key",
                    cell_str
                ))
            })?;
            let checked: bool = extract_typed!(
                checked_item,
                "a bool",
                "checkboxes['{}']['checked']",
                cell_str
            );
            let format_dict = if let Ok(Some(fmt)) = inner_dict.get_item("format") {
                if fmt.is_none() {
                    None
                } else if let Ok(d) = fmt.cast::<pyo3::types::PyDict>() {
                    Some(pydict_to_hashmap(
                        d,
                        &format!("checkboxes['{}']['format']", cell_str),
                    )?)
                } else {
                    return Err(crate::errors::configuration_type(format!(
                        "checkboxes['{}']: 'format' must be a dict",
                        cell_str
                    )));
                }
            } else {
                None
            };
            checkboxes.insert(
                cell_str,
                CheckboxConfig {
                    checked,
                    format: format_dict,
                },
            );
        } else {
            let checked: bool = value.extract().map_err(|_| {
                crate::errors::configuration_type(format!(
                    "checkboxes['{}']: expected bool or dict, got {}",
                    cell_str,
                    pytype_name(&value)
                ))
            })?;
            checkboxes.insert(
                cell_str,
                CheckboxConfig {
                    checked,
                    format: None,
                },
            );
        }
    }

    Ok(checkboxes)
}

/// Extract textboxes from Python dict (cell_ref -> text or config dict)
/// Simple form: {'A1': 'Some text'}
/// Dict form: {'A1': {'text': 'Some text', 'width': 200, 'height': 100, 'font': {...}, ...}}
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_textboxes(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, TextboxConfig>> {
    let mut textboxes: IndexMap<String, TextboxConfig> = IndexMap::new();

    for (cell_ref, value) in py_dict.iter() {
        let cell_str: String = extract_typed!(cell_ref, "a string cell reference", "textboxes key");

        if let Ok(inner_dict) = value.cast::<pyo3::types::PyDict>() {
            let text_item = inner_dict.get_item("text")?.ok_or_else(|| {
                crate::errors::configuration(format!(
                    "textboxes['{}'] dict missing 'text' key",
                    cell_str
                ))
            })?;
            let text: String =
                extract_typed!(text_item, "a string", "textboxes['{}']['text']", cell_str);
            let mut options = pydict_to_hashmap(inner_dict, &format!("textboxes['{}']", cell_str))?;
            options.remove("text");
            textboxes.insert(
                cell_str,
                TextboxConfig {
                    text,
                    options: Some(options),
                },
            );
        } else if let Ok(text) = value.extract::<String>() {
            textboxes.insert(
                cell_str,
                TextboxConfig {
                    text,
                    options: None,
                },
            );
        } else {
            return Err(crate::errors::configuration_type(format!(
                "textboxes['{}']: expected str or dict, got {}",
                cell_str,
                pytype_name(&value)
            )));
        }
    }

    Ok(textboxes)
}

/// Extract charts from Python dict (cell_ref -> chart options dict)
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_charts(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, ChartConfig>> {
    let mut charts: IndexMap<String, ChartConfig> = IndexMap::new();

    for (cell_ref, value) in py_dict.iter() {
        let cell_str: String = extract_typed!(cell_ref, "a string cell reference", "charts key");
        let inner_dict = value.cast::<pyo3::types::PyDict>().map_err(|_| {
            crate::errors::configuration_type(format!(
                "charts['{}']: expected dict, got {}",
                cell_str,
                pytype_name(&value)
            ))
        })?;
        let inner = pydict_to_hashmap(inner_dict, &format!("charts['{}']", cell_str))?;
        charts.insert(cell_str, inner);
    }

    Ok(charts)
}

/// Extract sparklines from Python dict (location ref -> sparkline options dict)
/// Uses IndexMap to preserve insertion order so output is reproducible.
pub(crate) fn extract_sparklines(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, SparklineConfig>> {
    let mut sparklines: IndexMap<String, SparklineConfig> = IndexMap::new();

    for (loc_ref, value) in py_dict.iter() {
        let loc_str: String =
            extract_typed!(loc_ref, "a string location reference", "sparklines key");
        let inner_dict = value.cast::<pyo3::types::PyDict>().map_err(|_| {
            crate::errors::configuration_type(format!(
                "sparklines['{}']: expected dict, got {}",
                loc_str,
                pytype_name(&value)
            ))
        })?;
        let inner = pydict_to_hashmap(inner_dict, &format!("sparklines['{}']", loc_str))?;
        sparklines.insert(loc_str, inner);
    }

    Ok(sparklines)
}

/// Extract pivot tables from Python dict (location -> pivot table options dict).
/// Uses IndexMap so the pivot tables are written in key order.
pub(crate) fn extract_pivot_tables(
    py_dict: &Bound<'_, pyo3::types::PyDict>,
) -> PyResult<IndexMap<String, PivotTableConfig>> {
    let mut pivot_tables: IndexMap<String, PivotTableConfig> = IndexMap::new();

    for (location, value) in py_dict.iter() {
        let location: String = extract_typed!(location, "a string location", "pivot_tables key");
        let inner_dict = value.cast::<pyo3::types::PyDict>().map_err(|_| {
            crate::errors::configuration_type(format!(
                "pivot_tables['{}']: expected dict, got {}",
                location,
                pytype_name(&value)
            ))
        })?;
        let inner = pydict_to_hashmap(inner_dict, &format!("pivot_tables['{}']", location))?;
        pivot_tables.insert(location, inner);
    }

    Ok(pivot_tables)
}

/// Look up an optional sub-value of a `cells` entry dict.
///
/// An explicitly-passed `None` reads as "not given", the same as an absent key.
/// The `cells` dict form is the only place a caller writes these keys out by
/// name, so a `None` produced by their own conditional expression must not be
/// harder to pass than omitting the key.
fn present_cell_field<'py>(
    d: &Bound<'py, pyo3::types::PyDict>,
    key: &str,
) -> PyResult<Option<Bound<'py, PyAny>>> {
    Ok(d.get_item(key)?.filter(|v| !v.is_none()))
}

/// Extract an optional string sub-value of a `cells` entry dict.
///
/// Classified rather than a bare `extract()?`: that propagates PyO3's own
/// `TypeError`, which is outside the public hierarchy — the same escape
/// `extract_typed!` closes for the top-level extractors.
fn cell_string_field(
    d: &Bound<'_, pyo3::types::PyDict>,
    cell_ref: &str,
    key: &str,
) -> PyResult<Option<String>> {
    match present_cell_field(d, key)? {
        Some(v) => v.extract::<String>().map(Some).map_err(|_| {
            crate::errors::configuration_type(format!(
                "cells['{}']: '{}' must be a string, got {}",
                cell_ref,
                key,
                pytype_name(&v)
            ))
        }),
        None => Ok(None),
    }
}

/// Extract an optional boolean cell option with a contextual type error.
fn cell_bool_field(
    d: &Bound<'_, pyo3::types::PyDict>,
    cell_ref: &str,
    key: &str,
) -> PyResult<bool> {
    match present_cell_field(d, key)? {
        Some(v) => v.extract::<bool>().map_err(|_| {
            crate::errors::configuration_type(format!(
                "cells['{}']: '{}' must be a bool, got {}",
                cell_ref,
                key,
                pytype_name(&v)
            ))
        }),
        None => Ok(false),
    }
}

/// The `cells` keys that are shorthand for a key of the reusable `format` dict.
/// A present (non-None) shorthand overrides the same key in `format`, explicit
/// `False` included.
const CELL_FORMAT_SHORTHANDS: [&str; 6] = [
    "num_format",
    "font_name",
    "quote_prefix",
    "align_horizontal",
    "align_vertical",
    "wrap_text",
];

/// Extract cells from Python dict (cell_ref -> value or {value, num_format, align_horizontal, ...})
pub(crate) fn extract_cells(py_dict: &Bound<'_, pyo3::types::PyDict>) -> PyResult<Vec<CellWrite>> {
    let mut cells = Vec::new();
    for (key, value) in py_dict.iter() {
        let cell_ref: String = extract_typed!(key, "a string cell reference", "cells key");
        let context = format!("cells['{}']", cell_ref);
        let (row, col) = parse_cell_ref(&cell_ref)
            .map_err(|e| crate::errors::configuration(format!("{}: {}", context, e)))?;

        // Check if value is a dict with "value" and optional formatting keys
        let Ok(d) = value.cast::<pyo3::types::PyDict>() else {
            cells.push(CellWrite {
                row,
                col,
                value: Some(value.unbind()),
                header_text: Default::default(),
                format: None,
                context,
            });
            continue;
        };
        let mut valid_keys = vec!["value", "format"];
        valid_keys.extend_from_slice(&CELL_FORMAT_SHORTHANDS);
        reject_unknown_dict_keys(d, &context, &valid_keys)?;
        // Absent is not `None`: without the key the cell keeps its content and
        // only its format changes.
        let val = d.get_item("value")?;

        // The shorthands are type-checked here, at extract time, so a wrong
        // type is refused before any sheet is written and the message names
        // the key as `cells['X']: 'key' must be ...`. Their values are then
        // parsed with the rest of the format at apply time.
        cell_string_field(d, &cell_ref, "num_format")?;
        cell_string_field(d, &cell_ref, "font_name")?;
        cell_bool_field(d, &cell_ref, "quote_prefix")?;
        cell_bool_field(d, &cell_ref, "wrap_text")?;
        // The two alignment parsers take a value, not an option, so the
        // cell and key go in front here -- the same `option['key']: 'field':`
        // form the apply layer uses. Without it a `cells` dict with two
        // entries answered `Unknown horizontal alignment 'bogus'` and
        // nothing said which cell.
        if let Some(ah) = cell_string_field(d, &cell_ref, "align_horizontal")? {
            parse_horizontal_alignment(&ah).map_err(|e| {
                crate::errors::configuration(format!("{}: 'align_horizontal': {}", context, e))
            })?;
        }
        if let Some(av) = cell_string_field(d, &cell_ref, "align_vertical")? {
            parse_vertical_alignment(&av).map_err(|e| {
                crate::errors::configuration(format!("{}: 'align_vertical': {}", context, e))
            })?;
        }

        let reusable = present_cell_field(d, "format")?
            .map(|obj| {
                let dict = obj.cast::<pyo3::types::PyDict>().map_err(|_| {
                    crate::errors::configuration_type(format!(
                        "{}: 'format' must be a dict, got {}",
                        context,
                        pytype_name(&obj)
                    ))
                })?;
                pydict_to_hashmap(dict, &format!("{}['format']", context))
            })
            .transpose()?;
        let format_context = if reusable.is_some() {
            format!("{}['format']", context)
        } else {
            context
        };
        // Copying keeps the caller's dict untouched.
        let mut fields = reusable.unwrap_or_default();
        for key in CELL_FORMAT_SHORTHANDS {
            if let Some(value) = present_cell_field(d, key)? {
                fields.insert(key.to_string(), value.unbind());
            }
        }
        if val.is_none() && fields.values().all(|v| v.bind(d.py()).is_none()) {
            return Err(crate::errors::configuration(format!(
                "cells['{}'] dict missing 'value' key; without it the entry needs at least \
                 one format key that is not None",
                cell_ref
            )));
        }
        cells.push(CellWrite {
            row,
            col,
            value: val.map(Bound::unbind),
            header_text: Default::default(),
            format: (!fields.is_empty()).then_some(fields),
            context: format_context,
        });
    }
    Ok(cells)
}

/// The keys `page_setup` accepts.
const PAGE_SETUP_KEYS: &[&str] = &[
    "orientation",
    "paper_size",
    "first_page_number",
    "margins",
    "print_area",
    "repeat_rows",
    "repeat_columns",
    "fit_to_pages",
    "scale",
    "print_gridlines",
    "print_headings",
    "black_and_white",
    "draft",
    "center_horizontally",
    "center_vertically",
    "page_order",
    "row_breaks",
    "column_breaks",
    "header",
    "footer",
    "header_images",
    "footer_images",
    "header_footer_scale_with_doc",
    "header_footer_align_with_margins",
];

/// The keys of `page_setup['margins']`, in `Worksheet::set_margins` order.
const PAGE_MARGIN_KEYS: &[&str] = &["left", "right", "top", "bottom", "header", "footer"];

/// Paper names taken from the index table in rust_xlsxwriter's
/// `Worksheet::set_paper_size` documentation. Only unambiguous ones: the
/// table's "B4" is 250 x 354 mm, neither JIS nor ISO B4, so it has no name here.
const PAPER_NAMES: &[(&str, u8)] = &[
    ("letter", 1),
    ("tabloid", 3),
    ("legal", 5),
    ("a3", 8),
    ("a4", 9),
    ("a5", 11),
];

/// MS-OI29500 18.3.1.63 lists paper sizes through 118, reserving 48 and 49.
const MAX_PAPER_INDEX: i64 = 118;

/// Excel keeps at most 1023 manual breaks per direction; the crate refuses more.
const MAX_PAGE_BREAKS: usize = 1023;

/// Excel's limit for a header or footer, in UTF-16 units after the long codes
/// are shortened. rust_xlsxwriter prints a warning and drops a longer one.
const MAX_HEADER_FOOTER_LEN: usize = 255;

/// The largest page count Excel's "Fit to" fields take.
const MAX_FIT_PAGES: i64 = 32_767;

/// The largest margin `page_setup` takes, in inches. No paper in the writer's
/// table is near this size; the bound stops a value such as `1e300` from being
/// written into the file as a 301-digit number.
const MAX_MARGIN_INCHES: f64 = 50.0;

/// The long header and footer codes and the short form rust_xlsxwriter's
/// `set_header` and `set_footer` replace them with, in the crate's order.
const HEADER_FOOTER_LONG_CODES: &[(&str, &str)] = &[
    ("&[Tab]", "&A"),
    ("&[Date]", "&D"),
    ("&[File]", "&F"),
    ("&[Page]", "&P"),
    ("&[Path]", "&Z"),
    ("&[Time]", "&T"),
    ("&[Pages]", "&N"),
    ("&[Picture]", "&G"),
];

/// A present, non-`None` value of `key`.
fn page_setup_value<'py>(
    dict: &Bound<'py, pyo3::types::PyDict>,
    key: &str,
) -> PyResult<Option<Bound<'py, PyAny>>> {
    Ok(dict.get_item(key)?.filter(|v| !v.is_none()))
}

/// A `bool` key of `page_setup`.
fn page_setup_bool(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
    key: &str,
) -> PyResult<Option<bool>> {
    page_setup_value(dict, key)?
        .map(|v| {
            v.extract::<bool>().map_err(|_| {
                crate::errors::configuration_type(format!(
                    "{}: '{}' must be a bool, got {}",
                    context,
                    key,
                    pytype_name(&v)
                ))
            })
        })
        .transpose()
}

/// An integer between `min` and `max`, never a `bool`. `label` names the key,
/// and the element when the key holds a pair.
fn page_setup_int(
    value: &Bound<'_, PyAny>,
    context: &str,
    label: &str,
    min: i64,
    max: i64,
) -> PyResult<i64> {
    let wrong_type = || {
        crate::errors::configuration_type(format!(
            "{}: {} must be an integer, got {}",
            context,
            label,
            pytype_name(value)
        ))
    };
    if value.is_instance_of::<pyo3::types::PyBool>() {
        return Err(wrong_type());
    }
    let Ok(number) = value.extract::<i64>() else {
        // A Python int that does not fit an i64 is a value out of range, not
        // a value of the wrong type.
        if value.is_instance_of::<pyo3::types::PyInt>() {
            return Err(crate::errors::configuration(format!(
                "{}: {} must be between {} and {}, got an integer far outside that range",
                context, label, min, max
            )));
        }
        return Err(wrong_type());
    };
    if !(min..=max).contains(&number) {
        return Err(crate::errors::configuration(format!(
            "{}: {} must be between {} and {}, got {}",
            context, label, min, max, number
        )));
    }
    Ok(number)
}

/// A string key of `page_setup`.
fn page_setup_string(value: &Bound<'_, PyAny>, context: &str, key: &str) -> PyResult<String> {
    value.extract().map_err(|_| {
        crate::errors::configuration_type(format!(
            "{}: '{}' must be a string, got {}",
            context,
            key,
            pytype_name(value)
        ))
    })
}

/// A two-element sequence, as `Sequence[int]` in the annotation promises; a
/// `str` or `bytes` is not one (`None`, like any other non-sequence).
fn page_setup_pair<'py>(
    value: &Bound<'py, PyAny>,
    context: &str,
    key: &str,
    shape: &str,
) -> PyResult<Option<(Bound<'py, PyAny>, Bound<'py, PyAny>)>> {
    let Some(value) = sequence_as_list(value)? else {
        return Ok(None);
    };
    let len = value.len();
    if len != 2 {
        return Err(crate::errors::configuration(format!(
            "{}: '{}' must be {}, got {} elements",
            context, key, shape, len
        )));
    }
    Ok(Some((value.get_item(0)?, value.get_item(1)?)))
}

/// `repeat_rows` or `repeat_columns`: one zero-based index, or a
/// `(first, last)` pair with `first <= last`.
fn page_setup_span(
    value: &Bound<'_, PyAny>,
    context: &str,
    key: &str,
    max: i64,
) -> PyResult<(i64, i64)> {
    let shape = "an index or a (first, last) pair";
    let (first, last) = match page_setup_pair(value, context, key, shape)? {
        Some((first, last)) => (
            page_setup_int(&first, context, &format!("'{}' first", key), 0, max)?,
            page_setup_int(&last, context, &format!("'{}' last", key), 0, max)?,
        ),
        None => {
            // An int too large for i64 is still an index, refused for its
            // range by `page_setup_int` below.
            if value.is_instance_of::<pyo3::types::PyBool>()
                || (value.extract::<i64>().is_err()
                    && !value.is_instance_of::<pyo3::types::PyInt>())
            {
                return Err(crate::errors::configuration_type(format!(
                    "{}: '{}' must be {}, got {}",
                    context,
                    key,
                    shape,
                    pytype_name(value)
                )));
            }
            let index = page_setup_int(value, context, &format!("'{}'", key), 0, max)?;
            (index, index)
        }
    };
    if first > last {
        return Err(crate::errors::configuration(format!(
            "{}: '{}' first must not be after last, got ({}, {})",
            context, key, first, last
        )));
    }
    Ok((first, last))
}

/// `row_breaks` or `column_breaks`: zero-based indexes of the rows or columns
/// that start a new page, sorted and without repeats.
///
/// rust_xlsxwriter drops a 0 without a word (nothing comes before the first
/// row), so it is refused here instead.
fn page_setup_breaks(
    value: &Bound<'_, PyAny>,
    context: &str,
    key: &str,
    max: i64,
) -> PyResult<Vec<u32>> {
    let list = sequence_as_list(value)?.ok_or_else(|| {
        crate::errors::configuration_type(format!(
            "{}: '{}' must be a list of integers, got {}",
            context,
            key,
            pytype_name(value)
        ))
    })?;
    let mut breaks = Vec::with_capacity(list.len());
    for (position, item) in list.iter().enumerate() {
        let label = format!("'{}'[{}]", key, position);
        let index = page_setup_int(&item, context, &label, 0, max)?;
        if index == 0 {
            return Err(crate::errors::configuration(format!(
                "{}: {} is 0, and a break goes before the index given, so nothing can \
                 come before 0. The first possible break is 1",
                context, label
            )));
        }
        // Safe: bounded by `max`, which is at most the last row index.
        breaks.push(index as u32);
    }
    breaks.sort_unstable();
    breaks.dedup();
    if breaks.len() > MAX_PAGE_BREAKS {
        return Err(crate::errors::configuration(format!(
            "{}: '{}' has {} breaks, and Excel keeps at most {}",
            context,
            key,
            breaks.len(),
            MAX_PAGE_BREAKS
        )));
    }
    Ok(breaks)
}

fn page_setup_images(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
    image_key: &str,
) -> PyResult<[Option<PrintImage>; 3]> {
    let mut images = [None, None, None];
    if let Some(value) = page_setup_value(dict, image_key)? {
        let map = mapping_as_dict(&value)?.ok_or_else(|| {
            crate::errors::configuration_type(format!(
                "{context}: '{image_key}' must be a mapping, got {}",
                pytype_name(&value)
            ))
        })?;
        let location = format!("{context}['{image_key}']");
        reject_unknown_dict_keys(&map, &location, &PRINT_SECTIONS)?;
        for (index, section) in PRINT_SECTIONS.iter().enumerate() {
            let Some(source) = map.get_item(*section)? else {
                continue;
            };
            images[index] = Some(if let Ok(data) = source.cast::<pyo3::types::PyBytes>() {
                PrintImage::Data(data.as_bytes().to_vec())
            } else if source.is_instance_of::<pyo3::types::PyString>() {
                PrintImage::Path(option_text(&source, &location, section)?)
            } else {
                return Err(crate::errors::configuration_type(format!(
                    "{location}: '{section}' must be an image path (str) or bytes, got {}",
                    pytype_name(&source)
                )));
            });
        }
    }
    Ok(images)
}

/// An image-only header/footer gets the matching codes automatically.
/// With explicit text, match each picture to exactly one section.
fn page_setup_header_footer(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
    key: &str,
) -> PyResult<Option<HeaderFooter>> {
    let image_key = format!("{key}_images");
    let mut part = HeaderFooter {
        images: page_setup_images(dict, context, &image_key)?,
        ..Default::default()
    };
    let Some(value) = page_setup_value(dict, key)? else {
        for (image, marker) in part.images.iter().zip(["&L&G", "&C&G", "&R&G"]) {
            if image.is_some() {
                part.text.push_str(marker);
            }
        }
        return Ok((!part.text.is_empty()).then_some(part));
    };
    let text = page_setup_string(&value, context, key)?;
    // Each && is literal. Only an unpaired & can start a long code.
    let mut length = text.encode_utf16().count();
    let mut rest = text.as_str();
    let mut section = None;
    let mut pictures = [false; 3];
    while let Some((_, after)) = rest.split_once('&') {
        if let Some(tail) = after.strip_prefix('&') {
            // Excel can reinterpret &&L&G as &&G and lose the image.
            if tail.starts_with(['L', 'C', 'R']) && part.images.iter().any(Option::is_some) {
                return Err(crate::errors::configuration(format!(
                    "{context}: '{key}' cannot combine an escaped section code (&&L, &&C or &&R) with images"
                )));
            }
            rest = tail;
            continue;
        }
        rest = after;
        if let Some(i) = ['L', 'C', 'R']
            .iter()
            .position(|&code| after.starts_with(code))
        {
            section = Some(i);
        }
        let mut picture = after.starts_with('G');
        for &(long, short) in HEADER_FOOTER_LONG_CODES {
            if let Some(tail) = after.strip_prefix(&long[1..]) {
                // Both forms are ASCII.
                length -= long.len() - short.len();
                picture = short == "&G";
                rest = tail;
                break;
            }
        }
        if picture {
            let i = section.ok_or_else(|| {
                crate::errors::configuration(format!(
                    "{context}: '{key}' contains a picture code without &L, &C or &R"
                ))
            })?;
            if pictures[i] {
                return Err(crate::errors::configuration(format!(
                    "{context}: '{key}' contains two picture codes in the {} section",
                    PRINT_SECTIONS[i]
                )));
            }
            pictures[i] = true;
        }
    }
    if length > MAX_HEADER_FOOTER_LEN {
        return Err(crate::errors::configuration(format!(
            "{}: '{}' is {} characters long with the codes shortened ('&[Page]' counts as \
             '&P'), and Excel's limit is {}",
            context, key, length, MAX_HEADER_FOOTER_LEN
        )));
    }
    for (i, section) in PRINT_SECTIONS.iter().enumerate() {
        if pictures[i] && part.images[i].is_none() {
            return Err(crate::errors::configuration(format!(
                "{context}: '{key}' contains a picture code without '{image_key}' for '{section}'"
            )));
        }
        if !pictures[i] && part.images[i].is_some() {
            return Err(crate::errors::configuration(format!(
                "{context}: '{image_key}' needs a picture code (&G or &[Picture]) in the {section} section of '{key}'"
            )));
        }
    }
    part.text = text;
    Ok(Some(part))
}

/// `page_setup['margins']`: inches, each optional, `None` keeping Excel's default.
fn page_setup_margins(value: &Bound<'_, PyAny>, context: &str) -> PyResult<[Option<f64>; 6]> {
    let dict = mapping_as_dict(value)?.ok_or_else(|| {
        crate::errors::configuration_type(format!(
            "{}: 'margins' must be a dict, got {}",
            context,
            pytype_name(value)
        ))
    })?;
    let context = format!("{}['margins']", context);
    reject_unknown_dict_keys(&dict, &context, PAGE_MARGIN_KEYS)?;
    let mut margins = [None; 6];
    for (slot, key) in margins.iter_mut().zip(PAGE_MARGIN_KEYS) {
        let Some(v) = page_setup_value(&dict, key)? else {
            continue;
        };
        let wrong_type = || {
            crate::errors::configuration_type(format!(
                "{}: '{}' must be a number, got {}",
                context,
                key,
                pytype_name(&v)
            ))
        };
        if v.is_instance_of::<pyo3::types::PyBool>() {
            return Err(wrong_type());
        }
        let out_of_range = |got: String| {
            crate::errors::configuration(format!(
                "{}: '{}' must be a finite number of inches from 0 to {}, got {}",
                context, key, MAX_MARGIN_INCHES, got
            ))
        };
        let Ok(inches) = v.extract::<f64>() else {
            // An int too large for a float is a value out of range.
            if v.is_instance_of::<pyo3::types::PyInt>() {
                return Err(out_of_range(
                    "an integer far outside that range".to_string(),
                ));
            }
            return Err(wrong_type());
        };
        // `set_margins` reads a negative value as "keep the default", so a
        // negative margin would be dropped rather than written.
        if !inches.is_finite() || !(0.0..=MAX_MARGIN_INCHES).contains(&inches) {
            // Debug, so that 1e300 reads as `1e300`, not as 301 digits.
            return Err(out_of_range(format!("{:?}", inches)));
        }
        // -0.0 passes the range check and would be written as `left="-0"`.
        *slot = Some(if inches == 0.0 { 0.0 } else { inches });
    }
    Ok(margins)
}

/// Extract `page_setup`, the per-sheet print settings.
///
/// Every key is checked here, before the workbook exists, because the setters
/// check almost nothing: `set_print_scale` prints a warning for a scale outside
/// 10-400 and keeps the old one, `set_header` drops a text over 255 characters
/// the same way, and `set_print_scale` and `set_print_fit_to_pages` silently
/// cancel each other, so whichever runs last would win.
pub(crate) fn extract_page_setup(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
) -> PyResult<PageSetup> {
    reject_unknown_dict_keys(dict, context, PAGE_SETUP_KEYS)?;
    let mut setup = PageSetup::default();

    if let Some(v) = page_setup_value(dict, "orientation")? {
        setup.landscape = Some(
            match page_setup_string(&v, context, "orientation")?.as_str() {
                "portrait" => false,
                "landscape" => true,
                other => {
                    return Err(crate::errors::configuration(format!(
                        "{}: 'orientation' must be 'portrait' or 'landscape', got '{}'",
                        context, other
                    )))
                }
            },
        );
    }
    if let Some(v) = page_setup_value(dict, "first_page_number")? {
        setup.first_page_number =
            Some(page_setup_int(&v, context, "'first_page_number'", 1, u16::MAX.into())? as u16);
    }
    if let Some(v) = page_setup_value(dict, "paper_size")? {
        setup.paper_size = Some(if v.is_instance_of::<pyo3::types::PyString>() {
            // Case-sensitive, as 'orientation' and 'page_order' are.
            let name = option_text(&v, context, "'paper_size'")?;
            PAPER_NAMES
                .iter()
                .find(|(known, _)| *known == name)
                .map(|&(_, index)| index)
                .ok_or_else(|| {
                    crate::errors::configuration(format!(
                        "{}: unknown 'paper_size' '{}'. Valid names: {}, or an index from 0 to {} except 48 and 49",
                        context,
                        name,
                        PAPER_NAMES
                            .iter()
                            .map(|(known, _)| *known)
                            .collect::<Vec<_>>()
                            .join(", "),
                        MAX_PAPER_INDEX
                    ))
                })?
        } else {
            let index = page_setup_int(&v, context, "'paper_size'", 0, MAX_PAPER_INDEX)?;
            if matches!(index, 48 | 49) {
                return Err(crate::errors::configuration(format!(
                    "{context}: 'paper_size' {index} is reserved"
                )));
            }
            index as u8
        });
    }
    if let Some(v) = page_setup_value(dict, "margins")? {
        setup.margins = Some(page_setup_margins(&v, context)?);
    }
    if let Some(v) = page_setup_value(dict, "print_area")? {
        let range = page_setup_string(&v, context, "print_area")?;
        let area = if let Some(columns) = page_setup_columns(&range) {
            columns.map(|(first, last)| (0, first, MAX_ROW_INDEX as u32, last))
        } else if range.contains(':') {
            crate::parse::parse_cell_range(&range)
        } else {
            crate::parse::parse_cell_ref(&range).map(|(r, c)| (r, c, r, c))
        }
        .map_err(|e| crate::errors::configuration(format!("{}: 'print_area': {}", context, e)))?;
        if i64::from(area.2) > MAX_ROW_INDEX {
            return Err(crate::errors::configuration(format!(
                "{}: 'print_area' '{}' goes past Excel's last row, 1048576",
                context, range
            )));
        }
        // The crate ignores a print area that is the whole grid without a word.
        if area == (0, 0, MAX_ROW_INDEX as u32, MAX_COLUMN_INDEX as u16) {
            return Err(crate::errors::configuration(format!(
                "{}: 'print_area' '{}' is the whole sheet, which Excel cannot store as a print \
                 area. Leave print_area out to print the used range",
                context, range
            )));
        }
        setup.print_area = Some(area);
    }
    if let Some(v) = page_setup_value(dict, "repeat_rows")? {
        let (first, last) = page_setup_span(&v, context, "repeat_rows", MAX_ROW_INDEX)?;
        setup.repeat_rows = Some((first as u32, last as u32));
    }
    if let Some(v) = page_setup_value(dict, "repeat_columns")? {
        setup.repeat_columns = Some(if v.is_instance_of::<pyo3::types::PyString>() {
            let text = page_setup_string(&v, context, "repeat_columns")?;
            // Invalid strings raised ConfigurationTypeError before letter spans were accepted.
            page_setup_columns(&text)
                .unwrap_or_else(|| Err(format!("got '{text}'")))
                .map_err(|e| {
                    crate::errors::configuration_type(format!(
                        "{context}: 'repeat_columns' expects a column range like 'A:B', {e}"
                    ))
                })?
        } else {
            let (first, last) = page_setup_span(&v, context, "repeat_columns", MAX_COLUMN_INDEX)?;
            (first as u16, last as u16)
        });
    }
    if let Some(v) = page_setup_value(dict, "fit_to_pages")? {
        let shape = "a (width, height) pair";
        let (width, height) =
            page_setup_pair(&v, context, "fit_to_pages", shape)?.ok_or_else(|| {
                crate::errors::configuration_type(format!(
                    "{}: 'fit_to_pages' must be {}, got {}",
                    context,
                    shape,
                    pytype_name(&v)
                ))
            })?;
        let width = page_setup_int(&width, context, "'fit_to_pages' width", 0, MAX_FIT_PAGES)?;
        let height = page_setup_int(&height, context, "'fit_to_pages' height", 0, MAX_FIT_PAGES)?;
        if width == 0 && height == 0 {
            return Err(crate::errors::configuration(format!(
                "{}: 'fit_to_pages' is (0, 0); 0 means as many pages as needed, so at least \
                 one of width and height must be 1 or more",
                context
            )));
        }
        setup.fit_to_pages = Some((width as u16, height as u16));
    }
    if let Some(v) = page_setup_value(dict, "scale")? {
        setup.scale = Some(page_setup_int(&v, context, "'scale'", 10, 400)? as u16);
    }
    setup.print_gridlines = page_setup_bool(dict, context, "print_gridlines")?;
    setup.print_headings = page_setup_bool(dict, context, "print_headings")?;
    setup.black_and_white = page_setup_bool(dict, context, "black_and_white")?;
    setup.draft = page_setup_bool(dict, context, "draft")?;
    setup.center_horizontally = page_setup_bool(dict, context, "center_horizontally")?;
    setup.center_vertically = page_setup_bool(dict, context, "center_vertically")?;
    if let Some(v) = page_setup_value(dict, "page_order")? {
        setup.over_then_down = Some(
            match page_setup_string(&v, context, "page_order")?.as_str() {
                "down_then_over" => false,
                "over_then_down" => true,
                other => {
                    return Err(crate::errors::configuration(format!(
                        "{}: 'page_order' must be 'down_then_over' or 'over_then_down', got '{}'",
                        context, other
                    )))
                }
            },
        );
    }
    if let Some(v) = page_setup_value(dict, "row_breaks")? {
        setup.row_breaks = Some(page_setup_breaks(&v, context, "row_breaks", MAX_ROW_INDEX)?);
    }
    if let Some(v) = page_setup_value(dict, "column_breaks")? {
        setup.column_breaks = Some(page_setup_breaks(
            &v,
            context,
            "column_breaks",
            MAX_COLUMN_INDEX,
        )?);
    }
    setup.header = page_setup_header_footer(dict, context, "header")?;
    setup.footer = page_setup_header_footer(dict, context, "footer")?;
    setup.header_footer_scale_with_doc =
        page_setup_bool(dict, context, "header_footer_scale_with_doc")?;
    setup.header_footer_align_with_margins =
        page_setup_bool(dict, context, "header_footer_align_with_margins")?;

    // Combinations Excel cannot show. `set_print_scale` and
    // `set_print_fit_to_pages` reset each other, and Excel ignores manual
    // breaks on a sheet fitted to pages.
    if setup.fit_to_pages.is_some() {
        if setup.scale.is_some() {
            return Err(crate::errors::configuration(format!(
                "{}: 'scale' and 'fit_to_pages' are both set, and a sheet prints either at a \
                 scale or fitted to pages. Set one of them",
                context
            )));
        }
        let has_breaks = |b: &Option<Vec<u32>>| b.as_ref().is_some_and(|b| !b.is_empty());
        if let Some(key) = [
            ("row_breaks", has_breaks(&setup.row_breaks)),
            ("column_breaks", has_breaks(&setup.column_breaks)),
        ]
        .iter()
        .find_map(|&(key, set)| set.then_some(key))
        {
            return Err(crate::errors::configuration(format!(
                "{}: 'fit_to_pages' and '{}' are both set, and Excel ignores manual page \
                 breaks on a sheet fitted to pages. Set one of them",
                context, key
            )));
        }
    }
    Ok(setup)
}

/// Keep ranges compact. Repeated or overlapping spans must not make us walk
/// the same rows repeatedly, particularly for a range reaching the grid edge.
fn hidden_ranges(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
    key: &str,
    axis: OutlineAxis,
) -> PyResult<Vec<(u32, u32)>> {
    let Some(value) = page_setup_value(dict, key)? else {
        return Ok(Vec::new());
    };
    let list = sequence_as_list(&value)?.ok_or_else(|| {
        crate::errors::configuration_type(format!(
            "{context}: '{key}' must be a sequence of ranges"
        ))
    })?;
    let mut ranges = Vec::with_capacity(list.len());
    for (i, item) in list.iter().enumerate() {
        let label = format!("{context}: '{key}'[{i}]");
        let text: String = item.extract().map_err(|_| {
            crate::errors::configuration_type(format!(
                "{label} must be a string, got {}",
                pytype_name(&item)
            ))
        })?;
        ranges.push(axis.range(&text, &label)?);
    }
    ranges.sort_unstable();
    ranges.dedup_by(|next, current| {
        if next.0 <= current.1 + 1 {
            current.1 = current.1.max(next.1);
            true
        } else {
            false
        }
    });
    Ok(ranges)
}

/// The keys `sheet_view` accepts.
const SHEET_VIEW_KEYS: &[&str] = &[
    "zoom",
    "show_gridlines",
    "right_to_left",
    "view",
    "show_zeros",
    "selection",
    "top_left_cell",
    "freeze_panes_top_left_cell",
    "hidden",
    "active",
    "selected",
    "first_tab",
    "summary_rows_below",
    "summary_columns_right",
    "hidden_rows",
    "hidden_columns",
    "default_row_height",
    "hide_unused_rows",
];

/// Excel's zoom range in percent; `Worksheet::set_zoom` prints a warning on
/// stderr and keeps 100 for anything outside it.
const MIN_ZOOM: i64 = 10;
const MAX_ZOOM: i64 = 400;

/// Refuse a reference spelling that the cell keys of `sheet_view` (`selection`,
/// `top_left_cell`, `freeze_panes_top_left_cell`) and the ranges of
/// `protection` do not take, before the shared parser sees it.
///
/// The shared parser trims spaces, reads leading zeros and gives messages about
/// column letters for `'$B$2'`, `'Sheet1!B2'` and `'B:B'`, which say nothing a
/// user of these keys can act on. The keys are new, so they start strict: a
/// refusal can be relaxed later, an acceptance cannot be withdrawn. Lowercase
/// stays accepted. `takes_range` is true for a key that takes a range;
/// `option` names the option in the message.
fn reject_loose_reference(
    text: &str,
    context: &str,
    key: &str,
    takes_range: bool,
    option: &str,
) -> PyResult<()> {
    let example = if takes_range {
        "'B2' or 'B2:D5'"
    } else {
        "'B2'"
    };
    let refuse = |why: String| {
        Err(crate::errors::configuration(format!(
            "{}: '{}' '{}' {}",
            context, key, text, why
        )))
    };
    if text.contains('$') {
        return refuse(format!(
            "contains '$' signs, which {} does not take: write the reference without them, \
             such as {}",
            option, example
        ));
    }
    if text.contains('!') {
        return refuse(format!(
            "names a sheet, and {} always refers to its own sheet: write the reference \
             without the sheet name, such as {}",
            option, example
        ));
    }
    if text.chars().any(char::is_whitespace) {
        return refuse(format!(
            "contains a space: write the reference without spaces, such as {}",
            example
        ));
    }
    let parts: Vec<&str> = text.split(':').collect();
    if parts.len() > 1 {
        let whole = |p: &&str, f: fn(&char) -> bool| !p.is_empty() && p.chars().all(|c| f(&c));
        if parts.iter().any(|p| whole(p, char::is_ascii_alphabetic)) {
            return refuse(format!(
                "is a whole column, which {} does not accept: write a cell or a range of \
                 cells, such as {}",
                option, example
            ));
        }
        if parts.iter().any(|p| whole(p, char::is_ascii_digit)) {
            return refuse(format!(
                "is a whole row, which {} does not accept: write a cell or a range of \
                 cells, such as {}",
                option, example
            ));
        }
        if !takes_range {
            return refuse("is a range, and the key takes one cell, such as 'B2'".to_string());
        }
    }
    for part in parts {
        let letters = part.chars().take_while(char::is_ascii_alphabetic).count();
        // Every counted char is ASCII, so the count is also the byte offset.
        let digits = &part[letters..];
        let trimmed = digits.trim_start_matches('0');
        if letters > 0
            && digits.len() > 1
            && digits.starts_with('0')
            && !trimmed.is_empty()
            && digits.chars().all(|c| c.is_ascii_digit())
        {
            return refuse(format!(
                "has a leading zero in a row number: write '{}{}' instead of '{}'",
                &part[..letters],
                trimmed,
                part
            ));
        }
    }
    Ok(())
}

/// One cell of `sheet_view`, `'B2'`, zero-based, inside the grid.
fn sheet_view_cell(value: &Bound<'_, PyAny>, context: &str, key: &str) -> PyResult<(u32, u16)> {
    let text = page_setup_string(value, context, key)?;
    reject_loose_reference(&text, context, key, false, "sheet_view")?;
    let (row, col) = crate::parse::parse_cell_ref(&text)
        .map_err(|e| crate::errors::configuration(format!("{}: '{}': {}", context, key, e)))?;
    if i64::from(row) > MAX_ROW_INDEX {
        return Err(crate::errors::configuration(format!(
            "{}: '{}' '{}' goes past Excel's last row, 1048576",
            context, key, text
        )));
    }
    Ok((row, col))
}

/// Extract `sheet_view`, how a sheet looks and behaves when the workbook is opened.
///
/// Every key is checked here, before the workbook exists: `set_zoom` prints a
/// warning for a zoom outside 10-400 and keeps 100. A hidden sheet that is also
/// active, selected or the first tab is refused here too: the writer's setters
/// undo each other in call order (`set_active` unhides, `set_hidden` deactivates),
/// so whichever ran last would win without a word. The rules that need every
/// sheet of the call, or `freeze_panes`, are checked by the entry points.
pub(crate) fn extract_sheet_view(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
) -> PyResult<SheetView> {
    reject_unknown_dict_keys(dict, context, SHEET_VIEW_KEYS)?;
    let mut view = SheetView::default();

    if let Some(v) = page_setup_value(dict, "zoom")? {
        // Safe: bounded by 10..=400.
        view.zoom = Some(page_setup_int(&v, context, "'zoom'", MIN_ZOOM, MAX_ZOOM)? as u16);
    }
    view.show_gridlines = page_setup_bool(dict, context, "show_gridlines")?;
    view.right_to_left = page_setup_bool(dict, context, "right_to_left")?;
    if let Some(v) = page_setup_value(dict, "view")? {
        view.view = Some(match page_setup_string(&v, context, "view")?.as_str() {
            "normal" => PageView::Normal,
            "page_layout" => PageView::PageLayout,
            "page_break_preview" => PageView::PageBreakPreview,
            other => {
                return Err(crate::errors::configuration(format!(
                    "{}: 'view' must be 'normal', 'page_layout' or 'page_break_preview', got '{}'",
                    context, other
                )))
            }
        });
    }
    view.show_zeros = page_setup_bool(dict, context, "show_zeros")?;
    if let Some(v) = page_setup_value(dict, "selection")? {
        let text = page_setup_string(&v, context, "selection")?;
        reject_loose_reference(&text, context, "selection", true, "sheet_view")?;
        let (first_row, first_col, last_row, last_col) = if text.contains(':') {
            crate::parse::parse_cell_range(&text).map_err(|e| {
                crate::errors::configuration(format!("{}: 'selection': {}", context, e))
            })?
        } else {
            let (row, col) = sheet_view_cell(&v, context, "selection")?;
            (row, col, row, col)
        };
        if i64::from(last_row) > MAX_ROW_INDEX {
            return Err(crate::errors::configuration(format!(
                "{}: 'selection' '{}' goes past Excel's last row, 1048576",
                context, text
            )));
        }
        view.selection = Some((first_row, first_col, last_row, last_col));
    }
    if let Some(v) = page_setup_value(dict, "top_left_cell")? {
        view.top_left_cell = Some(sheet_view_cell(&v, context, "top_left_cell")?);
    }
    if let Some(v) = page_setup_value(dict, "freeze_panes_top_left_cell")? {
        view.freeze_panes_top_left_cell =
            Some(sheet_view_cell(&v, context, "freeze_panes_top_left_cell")?);
    }
    if let Some(v) = page_setup_value(dict, "hidden")? {
        view.hidden = Some(if v.is_instance_of::<pyo3::types::PyString>() {
            // Case-sensitive, as every enum string of this library.
            let text = option_text(&v, context, "'hidden'")?;
            if text != "very_hidden" {
                return Err(crate::errors::configuration(format!(
                    "{}: 'hidden' must be True, False or 'very_hidden', got '{}'",
                    context, text
                )));
            }
            SheetVisibility::VeryHidden
        } else {
            match v.extract::<bool>() {
                Ok(true) => SheetVisibility::Hidden,
                Ok(false) => SheetVisibility::Visible,
                Err(_) => {
                    return Err(crate::errors::configuration_type(format!(
                        "{}: 'hidden' must be a bool or 'very_hidden', got {}",
                        context,
                        pytype_name(&v)
                    )))
                }
            }
        });
    }
    view.active = page_setup_bool(dict, context, "active")?;
    view.selected = page_setup_bool(dict, context, "selected")?;
    view.first_tab = page_setup_bool(dict, context, "first_tab")?;
    view.summary_rows_below = page_setup_bool(dict, context, "summary_rows_below")?;
    view.summary_columns_right = page_setup_bool(dict, context, "summary_columns_right")?;
    view.hidden_rows = hidden_ranges(dict, context, "hidden_rows", OutlineAxis::Rows)?;
    view.hidden_columns = hidden_ranges(dict, context, "hidden_columns", OutlineAxis::Columns)?;
    view.hide_unused_rows = page_setup_bool(dict, context, "hide_unused_rows")?;
    if let Some(value) = page_setup_value(dict, "default_row_height")? {
        let height = extract_dimension_value(&value, context, "default_row_height", "height")?;
        if !(0.75..=409.5).contains(&height) {
            return Err(crate::errors::configuration(format!(
                "{context}: 'default_row_height' must be between 0.75 and 409.5 points, got {height}"
            )));
        }
        view.default_row_height = Some(height);
    }

    if view.is_hidden() {
        if let Some(key) = [
            ("active", view.active),
            ("selected", view.selected),
            ("first_tab", view.first_tab),
        ]
        .iter()
        .find_map(|&(key, set)| (set == Some(true)).then_some(key))
        {
            return Err(crate::errors::configuration(format!(
                "{}: 'hidden' and '{}' are both set, and Excel cannot show a hidden sheet as \
                 the {}. Set one of them",
                context,
                key,
                match key {
                    "active" => "active sheet",
                    "selected" => "selected sheet",
                    _ => "first tab",
                }
            )));
        }
    }
    Ok(view)
}

/// The keys `properties` accepts.
const PROPERTIES_KEYS: &[&str] = &[
    "title",
    "subject",
    "author",
    "manager",
    "company",
    "category",
    "keywords",
    "comments",
    "status",
    "hyperlink_base",
    "created",
    "custom",
];

/// Values through this length survived an Excel open/save round trip.
/// Custom property names have a separate, shorter limit.
const MAX_PROPERTY_VALUE: usize = 32_768;
const MAX_PROPERTY_NAME: usize = 255;

/// Excel's date range, in years; the writer's `ExcelDateTime` refuses the rest.
const PROPERTY_YEARS: std::ops::RangeInclusive<i64> = 1900..=9999;

/// The text of a str option of `properties` or `protection`.
///
/// A str holding a lone surrogate cannot be encoded as UTF-8, and is refused
/// as such rather than as a value of the wrong type. `label` names the key;
/// no message quotes the value, which may be a password.
fn option_text(value: &Bound<'_, PyAny>, context: &str, label: &str) -> PyResult<String> {
    if let Ok(text) = value.extract::<String>() {
        return Ok(text);
    }
    if value.is_instance_of::<pyo3::types::PyString>() {
        return Err(crate::errors::configuration(format!(
            "{}: {} holds a lone surrogate, one half of a UTF-16 pair on its own, which is a \
             character that cannot be encoded",
            context, label
        )));
    }
    Err(crate::errors::configuration_type(format!(
        "{}: {} must be a string, got {}",
        context,
        label,
        pytype_name(value)
    )))
}

/// The first character of `text` that a property may not hold, if any.
///
/// The writer escapes control characters in document properties as `_xHHHH_`,
/// so the file stays well-formed, but whether Excel's property dialogs decode
/// that escape is unproven. They are refused, a refusal can be lifted later.
/// U+FFFE and U+FFFF are characters XML does not allow at all. `allow_breaks`
/// lets a tab and a line feed through, for values; a name is one line.
fn forbidden_property_char(text: &str, allow_breaks: bool) -> Option<char> {
    text.chars().find(|&c| {
        let breaks = c == '\t' || c == '\n';
        (c < ' ' && !(allow_breaks && breaks)) || c == '\u{FFFE}' || c == '\u{FFFF}'
    })
}

/// Whether `text` holds `_x` followed by four hex digits and `_`, the escape
/// Excel decodes to the character with that code in a document property.
fn holds_excel_escape(text: &str) -> bool {
    text.as_bytes().windows(7).any(|w| {
        w[0] == b'_' && w[1] == b'x' && w[2..6].iter().all(u8::is_ascii_hexdigit) && w[6] == b'_'
    })
}

/// A document property value may include line breaks. A name must be one line.
fn property_text(
    value: &Bound<'_, PyAny>,
    context: &str,
    label: &str,
    is_value: bool,
) -> PyResult<String> {
    let text = option_text(value, context, label)?;
    if let Some(c) = forbidden_property_char(&text, is_value) {
        let what = if c < ' ' {
            format!("the control character U+{:04X}", u32::from(c))
        } else {
            format!("U+{:04X}, a character XML does not allow", u32::from(c))
        };
        return Err(crate::errors::configuration(format!(
            "{}: {} contains {}, which a document property cannot hold{}",
            context,
            label,
            what,
            if is_value {
                "; only a tab and a line feed ('\\n') are allowed"
            } else {
                ""
            }
        )));
    }
    let units = text.encode_utf16().count();
    let limit = if is_value {
        MAX_PROPERTY_VALUE
    } else {
        MAX_PROPERTY_NAME
    };
    if units > limit {
        return Err(crate::errors::configuration(format!(
            "{}: {} is {} characters long, and a document property holds at most {}",
            context, label, units, limit
        )));
    }
    Ok(text)
}

/// A timezone-aware datetime, converted to UTC and cut to whole seconds, which
/// is all a document property stores.
///
/// A naive datetime is refused: a document property is a moment in UTC, and
/// reading a naive value as UTC or as local time would each be a guess about
/// what the caller meant. A refusal can be relaxed later; a guess cannot be
/// changed without changing files.
///
/// pandas' `NaT` is a `datetime` subclass that is no moment, and is refused
/// by name. An exception raised by the value's own `tzinfo` propagates
/// unchanged, as one raised by a file object's `write()` does; only an
/// `OverflowError` from the conversion to UTC is a value out of range.
fn property_datetime(value: &Bound<'_, PyAny>, context: &str, label: &str) -> PyResult<UtcSecond> {
    let out_of_range = || {
        crate::errors::configuration(format!(
            "{}: {} cannot be written: in UTC it must fall in Excel's date range, the years 1900 \
             to 9999",
            context, label
        ))
    };
    if pytype_name(value) == "NaTType" {
        return Err(crate::errors::configuration(format!(
            "{}: {} is NaT, pandas' missing time, which is no moment a document property can \
             store: leave the key out or give a timezone-aware datetime",
            context, label
        )));
    }
    let offset = value.call_method0("utcoffset")?;
    if offset.is_none() {
        return Err(crate::errors::configuration(format!(
            "{}: {} is a naive datetime, and a document property is stored in UTC: give it a \
             time zone, such as datetime(2024, 5, 1, 9, 30, tzinfo=timezone.utc)",
            context, label
        )));
    }
    let utc = value
        .py()
        .import("datetime")?
        .getattr("timezone")?
        .getattr("utc")?;
    let converted = value.call_method1("astimezone", (utc,)).map_err(|e| {
        if e.is_instance_of::<pyo3::exceptions::PyOverflowError>(value.py()) {
            out_of_range()
        } else {
            e
        }
    })?;
    let field = |name: &str| -> PyResult<i64> { converted.getattr(name)?.extract::<i64>() };
    let year = field("year")?;
    if !PROPERTY_YEARS.contains(&year) {
        return Err(out_of_range());
    }
    // Safe: a datetime's fields are inside these types, the year was checked.
    Ok(UtcSecond {
        year: year as u16,
        month: field("month")? as u8,
        day: field("day")? as u8,
        hour: field("hour")? as u8,
        minute: field("minute")? as u8,
        second: field("second")? as u8,
    })
}

/// A whole number of `properties['custom']`: a Python int or a numpy integer,
/// within the 32-bit range Excel stores in a number property.
fn custom_property_int(
    value: &Bound<'_, PyAny>,
    context: &str,
    label: &str,
) -> PyResult<CustomPropertyValue> {
    value
        .extract::<i32>()
        .map(CustomPropertyValue::Int)
        .map_err(|_| {
            crate::errors::configuration(format!(
                "{}: {} must be between {} and {}, the whole numbers Excel stores in a number \
                 property; give a larger number as a float or a str",
                context,
                label,
                i32::MIN,
                i32::MAX
            ))
        })
}

fn custom_property_real(number: f64, context: &str, label: &str) -> PyResult<CustomPropertyValue> {
    if !number.is_finite() {
        return Err(crate::errors::configuration(format!(
            "{}: {} must be a finite number, got {}",
            context, label, number
        )));
    }
    // The writer would store -0.0 as "-0"; it is the same number as 0.
    let number = if number == 0.0 { 0.0 } else { number };
    Ok(CustomPropertyValue::Real(number))
}

/// One value of `properties['custom']`, in the type Excel stores it as.
fn custom_property_value(
    value: &Bound<'_, PyAny>,
    context: &str,
    label: &str,
) -> PyResult<CustomPropertyValue> {
    use pyo3::types::{PyBool, PyDate, PyDateTime, PyFloat, PyInt, PyString};
    if value.is_instance_of::<PyBool>() {
        return Ok(CustomPropertyValue::Bool(value.extract()?));
    }
    if value.is_instance_of::<PyInt>() {
        return custom_property_int(value, context, label);
    }
    if value.is_instance_of::<PyFloat>() {
        return custom_property_real(value.extract()?, context, label);
    }
    if value.is_instance_of::<PyString>() {
        let text = property_text(value, context, label, true)?;
        if text.is_empty() {
            return Err(crate::errors::configuration(format!(
                "{}: {} is an empty string, and Excel keeps no custom property without a value",
                context, label
            )));
        }
        return Ok(CustomPropertyValue::Text(text));
    }
    if value.is_instance_of::<PyDateTime>() {
        return Ok(CustomPropertyValue::DateTime(property_datetime(
            value, context, label,
        )?));
    }
    if value.is_instance_of::<PyDate>() {
        return Err(crate::errors::configuration_type(format!(
            "{}: {} is a date without a time, and a document property is a moment in UTC: give a \
             timezone-aware datetime, such as datetime(2024, 5, 1, tzinfo=timezone.utc)",
            context, label
        )));
    }
    // numpy scalars, taken as the other options take them: a numpy bool where
    // a bool is taken (`extract::<bool>`, as `page_setup_bool` and
    // `freeze_panes` do), a numpy integer through `__index__` (as `zoom` does
    // through `page_setup_int`), and a numpy float, as `np.float64`, a `float`
    // subclass, already is.
    if let Ok(flag) = value.extract::<bool>() {
        return Ok(CustomPropertyValue::Bool(flag));
    }
    if value.hasattr("__index__")? {
        return custom_property_int(value, context, label);
    }
    if value.get_type().module()?.to_cow()? == "numpy" {
        let floating = value.py().import("numpy")?.getattr("floating")?;
        if value.is_instance(&floating)? {
            return custom_property_real(value.extract()?, context, label);
        }
    }
    Err(crate::errors::configuration_type(format!(
        "{}: {} must be a str, int, float, bool or timezone-aware datetime, got {}",
        context,
        label,
        pytype_name(value)
    )))
}

/// Extract `properties`, the document properties of the workbook.
///
/// Everything is checked here, before the workbook exists: the writer takes
/// any string and any `i32`, `f64` or date, and writes `NaN`, or a number
/// Excel refuses to open (`1e22` written in full), into `docProps/custom.xml`
/// without a word.
pub(crate) fn extract_properties(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
) -> PyResult<DocumentProperties> {
    reject_unknown_dict_keys(dict, context, PROPERTIES_KEYS)?;
    let mut props = DocumentProperties::default();
    let text = |key: &str| -> PyResult<Option<String>> {
        page_setup_value(dict, key)?
            .map(|v| property_text(&v, context, &format!("'{}'", key), true))
            .transpose()
    };
    props.title = text("title")?;
    props.subject = text("subject")?;
    props.author = text("author")?;
    props.manager = text("manager")?;
    props.company = text("company")?;
    props.category = text("category")?;
    props.keywords = text("keywords")?;
    props.comments = text("comments")?;
    props.status = text("status")?;
    props.hyperlink_base = text("hyperlink_base")?;
    if let Some(v) = page_setup_value(dict, "created")? {
        if !v.is_instance_of::<pyo3::types::PyDateTime>() {
            return Err(crate::errors::configuration_type(format!(
                "{}: 'created' must be a timezone-aware datetime, got {}",
                context,
                pytype_name(&v)
            )));
        }
        props.created = Some(property_datetime(&v, context, "'created'")?);
    }
    if let Some(v) = page_setup_value(dict, "custom")? {
        let custom = mapping_as_dict(&v)?.ok_or_else(|| {
            crate::errors::configuration_type(format!(
                "{}: 'custom' must be a dict of name to value, got {}",
                context,
                pytype_name(&v)
            ))
        })?;
        // Two names that differ only in case are refused: whether Excel keeps
        // both is unproven, and a refusal can be lifted later.
        let mut seen: HashMap<String, String> = HashMap::new();
        for (key, value) in custom.iter() {
            let name: String = key.extract().map_err(|_| {
                if key.is_instance_of::<pyo3::types::PyString>() {
                    crate::errors::configuration(format!(
                        "{}: 'custom' has a name that holds a lone surrogate, one half of a \
                         UTF-16 pair on its own, which is a character that cannot be encoded",
                        context
                    ))
                } else {
                    crate::errors::configuration_type(format!(
                        "{}: 'custom' names must be strings, got {}",
                        context,
                        pytype_name(&key)
                    ))
                }
            })?;
            let label = format!("custom['{}']", name);
            let name = property_text(&key, context, &format!("the name {}", label), false)?;
            if name.trim().is_empty() {
                return Err(crate::errors::configuration(format!(
                    "{}: 'custom' has an empty name, and a custom property needs one",
                    context
                )));
            }
            if let Some(earlier) = seen.insert(name.to_lowercase(), name.clone()) {
                return Err(crate::errors::configuration(format!(
                    "{}: 'custom' names '{}' and '{}' differ only in case; give each custom \
                     property a name of its own",
                    context, earlier, name
                )));
            }
            let value = custom_property_value(&value, context, &label)?;
            props.custom.push((name, value));
        }
    }
    Ok(props)
}

/// The keys a `protection` dict accepts: the password, one permission per
/// `ProtectionOptions` field named as XlsxWriter's `protect()` options are,
/// and the ranges users may still edit.
///
/// `ProtectionOptions::contents` is not one: the writer reads it for chart
/// sheets only, which xlsxturbo does not write.
const PROTECTION_KEYS: &[&str] = &[
    "password",
    "objects",
    "scenarios",
    "format_cells",
    "format_columns",
    "format_rows",
    "insert_columns",
    "insert_rows",
    "insert_hyperlinks",
    "delete_columns",
    "delete_rows",
    "select_locked_cells",
    "select_unlocked_cells",
    "sort",
    "autofilter",
    "pivot_tables",
    "unprotected_ranges",
];

/// The keys of one `unprotected_ranges` entry given as a dict.
const UNPROTECTED_RANGE_KEYS: &[&str] = &["range", "name", "password"];

/// The longest sheet or range password Excel's protection dialogs take.
const MAX_PROTECTION_PASSWORD_LEN: usize = 255;

/// The longest title of an unprotected range: Excel's limit for a name.
const MAX_RANGE_NAME_LEN: usize = 255;

/// A password of `protection` or of an unprotected range.
///
/// Excel stores only a 16-bit hash of it. The writer (`utility::hash_password`)
/// hashes the UTF-8 bytes and their count, which equals one value per
/// character for ASCII only. Excel failed to unprotect a sheet with the same
/// non-ASCII password used to protect it. Such a password is refused,
/// as is a control character. An empty password writes no hash at all,
/// which is protection without a password; it is refused so that it cannot be
/// mistaken for one, and the key is left out instead.
///
/// No message quotes the password, any character of it, a character's code
/// or its position, or its length: an error message lands in logs and
/// tracebacks.
fn protection_password(value: &Bound<'_, PyAny>, context: &str, label: &str) -> PyResult<String> {
    let text = option_text(value, context, label)?;
    if text.is_empty() {
        return Err(crate::errors::configuration(format!(
            "{}: {} is an empty string, which sets no password: leave the key out to protect \
             without one",
            context, label
        )));
    }
    if text.chars().any(|c| !(' '..='~').contains(&c)) {
        return Err(crate::errors::configuration(format!(
            "{}: {} holds a character that is not printable ASCII, and a password may hold only \
             printable ASCII characters (letters, digits, spaces and punctuation): for other \
             characters the stored hash is not proven to match the one Excel computes from the \
             password typed",
            context, label
        )));
    }
    if text.chars().count() > MAX_PROTECTION_PASSWORD_LEN {
        return Err(crate::errors::configuration(format!(
            "{}: {} is longer than {} characters, the most Excel takes",
            context, label, MAX_PROTECTION_PASSWORD_LEN
        )));
    }
    Ok(text)
}

/// The title of an unprotected range, as Excel's Allow Edit Ranges dialog
/// shows it.
///
/// Held to the rules of a defined name, ASCII only: a letter or underscore
/// first, then letters, digits, underscores and periods, and not a cell
/// reference. What Excel does with a title outside them is unproven, and a
/// refusal can be relaxed later.
fn unprotected_range_name(
    value: &Bound<'_, PyAny>,
    context: &str,
    label: &str,
) -> PyResult<String> {
    let name = option_text(value, context, label)?;
    let valid_first = name
        .chars()
        .next()
        .is_some_and(|c| c.is_ascii_alphabetic() || c == '_');
    let valid_rest = name
        .chars()
        .all(|c| c.is_ascii_alphanumeric() || c == '_' || c == '.');
    if !valid_first || !valid_rest {
        return Err(crate::errors::configuration(format!(
            "{}: {} '{}' is not a valid range title: start with a letter or an underscore, and \
             use only letters, digits, underscores and periods, such as 'Inputs'",
            context, label, name
        )));
    }
    if crate::parse::looks_like_cell_reference(&name) {
        return Err(crate::errors::configuration(format!(
            "{}: {} '{}' is a cell reference and cannot be a range title; pick another, such as \
             '_{}'",
            context, label, name, name
        )));
    }
    if name.len() > MAX_RANGE_NAME_LEN {
        return Err(crate::errors::configuration(format!(
            "{}: {} is {} characters long, and Excel takes at most {}",
            context,
            label,
            name.len(),
            MAX_RANGE_NAME_LEN
        )));
    }
    Ok(name)
}

/// The cells of an unprotected range, `'B2'` or `'B2:D10'`, zero-based.
fn unprotected_range_cells(
    value: &Bound<'_, PyAny>,
    context: &str,
    label: &str,
) -> PyResult<(u32, u16, u32, u16)> {
    let text = option_text(value, context, &format!("'{}'", label))?;
    reject_loose_reference(&text, context, label, true, "protection")?;
    let parsed = if text.contains(':') {
        crate::parse::parse_cell_range(&text)
    } else {
        crate::parse::parse_cell_ref(&text).map(|(row, col)| (row, col, row, col))
    };
    let (first_row, first_col, last_row, last_col) = parsed
        .map_err(|e| crate::errors::configuration(format!("{}: '{}': {}", context, label, e)))?;
    if i64::from(last_row) > MAX_ROW_INDEX {
        return Err(crate::errors::configuration(format!(
            "{}: '{}' '{}' goes past Excel's last row, 1048576",
            context, label, text
        )));
    }
    Ok((first_row, first_col, last_row, last_col))
}

/// Extract `protection['unprotected_ranges']`: each entry a range string or a
/// dict with `range` and the optional `name` and `password`.
///
/// A range without a name gets the writer's own, `Range1`, `Range2`, ...
/// counted over every entry, so that two entries with one title, which Excel
/// cannot tell apart, are refused here. Titles compare without regard to case,
/// as Excel's names do.
fn extract_unprotected_ranges(
    value: &Bound<'_, PyAny>,
    context: &str,
) -> PyResult<Vec<UnprotectedRange>> {
    let list = sequence_as_list(value)?.ok_or_else(|| {
        crate::errors::configuration_type(format!(
            "{}: 'unprotected_ranges' must be a list of ranges, got {}",
            context,
            pytype_name(value)
        ))
    })?;
    let mut ranges: Vec<UnprotectedRange> = Vec::with_capacity(list.len());
    let mut seen: HashMap<String, usize> = HashMap::new();
    for (index, item) in list.iter().enumerate() {
        let label = format!("unprotected_ranges[{}]", index);
        let (range, name, password) = if item.is_instance_of::<pyo3::types::PyString>() {
            (unprotected_range_cells(&item, context, &label)?, None, None)
        } else if let Some(dict) = mapping_as_dict(&item)? {
            let entry_context = format!("{}: {}", context, label);
            reject_unknown_dict_keys(&dict, &entry_context, UNPROTECTED_RANGE_KEYS)?;
            let range = match page_setup_value(&dict, "range")? {
                Some(v) => unprotected_range_cells(&v, context, &format!("{}['range']", label))?,
                None => {
                    return Err(crate::errors::configuration(format!(
                        "{}: missing required 'range' key, such as {{'range': 'B2:D10'}}",
                        entry_context
                    )))
                }
            };
            let name = page_setup_value(&dict, "name")?
                .map(|v| unprotected_range_name(&v, context, &format!("{}['name']", label)))
                .transpose()?;
            let password = page_setup_value(&dict, "password")?
                .map(|v| protection_password(&v, context, &format!("{}['password']", label)))
                .transpose()?;
            (range, name, password)
        } else {
            return Err(crate::errors::configuration_type(format!(
                "{}: {} must be a range string or a dict, got {}",
                context,
                label,
                pytype_name(&item)
            )));
        };
        // The writer's own default title, which it counts the same way.
        let name = name.unwrap_or_else(|| format!("Range{}", index + 1));
        if let Some(earlier) = seen.insert(name.to_ascii_lowercase(), index) {
            return Err(crate::errors::configuration(format!(
                "{}: unprotected_ranges[{}] and unprotected_ranges[{}] are both titled '{}'{}, and \
                 each range needs a title of its own",
                context,
                earlier,
                index,
                name,
                if name.starts_with("Range") {
                    " (a range without a name is titled Range1, Range2, ... by its position)"
                } else {
                    ""
                }
            )));
        }
        ranges.push(UnprotectedRange {
            range,
            name,
            password,
        });
    }
    Ok(ranges)
}

/// Extract `protection`: `True` protects the sheet with Excel's defaults,
/// `False` protects nothing, and a dict protects the sheet when it sets at
/// least one key.
///
/// `{}` protects nothing, like `False`, as `{}` sets nothing for `page_setup`
/// and `sheet_view`: per sheet it switches a workbook-wide `protection` off.
/// That leaves `True` as the one spelling of "protect with every default".
pub(crate) fn extract_protection(
    value: &Bound<'_, PyAny>,
    context: &str,
) -> PyResult<SheetProtection> {
    // `extract::<bool>` rather than a `PyBool` check, so that `numpy.bool_`
    // is taken here as by the permission keys (`page_setup_bool`).
    if let Ok(on) = value.extract::<bool>() {
        return Ok(SheetProtection {
            on,
            ..SheetProtection::default()
        });
    }
    let dict = mapping_as_dict(value)?.ok_or_else(|| {
        crate::errors::configuration_type(format!(
            "{} must be True, False or a dict, got {}",
            context,
            pytype_name(value)
        ))
    })?;
    reject_unknown_dict_keys(&dict, context, PROTECTION_KEYS)?;
    let flag = |key: &str| page_setup_bool(&dict, context, key);
    let mut protection = SheetProtection {
        on: false,
        password: page_setup_value(&dict, "password")?
            .map(|v| protection_password(&v, context, "'password'"))
            .transpose()?,
        objects: flag("objects")?,
        scenarios: flag("scenarios")?,
        format_cells: flag("format_cells")?,
        format_columns: flag("format_columns")?,
        format_rows: flag("format_rows")?,
        insert_columns: flag("insert_columns")?,
        insert_rows: flag("insert_rows")?,
        insert_hyperlinks: flag("insert_hyperlinks")?,
        delete_columns: flag("delete_columns")?,
        delete_rows: flag("delete_rows")?,
        select_locked_cells: flag("select_locked_cells")?,
        select_unlocked_cells: flag("select_unlocked_cells")?,
        sort: flag("sort")?,
        autofilter: flag("autofilter")?,
        pivot_tables: flag("pivot_tables")?,
        unprotected_ranges: Vec::new(),
    };
    let ranges = page_setup_value(&dict, "unprotected_ranges")?;
    if let Some(v) = &ranges {
        protection.unprotected_ranges = extract_unprotected_ranges(v, context)?;
    }
    // Excel's dialog lets users select locked cells only together with
    // unlocked ones; the other way round it cannot show.
    if protection.select_unlocked_cells == Some(false)
        && protection.select_locked_cells != Some(false)
    {
        return Err(crate::errors::configuration(format!(
            "{}: 'select_unlocked_cells' is False while 'select_locked_cells' is {}, and Excel \
             cannot let users select locked cells but not unlocked ones: set \
             'select_locked_cells' to False as well",
            context,
            if protection.select_locked_cells.is_some() {
                "True"
            } else {
                "left at its default, True"
            }
        )));
    }
    // Any key that is set, an empty list of ranges included, protects the sheet.
    protection.on = PROTECTION_KEYS
        .iter()
        .any(|key| matches!(dict.get_item(key), Ok(Some(v)) if !v.is_none()));
    Ok(protection)
}

/// The keys `table_options` accepts.
const TABLE_OPTIONS_KEYS: &[&str] = &[
    "total_row",
    "columns",
    "banded_rows",
    "banded_columns",
    "first_column",
    "last_column",
    "autofilter",
    "alt_text",
    "alt_text_title",
];

/// The keys of one entry of `table_options['columns']`.
const TABLE_COLUMN_KEYS: &[&str] = &["total_function", "total_label"];

/// The names of Excel's total-row functions, in the order messages list them.
const TOTAL_FUNCTION_NAMES: &[(&str, TotalFunction)] = &[
    ("average", TotalFunction::Average),
    ("count", TotalFunction::Count),
    ("count_nums", TotalFunction::CountNumbers),
    ("max", TotalFunction::Max),
    ("min", TotalFunction::Min),
    ("std_dev", TotalFunction::StdDev),
    ("sum", TotalFunction::Sum),
    ("var", TotalFunction::Var),
];

/// The longest text `table_options` writes as a label or an alt text, in
/// UTF-16 units: a table column name's limit. A refusal can be lifted later.
const MAX_TABLE_TEXT_LEN: usize = 255;

/// The longest formula Excel takes, in characters.
const MAX_FORMULA_LEN: usize = 8192;

/// A text of `table_options`: a total label or an alt text.
///
/// The writer puts each into an XML attribute (and a label into its cell as
/// well). Whether Excel matches a label whose cell and attribute carry a
/// control character or an `_xHHHH_` escape is unproven, and the writer does
/// not escape `_xHHHH_` in the alt texts at all, so both are refused.
fn table_text(value: &Bound<'_, PyAny>, context: &str, label: &str) -> PyResult<String> {
    let text = option_text(value, context, label)?;
    // An empty text writes nothing, and a value once accepted cannot be
    // withdrawn: leaving the key out says the same.
    if text.is_empty() {
        return Err(crate::errors::configuration(format!(
            "{}: {} is an empty string, which writes nothing: leave the key out",
            context, label
        )));
    }
    if let Some(c) = forbidden_property_char(&text, false) {
        let what = if c < ' ' {
            format!("the control character U+{:04X}", u32::from(c))
        } else {
            format!("U+{:04X}, a character XML does not allow", u32::from(c))
        };
        return Err(crate::errors::configuration(format!(
            "{}: {} contains {}, which a table cannot hold",
            context, label, what
        )));
    }
    if holds_excel_escape(&text) {
        return Err(crate::errors::configuration(format!(
            "{}: {} holds '_x' with four hex digits and '_', which Excel reads as an escaped \
             character",
            context, label
        )));
    }
    let units = text.encode_utf16().count();
    if units > MAX_TABLE_TEXT_LEN {
        return Err(crate::errors::configuration(format!(
            "{}: {} is {} characters long, counting a character outside the Basic Multilingual \
             Plane, such as an emoji, as two, and a table takes at most {}",
            context, label, units, MAX_TABLE_TEXT_LEN
        )));
    }
    Ok(text)
}

/// The first `@` of a formula that is an operator, if any: outside a string
/// literal, outside a quoted sheet name and not escaped with `'` inside a
/// structured reference.
///
/// The writer copies a total-row formula as given, while a table's own
/// formulas are stored with `[#This Row]` where Excel shows `@`, so such a
/// formula would reach the file in a form Excel does not write. An `@` in a
/// quoted sheet name (`'my@sheet'!A1`) is part of the name: the writer neither
/// expands nor escapes it there, and the formula reaches the file unchanged.
///
/// Three quoting rules apply: `"..."` is a string, with `""` for a quote;
/// outside brackets `'...'` is a sheet name, with `''` for a quote; inside
/// brackets `'` escapes the one character after it.
fn unescaped_at_sign(formula: &str) -> Option<usize> {
    let mut in_string = false;
    let mut in_sheet_name = false;
    let mut bracket_depth = 0usize;
    let mut chars = formula.char_indices().peekable();
    while let Some((index, c)) = chars.next() {
        if in_string {
            // `""` toggles twice, which is the escaped quote.
            in_string = c != '"';
        } else if in_sheet_name {
            if c == '\'' {
                if chars.peek().is_some_and(|&(_, next)| next == '\'') {
                    chars.next();
                } else {
                    in_sheet_name = false;
                }
            }
        } else if bracket_depth > 0 {
            match c {
                '\'' => {
                    chars.next();
                }
                '[' => bracket_depth += 1,
                ']' => bracket_depth -= 1,
                '@' => return Some(index),
                _ => {}
            }
        } else {
            match c {
                '"' => in_string = true,
                '\'' => in_sheet_name = true,
                '[' => bracket_depth = 1,
                '@' => return Some(index),
                _ => {}
            }
        }
    }
    None
}

/// The `total_function` of one column: a function name, or a formula that
/// starts with `=`. An unknown name is refused rather than taken as a formula.
fn total_function(value: &Bound<'_, PyAny>, context: &str) -> PyResult<TotalFunction> {
    let text = option_text(value, context, "'total_function'")?;
    if let Some((_, function)) = TOTAL_FUNCTION_NAMES.iter().find(|(name, _)| *name == text) {
        return Ok(function.clone());
    }
    let Some(body) = text.strip_prefix('=') else {
        let names: Vec<String> = TOTAL_FUNCTION_NAMES
            .iter()
            .map(|(name, _)| format!("'{}'", name))
            .collect();
        return Err(crate::errors::configuration(format!(
            "{}: 'total_function' must be one of {} or a formula starting with '=', got '{}'",
            context,
            names.join(", "),
            text
        )));
    };
    if body.trim().is_empty() {
        return Err(crate::errors::configuration(format!(
            "{}: 'total_function' is a formula with nothing after the '='",
            context
        )));
    }
    let units = text.encode_utf16().count();
    if units > MAX_FORMULA_LEN {
        return Err(crate::errors::configuration(format!(
            "{}: 'total_function' is a formula {} characters long, counting a character outside \
             the Basic Multilingual Plane, such as an emoji, as two, and Excel takes at most {}",
            context, units, MAX_FORMULA_LEN
        )));
    }
    if unescaped_at_sign(&text).is_some() {
        return Err(crate::errors::configuration(format!(
            "{}: 'total_function' holds '@' outside a string and a quoted sheet name, which \
             Excel does not store in a formula; write '@ for an '@' in a column name",
            context
        )));
    }
    Ok(TotalFunction::Custom(text))
}

/// One entry of `table_options['columns']`.
fn table_column_total(value: &Bound<'_, PyAny>, context: &str) -> PyResult<TableColumnTotal> {
    let dict = mapping_as_dict(value)?.ok_or_else(|| {
        crate::errors::configuration_type(format!(
            "{} must be a dict, got {}",
            context,
            pytype_name(value)
        ))
    })?;
    reject_unknown_dict_keys(&dict, context, TABLE_COLUMN_KEYS)?;
    let total = TableColumnTotal {
        function: page_setup_value(&dict, "total_function")?
            .map(|v| total_function(&v, context))
            .transpose()?,
        label: page_setup_value(&dict, "total_label")?
            .map(|v| table_text(&v, context, "'total_label'"))
            .transpose()?,
    };
    if total.function.is_some() && total.label.is_some() {
        return Err(crate::errors::configuration(format!(
            "{}: 'total_function' and 'total_label' are both set, and a total-row cell shows \
             one of them. Set one",
            context
        )));
    }
    Ok(total)
}

/// Extract `table_options`, the settings of the Excel table that `table_style`
/// writes for a frame.
///
/// Every key is checked here, before the workbook exists. Whether the frame
/// writes a table at all, and whether the column keys match its columns, is
/// checked by `write_frame`, which knows the frame.
pub(crate) fn extract_table_options(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
) -> PyResult<TableOptions> {
    reject_unknown_dict_keys(dict, context, TABLE_OPTIONS_KEYS)?;
    let flag = |key: &str| page_setup_bool(dict, context, key);
    let mut options = TableOptions {
        total_row: flag("total_row")?,
        banded_rows: flag("banded_rows")?,
        banded_columns: flag("banded_columns")?,
        first_column: flag("first_column")?,
        last_column: flag("last_column")?,
        autofilter: flag("autofilter")?,
        alt_text: page_setup_value(dict, "alt_text")?
            .map(|v| table_text(&v, context, "'alt_text'"))
            .transpose()?,
        alt_text_title: page_setup_value(dict, "alt_text_title")?
            .map(|v| table_text(&v, context, "'alt_text_title'"))
            .transpose()?,
        columns: IndexMap::new(),
    };
    if let Some(value) = page_setup_value(dict, "columns")? {
        let columns = mapping_as_dict(&value)?.ok_or_else(|| {
            crate::errors::configuration_type(format!(
                "{}: 'columns' must be a dict, got {}",
                context,
                pytype_name(&value)
            ))
        })?;
        for (key, entry) in columns.iter() {
            let name: String = key.extract().map_err(|_| {
                crate::errors::configuration_type(format!(
                    "{}: 'columns' keys must be column names (strings), got {}",
                    context,
                    pytype_name(&key)
                ))
            })?;
            let entry_context = format!("{}['columns']['{}']", context, name);
            if entry.is_none() {
                continue;
            }
            let total = table_column_total(&entry, &entry_context)?;
            options.columns.insert(name, total);
        }
    }
    let sets_a_total = options
        .columns
        .values()
        .find_map(|t| match (&t.function, &t.label) {
            (Some(_), _) => Some("'total_function'"),
            (None, Some(_)) => Some("'total_label'"),
            _ => None,
        });
    if let (Some(key), false) = (sets_a_total, options.has_total_row()) {
        return Err(crate::errors::configuration(format!(
            "{}: 'columns' sets a {} for the total row, and 'total_row' is not True, so there \
             is no total row to show it. Set 'total_row': True",
            context, key
        )));
    }
    Ok(options)
}

#[cfg(test)]
mod sheet_option_name_tests {
    use super::SHEET_OPTION_NAMES;
    use crate::types::EffectiveOpts;

    /// Every complex feature option declared via `define_options!` must also be a
    /// recognized per-sheet option key. Otherwise `dfs_to_xlsx`'s
    /// `validate_sheet_option_keys` would reject an option that `df_to_xlsx`
    /// accepts — a silent feature gap on the multi-sheet path with no compile
    /// error. Adding a `define_options!` field auto-grows `COMPLEX_OPTION_NAMES`,
    /// failing this test until the name is added to `SHEET_OPTION_NAMES` too.
    #[test]
    fn every_complex_option_is_a_valid_sheet_option() {
        for &name in EffectiveOpts::COMPLEX_OPTION_NAMES {
            assert!(
                SHEET_OPTION_NAMES.contains(&name),
                "complex option '{}' is declared in define_options! but missing from \
                 SHEET_OPTION_NAMES — dfs_to_xlsx would reject it as an unknown \
                 per-sheet option",
                name
            );
        }
    }
}

// `reject_unknown_keys` unit tests and the `SheetConfig::merge_with`
// empty-dict/absent-fallback tests live in `types.rs`, the natural home of
// the shared `reject_unknown_keys` helper and `merge_with` respectively —
// see `types::reject_unknown_keys_tests` and
// `types::complex_option_presence_tests`.
