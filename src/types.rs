//! Type definitions for xlsxturbo

use indexmap::IndexMap;
use pyo3::prelude::*;
use std::collections::HashMap;

/// Date formats by locale/order preference
/// ISO formats (YYYY-MM-DD) are always tried first as they're unambiguous
pub(crate) const DATE_PATTERNS_ISO: &[&str] = &[
    "%Y-%m-%d", // 2024-01-15
    "%Y/%m/%d", // 2024/01/15
];

/// European date formats (day first): DD-MM-YYYY
pub(crate) const DATE_PATTERNS_DMY: &[&str] = &[
    "%d-%m-%Y", // 15-01-2024
    "%d/%m/%Y", // 15/01/2024
];

/// US date formats (month first): MM-DD-YYYY
pub(crate) const DATE_PATTERNS_MDY: &[&str] = &[
    "%m-%d-%Y", // 01-15-2024
    "%m/%d/%Y", // 01/15/2024
];

/// Date order preference for ambiguous dates like 01-02-2024
#[derive(Debug, Clone, Copy, PartialEq, Default)]
pub enum DateOrder {
    /// Year-Month-Day first, then Day-Month-Year, then Month-Day-Year (default)
    #[default]
    Auto,
    /// US format: Month-Day-Year (01-02-2024 = January 2)
    MDY,
    /// European format: Day-Month-Year (01-02-2024 = February 1)
    DMY,
}

impl DateOrder {
    /// Parse from string, returns None for invalid input
    pub fn parse(s: &str) -> Option<Self> {
        match s.to_lowercase().as_str() {
            "auto" => Some(DateOrder::Auto),
            "mdy" | "us" => Some(DateOrder::MDY),
            "dmy" | "eu" | "european" => Some(DateOrder::DMY),
            _ => None,
        }
    }

    /// Get date patterns in order of preference
    pub(crate) fn patterns(&self) -> Vec<&'static str> {
        let mut patterns = Vec::with_capacity(6);
        // ISO formats are always first (unambiguous)
        patterns.extend_from_slice(DATE_PATTERNS_ISO);
        match self {
            DateOrder::Auto | DateOrder::DMY => {
                patterns.extend_from_slice(DATE_PATTERNS_DMY);
                patterns.extend_from_slice(DATE_PATTERNS_MDY);
            }
            DateOrder::MDY => {
                patterns.extend_from_slice(DATE_PATTERNS_MDY);
                patterns.extend_from_slice(DATE_PATTERNS_DMY);
            }
        }
        patterns
    }
}

/// Datetime formats we recognize
pub(crate) const DATETIME_PATTERNS: &[&str] = &[
    "%Y-%m-%dT%H:%M:%S",    // ISO 8601
    "%Y-%m-%d %H:%M:%S",    // Common format
    "%Y-%m-%dT%H:%M:%S%.f", // ISO 8601 with fractional seconds
    "%Y-%m-%d %H:%M:%S%.f", // With fractional seconds
];

/// Represents the detected type of a cell value
#[derive(Debug, Clone)]
pub(crate) enum CellValue {
    Empty,
    Integer(i64),
    Float(f64),
    Boolean(bool),
    Date(f64),     // Excel serial date
    DateTime(f64), // Excel serial datetime
    String(String),
}

/// Type alias for merged range tuple: (range_str, text, optional format_dict)
pub(crate) type MergedRange = (String, String, Option<HashMap<String, Py<PyAny>>>);

/// Type alias for hyperlink: (cell_ref, url, optional display_text, further
/// options). The fourth element holds the keys of the dict form beyond `cell`,
/// `url` and `text` (`tip`, `format`), validated in `apply::annotations`; it is
/// `None` for the tuple form.
pub(crate) type Hyperlink = (
    String,
    String,
    Option<String>,
    Option<HashMap<String, Py<PyAny>>>,
);

/// Type alias for comment: either simple text or dict with 'text' and optionally
/// 'author'. The third element holds the dict form's other keys (`visible`,
/// `width`, ...), validated in `apply::annotations`.
pub(crate) type Comment = (String, Option<String>, Option<HashMap<String, Py<PyAny>>>); // (text, author, options)

/// Type alias for validation: column name/pattern -> validation config
pub(crate) type ValidationConfig = HashMap<String, Py<PyAny>>;

/// Type alias for rich text segment: (text, optional format_dict) or just text
pub(crate) type RichTextSegment = (String, Option<HashMap<String, Py<PyAny>>>);

/// Image insertion config extracted from the Python API.
#[derive(Debug)]
pub(crate) struct ImageConfig {
    /// `None` when the image comes from the `data` key (bytes) instead.
    pub(crate) path: Option<String>,
    pub(crate) options: Option<HashMap<String, Py<PyAny>>>,
}

/// Checkbox insertion config extracted from the Python API.
#[derive(Debug)]
pub(crate) struct CheckboxConfig {
    pub(crate) checked: bool,
    pub(crate) format: Option<HashMap<String, Py<PyAny>>>,
}

/// Textbox insertion config extracted from the Python API.
#[derive(Debug)]
pub(crate) struct TextboxConfig {
    pub(crate) text: String,
    pub(crate) options: Option<HashMap<String, Py<PyAny>>>,
}

/// Type alias for native Excel chart config: cell_ref -> chart options dict
pub(crate) type ChartConfig = HashMap<String, Py<PyAny>>;

/// Type alias for sparkline config: location ref -> sparkline options dict
pub(crate) type SparklineConfig = HashMap<String, Py<PyAny>>;

/// Type alias for pivot table config: location -> pivot table options dict
pub(crate) type PivotTableConfig = HashMap<String, Py<PyAny>>;

#[derive(Debug, Clone, PartialEq)]
pub(crate) enum PrintImage {
    Path(String),
    Data(Vec<u8>),
}

#[derive(Debug, Default, Clone, PartialEq)]
pub(crate) struct HeaderFooter {
    pub(crate) text: String,
    /// Left, centre, right, in Excel's section order.
    pub(crate) images: [Option<PrintImage>; 3],
}

pub(crate) const PRINT_SECTIONS: [&str; 3] = ["left", "center", "right"];

/// How a sheet prints: the `page_setup` option, validated at extract time.
///
/// Typed eagerly rather than kept as a blob, because nothing in it needs a
/// GIL-bound rust_xlsxwriter type, and every check the crate does not make
/// itself (a scale outside 10-400, a header over 255 characters, scale and
/// fit-to-pages together) has to run before the setter, which only prints to
/// stderr or lets the last call win. `None` everywhere is "not set".
#[derive(Debug, Default, Clone, PartialEq)]
pub(crate) struct PageSetup {
    /// `Some(true)` landscape, `Some(false)` portrait.
    pub(crate) landscape: Option<bool>,
    /// Excel's paper index, 0 (printer default) to 118, excluding 48 and 49.
    pub(crate) paper_size: Option<u8>,
    pub(crate) first_page_number: Option<u16>,
    /// Left, right, top, bottom, header, footer in inches; `None` keeps Excel's default.
    pub(crate) margins: Option<[Option<f64>; 6]>,
    /// Zero-based (first_row, first_col, last_row, last_col).
    pub(crate) print_area: Option<(u32, u16, u32, u16)>,
    pub(crate) repeat_rows: Option<(u32, u32)>,
    pub(crate) repeat_columns: Option<(u16, u16)>,
    /// (width, height) in pages; 0 means as many as needed.
    pub(crate) fit_to_pages: Option<(u16, u16)>,
    pub(crate) scale: Option<u16>,
    pub(crate) print_gridlines: Option<bool>,
    pub(crate) print_headings: Option<bool>,
    pub(crate) black_and_white: Option<bool>,
    pub(crate) draft: Option<bool>,
    pub(crate) center_horizontally: Option<bool>,
    pub(crate) center_vertically: Option<bool>,
    /// `Some(true)` for "over, then down".
    pub(crate) over_then_down: Option<bool>,
    /// Zero-based rows that start a new page, each at least 1.
    pub(crate) row_breaks: Option<Vec<u32>>,
    /// Zero-based columns that start a new page, each at least 1.
    pub(crate) column_breaks: Option<Vec<u32>>,
    pub(crate) header: Option<HeaderFooter>,
    pub(crate) footer: Option<HeaderFooter>,
    pub(crate) header_footer_scale_with_doc: Option<bool>,
    pub(crate) header_footer_align_with_margins: Option<bool>,
}

/// The sheet's display mode: the `view` key of `sheet_view`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PageView {
    Normal,
    PageLayout,
    PageBreakPreview,
}

/// Whether a sheet is hidden: the `hidden` key of `sheet_view`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum SheetVisibility {
    Visible,
    Hidden,
    /// Hidden and absent from Excel's Unhide dialog.
    VeryHidden,
}

/// How a sheet looks and behaves when the workbook is opened: the
/// `sheet_view` option, validated at extract time.
///
/// Typed eagerly, like `PageSetup`: nothing in it needs a GIL-bound type, and
/// `set_zoom` only prints to stderr for a value outside 10-400. The sheet state
/// keys (`hidden`, `active`, `selected`, `first_tab`) are checked once more
/// across every sheet of the call, before anything is written, by
/// `workbook::reject_sheet_state_conflicts`. `None` everywhere is "not set".
#[derive(Debug, Default, Clone, PartialEq)]
pub(crate) struct SheetView {
    /// Percent, 10-400.
    pub(crate) zoom: Option<u16>,
    pub(crate) show_gridlines: Option<bool>,
    pub(crate) right_to_left: Option<bool>,
    pub(crate) view: Option<PageView>,
    pub(crate) show_zeros: Option<bool>,
    /// Zero-based (first_row, first_col, last_row, last_col); the first cell is the active cell.
    pub(crate) selection: Option<(u32, u16, u32, u16)>,
    /// Zero-based (row, col).
    pub(crate) top_left_cell: Option<(u32, u16)>,
    /// Zero-based (row, col) of the first cell shown in the scrolling area of frozen panes.
    pub(crate) freeze_panes_top_left_cell: Option<(u32, u16)>,
    pub(crate) hidden: Option<SheetVisibility>,
    pub(crate) active: Option<bool>,
    pub(crate) selected: Option<bool>,
    pub(crate) first_tab: Option<bool>,
    /// Excel's outline setting "Summary rows below detail"; `False` puts the
    /// outline button of a row group on the row above it.
    pub(crate) summary_rows_below: Option<bool>,
    /// "Summary columns to right of detail"; `False` puts the button on the
    /// column left of a column group.
    pub(crate) summary_columns_right: Option<bool>,
    /// Inclusive, zero-based spans, merged and sorted.
    pub(crate) hidden_rows: Vec<(u32, u32)>,
    pub(crate) hidden_columns: Vec<(u32, u32)>,
    pub(crate) default_row_height: Option<f64>,
    pub(crate) hide_unused_rows: Option<bool>,
}

/// A declared array output rectangle; dynamic arrays may spill further in Excel.
#[derive(Debug, Clone)]
pub(crate) struct ArrayFormula {
    pub(crate) area: (u32, u16, u32, u16),
    pub(crate) formula: String,
    pub(crate) dynamic: bool,
}

/// One worksheet warning to suppress over a validated, inclusive rectangle.
#[derive(Debug, Clone, Copy)]
pub(crate) struct IgnoredError {
    pub(crate) area: (u32, u16, u32, u16),
    pub(crate) kind: rust_xlsxwriter::IgnoreError,
}

/// One group of `row_groups` or `column_groups`: the zero-based first and last
/// row or column, and whether the group opens collapsed (its rows or columns
/// hidden). Validated at extract time: within Excel's grid, nested or apart
/// from the other groups of the option, and at most seven deep.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct OutlineGroup {
    pub(crate) first: u32,
    pub(crate) last: u32,
    pub(crate) collapsed: bool,
}

impl SheetView {
    /// True when `hidden` hides the sheet (`True` or `'very_hidden'`).
    pub(crate) fn is_hidden(&self) -> bool {
        matches!(
            self.hidden,
            Some(SheetVisibility::Hidden | SheetVisibility::VeryHidden)
        )
    }
}

/// A moment in UTC, to the second, inside Excel's date range (years 1900 to
/// 9999): the `created` key and the datetime custom values of `properties`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct UtcSecond {
    pub(crate) year: u16,
    pub(crate) month: u8,
    pub(crate) day: u8,
    pub(crate) hour: u8,
    pub(crate) minute: u8,
    pub(crate) second: u8,
}

/// The value of one custom document property, typed as the writer stores it:
/// `vt:lpwstr`, `vt:i4`, `vt:r8`, `vt:bool` and `vt:filetime`.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum CustomPropertyValue {
    Text(String),
    Int(i32),
    /// Finite, at most Excel's largest number in size; never `-0.0`.
    Real(f64),
    Bool(bool),
    DateTime(UtcSecond),
}

/// The document properties of the workbook: the `properties` option,
/// validated at extract time. `None` everywhere and no custom entry is "not set".
///
/// A workbook-level option like `defined_names`: applied once by
/// `convert::finish_workbook`, never per sheet.
#[derive(Debug, Default, Clone, PartialEq)]
pub(crate) struct DocumentProperties {
    pub(crate) title: Option<String>,
    pub(crate) subject: Option<String>,
    pub(crate) author: Option<String>,
    pub(crate) manager: Option<String>,
    pub(crate) company: Option<String>,
    pub(crate) category: Option<String>,
    pub(crate) keywords: Option<String>,
    pub(crate) comments: Option<String>,
    pub(crate) status: Option<String>,
    pub(crate) hyperlink_base: Option<String>,
    pub(crate) created: Option<UtcSecond>,
    /// In the caller's order, which is the order of `docProps/custom.xml`.
    pub(crate) custom: Vec<(String, CustomPropertyValue)>,
}

/// One range users may edit on a protected sheet: an entry of
/// `protection['unprotected_ranges']`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct UnprotectedRange {
    /// Zero-based (first_row, first_col, last_row, last_col).
    pub(crate) range: (u32, u16, u32, u16),
    /// The title Excel shows in Allow Edit Ranges; the writer's own default
    /// (`Range1`, `Range2`, ...) is filled in at extract time, so duplicate
    /// titles can be refused there.
    pub(crate) name: String,
    pub(crate) password: Option<String>,
}

/// Worksheet protection: the `protection` option, validated at extract time.
///
/// `on` is false for `protection=False` and for a dict with no key set, the
/// empty dict included; that switches a workbook-wide `protection` off for
/// one sheet, as `{}` does for `page_setup` and `sheet_view`. `True`, and any
/// dict with a key set, protects the sheet. The permission keys are `None`
/// when not given, which keeps the writer's default.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(crate) struct SheetProtection {
    pub(crate) on: bool,
    pub(crate) password: Option<String>,
    pub(crate) objects: Option<bool>,
    pub(crate) scenarios: Option<bool>,
    pub(crate) format_cells: Option<bool>,
    pub(crate) format_columns: Option<bool>,
    pub(crate) format_rows: Option<bool>,
    pub(crate) insert_columns: Option<bool>,
    pub(crate) insert_rows: Option<bool>,
    pub(crate) insert_hyperlinks: Option<bool>,
    pub(crate) delete_columns: Option<bool>,
    pub(crate) delete_rows: Option<bool>,
    pub(crate) select_locked_cells: Option<bool>,
    pub(crate) select_unlocked_cells: Option<bool>,
    pub(crate) sort: Option<bool>,
    pub(crate) autofilter: Option<bool>,
    pub(crate) pivot_tables: Option<bool>,
    pub(crate) unprotected_ranges: Vec<UnprotectedRange>,
}

/// The function of one total-row cell: Excel's eight `SUBTOTAL` choices, or a
/// formula of the caller's own.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum TotalFunction {
    Average,
    Count,
    CountNumbers,
    Max,
    Min,
    Sum,
    StdDev,
    Var,
    /// The formula as given, leading `=` included; checked at extract time.
    Custom(String),
}

/// What the total row shows under one column: a function or a label, never
/// both (the writer puts the label in the cell and leaves the table part
/// naming both for a custom function, without a word).
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(crate) struct TableColumnTotal {
    pub(crate) function: Option<TotalFunction>,
    pub(crate) label: Option<String>,
}

/// The Excel table of one frame: the `table_options` option, validated at
/// extract time. `None` everywhere and no column is "not set", which leaves
/// the table exactly as `table_style` writes it.
///
/// A frame-bound option: each frame on a sheet has its own table. Without a
/// table (no `table_style`, or `header=False`) a set `table_options` is refused
/// in `write_frame`; `constant_memory` skips it with the table.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(crate) struct TableOptions {
    pub(crate) total_row: Option<bool>,
    pub(crate) banded_rows: Option<bool>,
    pub(crate) banded_columns: Option<bool>,
    pub(crate) first_column: Option<bool>,
    pub(crate) last_column: Option<bool>,
    pub(crate) autofilter: Option<bool>,
    pub(crate) alt_text: Option<String>,
    pub(crate) alt_text_title: Option<String>,
    /// Column name or pattern -> its total, in the caller's order; the first
    /// key that matches a column decides it, as in `column_formats`.
    pub(crate) columns: IndexMap<String, TableColumnTotal>,
}

impl TableOptions {
    /// Whether the table gets a total row.
    pub(crate) fn has_total_row(&self) -> bool {
        self.total_row == Some(true)
    }

    /// Whether the table shows filter buttons; Excel's default is yes.
    pub(crate) fn has_filter_buttons(&self) -> bool {
        self.autofilter != Some(false)
    }
}

/// Type alias for conditional format configs: column/pattern -> list of format config dicts
pub(crate) type ConditionalFormatConfigs = IndexMap<String, Vec<HashMap<String, Py<PyAny>>>>;

/// Represents a single cell write operation with optional formatting
///
/// `format` is one format dict whichever way the caller spelled it: the
/// reusable `format` dict with the shorthand keys (`num_format`, `font_name`,
/// ...) merged over it, or the shorthand keys alone. It is parsed at apply time
/// by the same `parse_column_format` every other formatted option uses, so a
/// shorthand key is one entry in `extract_cells`' list and nothing else.
/// `context` names the option for that parser's errors, spelled the way the
/// caller wrote the key.
#[derive(Debug)]
pub(crate) struct CellWrite {
    pub(crate) row: u32,
    pub(crate) col: u16,
    /// `None` when the entry gives a format alone: the cell keeps its content.
    pub(crate) value: Option<Py<PyAny>>,
    /// String subclasses can compute a different display value on each call.
    /// A table header and its later cell write share the rendered text for that sheet.
    pub(crate) header_text: std::cell::RefCell<HashMap<String, Py<pyo3::types::PyString>>>,
    pub(crate) format: Option<HashMap<String, Py<PyAny>>>,
    pub(crate) context: String,
}

/// Whether `formula` holds an array constant such as `{1,2}`: a `{` outside a
/// `"..."` string literal and outside a `'...'` quoted sheet name. A doubled
/// quote inside either (`""`, `''`) closes and reopens it, which leaves the
/// scan in the same state. An unterminated quote makes the rest of the text
/// literal, so a brace after it is not counted; Excel refuses such a formula
/// for the missing quote anyway.
pub(crate) fn has_array_constant(formula: &str) -> bool {
    let mut open_quote: Option<char> = None;
    for c in formula.chars() {
        match open_quote {
            Some(q) if c == q => open_quote = None,
            Some(_) => {}
            None if c == '"' || c == '\'' => open_quote = Some(c),
            None if c == '{' => return true,
            None => {}
        }
    }
    false
}

/// Refuse an array constant in the formula of `key`, given to an option whose
/// formulas Excel evaluates outside a cell: `target` names that place ("a data
/// validation", "a conditional format"). Excel opens such a file only after
/// repairing it, wherever the constant stands (`=A2={1}`, `=OR(A2={1,2})`,
/// `=SUM({1,2})>A1`; measured in Excel for Mac, 2026-12-08), while the same
/// constant in a worksheet cell formula is fine.
pub(crate) fn reject_array_constant(
    context: &str,
    key: &str,
    formula: &str,
    target: &str,
) -> Result<(), String> {
    if has_array_constant(formula) {
        return Err(format!(
            "{context}: '{key}' formula {formula:?} holds an array constant ('{{...}}'); \
             Excel does not allow array constants in {target} formula"
        ));
    }
    Ok(())
}

/// Infallible variant of `PyAny::get_type().name()` returning "unknown" on failure.
/// Used for error-message construction where we must produce a String even if the
/// name lookup itself errors (e.g., during another exception's formatting).
pub(crate) fn pytype_name(v: &Bound<'_, PyAny>) -> String {
    v.get_type()
        .name()
        .map_or_else(|_| "unknown".to_string(), |n| n.to_string())
}

/// Extract an optional typed value from an already-extracted option entry.
///
/// `entry` is the result of `map.get(key)` (works for any `HashMap`/`IndexMap`
/// of `Py<PyAny>`). A missing key or an explicit Python `None` yields `Ok(None)`.
/// A present value of the wrong type yields `Err(on_err(bound))`, letting the
/// caller build a context-rich message (e.g. embedding `pytype_name(bound)`).
///
/// This is the single shared implementation behind [`extract_field`] and,
/// through it, every [`OptionMap`] typed accessor used by `apply/*` and
/// `parse/formats.rs`.
pub(crate) fn extract_opt<'py, T, F>(
    py: Python<'py>,
    entry: Option<&Py<PyAny>>,
    on_err: F,
) -> Result<Option<T>, String>
where
    T: for<'a> FromPyObject<'a, 'py>,
    F: FnOnce(&Bound<'py, PyAny>) -> String,
{
    let Some(obj) = entry else {
        return Ok(None);
    };
    let bound = obj.bind(py);
    if bound.is_none() {
        return Ok(None);
    }
    bound.extract::<T>().map(Some).map_err(|_| on_err(bound))
}

/// Extract an optional typed field, producing a uniform error message of the
/// form `"<context>: '<key>' must be <type_desc>, got <actual>"`.
///
/// Thin wrapper over [`extract_opt`] that centralizes the per-feature error
/// phrasing so call sites can't drift — some used to include the offending
/// type and some didn't. `context` is the already-formatted option locator
/// (e.g. `"charts['D2']"`). The sole caller is [`OptionMap::field`]; other
/// code should extract through an `OptionMap` instead of calling this
/// directly.
pub(crate) fn extract_field<'py, T>(
    py: Python<'py>,
    entry: Option<&Py<PyAny>>,
    context: &str,
    key: &str,
    type_desc: &str,
) -> Result<Option<T>, String>
where
    T: for<'a> FromPyObject<'a, 'py>,
{
    extract_opt(py, entry, |bound| {
        format!(
            "{}: '{}' must be {}, got {}",
            context,
            key,
            type_desc,
            pytype_name(bound)
        )
    })
}

/// A context-bound view over a raw `HashMap<String, Py<PyAny>>` option dict,
/// centralizing the "extract typed field, on wrong type produce a context-rich
/// error" pattern.
///
/// Before this existed, every blob-extracted feature (charts, sparklines,
/// validations, images/checkboxes/textboxes, conditional formats, format
/// dicts) hand-rolled its own near-identical family of `<feature>_string_field`
/// / `<feature>_bool_field` / ... free functions on top of [`extract_opt`],
/// each repeating the same "build the context string, call extract_opt, map
/// the error" boilerplate (~400 lines total across `apply/*` and
/// `parse/formats.rs`). `OptionMap` holds the context once and exposes typed
/// accessors, so a new call site is one line instead of a new wrapper
/// function. See `AGENTS.md` (the touchpoint checklist, touchpoint 4) for when
/// to reach for this vs. eager typed extraction at extract time.
pub(crate) struct OptionMap<'py, 'm> {
    py: Python<'py>,
    map: &'m HashMap<String, Py<PyAny>>,
    context: String,
}

impl<'py, 'm> OptionMap<'py, 'm> {
    /// Build a view over `map` whose errors are prefixed with `context`
    /// (e.g. `"charts['D2']"` or `"textboxes['B2']: font"`).
    pub(crate) fn new(
        py: Python<'py>,
        map: &'m HashMap<String, Py<PyAny>>,
        context: String,
    ) -> Self {
        Self { py, map, context }
    }

    /// The context string every error from this view is prefixed with.
    pub(crate) fn context(&self) -> &str {
        &self.context
    }

    /// The GIL token this view was built with, for call sites that need to
    /// hand off to a helper taking `Python<'py>` directly (e.g. a nested
    /// format-dict parser).
    pub(crate) fn py(&self) -> Python<'py> {
        self.py
    }

    /// Raw entry lookup, for call sites that need to hand-extract (e.g. a
    /// required field with bespoke wording, or a value that may be either a
    /// string or a number).
    pub(crate) fn get(&self, key: &str) -> Option<&'m Py<PyAny>> {
        self.map.get(key)
    }

    fn field<T>(&self, key: &str, type_desc: &str) -> Result<Option<T>, String>
    where
        T: for<'a> FromPyObject<'a, 'py>,
    {
        extract_field(self.py, self.map.get(key), &self.context, key, type_desc)
    }

    /// Extract an optional string field. Missing or `None` yields `Ok(None)`.
    pub(crate) fn string(&self, key: &str) -> Result<Option<String>, String> {
        self.field(key, "a string")
    }

    /// Extract an optional bool field. Missing or `None` yields `Ok(None)`.
    pub(crate) fn bool(&self, key: &str) -> Result<Option<bool>, String> {
        self.field(key, "a bool")
    }

    /// [`Self::field`] for a numeric field, with Python `bool` refused.
    ///
    /// `bool` is a subclass of `int` in Python, so `True` extracts as `1`/`1.0`
    /// and a width, offset or index given as `True` was silently taken as one
    /// unit — a wrong number rather than a rejected option. Only the numeric
    /// accessors screen it; [`Self::bool`] is untouched, so genuine flags
    /// (`bold`, `wrap_text`, `checked`) are unaffected.
    ///
    /// The message is the same shape [`extract_field`] produces, because
    /// `pytype_name` of `True` is `"bool"` — this branch exists to stop the
    /// extraction succeeding, not to word the failure differently.
    fn numeric_field<T>(&self, key: &str, type_desc: &str) -> Result<Option<T>, String>
    where
        T: for<'a> FromPyObject<'a, 'py>,
    {
        if let Some(obj) = self.map.get(key) {
            let bound = obj.bind(self.py);
            if bound.is_instance_of::<pyo3::types::PyBool>() {
                return Err(format!(
                    "{}: '{}' must be {}, got {}",
                    self.context,
                    key,
                    type_desc,
                    pytype_name(bound)
                ));
            }
        }
        self.field(key, type_desc)
    }

    /// Extract an optional f64 (number) field. Missing or `None` yields `Ok(None)`.
    /// A Python `bool` is refused (see [`Self::numeric_field`]).
    pub(crate) fn f64(&self, key: &str) -> Result<Option<f64>, String> {
        self.numeric_field(key, "a number")
    }

    /// [`Self::f64`], refusing NaN and infinity, which rust_xlsxwriter writes
    /// into the XML verbatim (`lineWeight="NaN"`).
    pub(crate) fn finite_f64(&self, key: &str) -> Result<Option<f64>, String> {
        let value = self.f64(key)?;
        if let Some(v) = value.filter(|v| !v.is_finite()) {
            return Err(format!(
                "{}: '{}' must be a finite number, got {}",
                self.context, key, v
            ));
        }
        Ok(value)
    }

    /// [`Self::finite_f64`], also refusing a negative value.
    ///
    /// rust_xlsxwriter writes a size or weight into the XML as given, so
    /// without this `font_size=-5` became `<sz val="-5"/>`. There is no upper
    /// bound, on the precedent `row_heights` set: Excel clamps an over-limit
    /// height on load without a repair prompt (measured, and pinned by
    /// `test_a_height_above_excels_maximum_is_accepted`), so refusing a large
    /// value would break callers for no defect.
    pub(crate) fn non_negative_f64(&self, key: &str) -> Result<Option<f64>, String> {
        let value = self.finite_f64(key)?;
        if let Some(v) = value.filter(|&v| v < 0.0) {
            return Err(format!(
                "{}: '{}' must not be negative, got {}",
                self.context, key, v
            ));
        }
        Ok(value)
    }

    /// Extract an optional i64 (integer) field. Missing or `None` yields `Ok(None)`.
    /// A Python `bool` is refused (see [`Self::numeric_field`]).
    pub(crate) fn i64(&self, key: &str) -> Result<Option<i64>, String> {
        self.numeric_field(key, "an integer")
    }

    /// Extract an optional u32 (non-negative integer) field.
    /// A Python `bool` is refused (see [`Self::numeric_field`]).
    pub(crate) fn u32(&self, key: &str) -> Result<Option<u32>, String> {
        self.numeric_field(key, "a non-negative integer")
    }

    /// Extract a required string field: missing/`None` is an error naming the key.
    pub(crate) fn required_string(&self, key: &str) -> Result<String, String> {
        self.string(key)?
            .ok_or_else(|| format!("{}: missing '{}' key", self.context, key))
    }

    /// Extract a required finite f64: missing/`None` is an error naming the key.
    pub(crate) fn required_finite_f64(&self, key: &str) -> Result<f64, String> {
        self.finite_f64(key)?
            .ok_or_else(|| format!("{}: missing '{}' key", self.context, key))
    }

    /// Extract a nested sequence, treating a missing key or None as absent.
    pub(crate) fn list(&self, key: &str) -> Result<Option<Vec<Bound<'py, PyAny>>>, String> {
        let Some(value) = self.get(key) else {
            return Ok(None);
        };
        let value = value.bind(self.py);
        if value.is_none() {
            return Ok(None);
        }
        let list = sequence_as_list(value)
            .map_err(|e| format!("{}: '{}': {}", self.context, key, e))?
            .ok_or_else(|| {
                format!(
                    "{}: '{}' must be a list, got {}",
                    self.context,
                    key,
                    pytype_name(value)
                )
            })?;
        Ok(Some(list.iter().collect()))
    }

    /// Extract an optional nested-dict field into a plain `HashMap`. Missing
    /// or `None` yields `Ok(None)`; a present non-dict value is a context-rich
    /// error naming the key and the received type.
    pub(crate) fn dict(&self, key: &str) -> Result<Option<HashMap<String, Py<PyAny>>>, String> {
        let Some(obj) = self.map.get(key) else {
            return Ok(None);
        };
        let bound = obj.bind(self.py);
        if bound.is_none() {
            return Ok(None);
        }
        let inner = bound.cast::<pyo3::types::PyDict>().map_err(|_| {
            format!(
                "{}: '{}' must be a dict, got {}",
                self.context,
                key,
                pytype_name(bound)
            )
        })?;
        pydict_to_hashmap_str(inner, &format!("{}: '{}'", self.context, key)).map(Some)
    }

    /// Reject any key not in `allowed`, using this view's context and no
    /// qualifier (see [`reject_unknown_keys`]).
    pub(crate) fn reject_unknown(&self, allowed: &[&str]) -> Result<(), String> {
        reject_unknown_keys(
            self.map.keys().map(String::as_str),
            &self.context,
            None,
            allowed,
        )
    }

    /// Reject any key not in `allowed`, using this view's context and
    /// `qualifier` (e.g. a resolved conditional-format type) to narrow the
    /// "Valid for `<qualifier>`" listing (see [`reject_unknown_keys`]).
    pub(crate) fn reject_unknown_for(
        &self,
        qualifier: &str,
        allowed: &[&str],
    ) -> Result<(), String> {
        reject_unknown_keys(
            self.map.keys().map(String::as_str),
            &self.context,
            Some(qualifier),
            allowed,
        )
    }
}

/// Reject the first key not in `allowed`, producing a context-rich error that
/// names the feature/ref and lists valid keys.
///
/// Single source of truth for the "unknown option" phrasing used across
/// `extract.rs` (comments/checkboxes/cells dict forms) and, via
/// [`OptionMap::reject_unknown`]/[`OptionMap::reject_unknown_for`], every
/// blob-extracted `apply/*` feature (charts, sparklines, validations,
/// images/checkboxes/textboxes, conditional formats) and `parse/formats.rs`.
/// `qualifier`, when present, names the more specific thing `allowed` applies
/// to (e.g. a conditional format type) and is rendered as "Valid for
/// `<qualifier>`"; when `None` it renders as plain "Valid".
///
/// Pure string-key logic (no PyO3 types) so it is unit-testable without a
/// Python interpreter (this crate's `cargo test` does not embed one); callers
/// that start from a `PyDict` extract the key strings first and delegate the
/// actual policy here.
pub(crate) fn reject_unknown_keys<'a, I: IntoIterator<Item = &'a str>>(
    keys: I,
    context: &str,
    qualifier: Option<&str>,
    allowed: &[&str],
) -> Result<(), String> {
    for key in keys {
        if !allowed.contains(&key) {
            let valid_label = match qualifier {
                Some(q) => format!("Valid for {}", q),
                None => "Valid".to_string(),
            };
            return Err(format!(
                "{}: unknown option '{}'. {}: {}",
                context,
                key,
                valid_label,
                allowed.join(", ")
            ));
        }
    }
    Ok(())
}

/// Convert a Python dict to a Rust `HashMap<String, Py<PyAny>>`.
///
/// Lives in the lowest layer so both `extract` (Python→Rust) and `apply`
/// (which re-reads nested option dicts at write time) can use it without
/// `apply` depending back up on `extract`.
/// `context` names the option being read (`"header_format"`,
/// `"charts['D2']"`), and is required rather than optional because this is the
/// shared inner loop for *every* nested option dict: without it a wrong key type
/// produces a message that says a dict key was bad but not which option's, which
/// is nearly useless on a call passing a dozen options.
pub(crate) fn pydict_to_hashmap(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
) -> PyResult<HashMap<String, Py<PyAny>>> {
    // Classified rather than a bare `extract()?`: a non-string key here was the
    // single most reachable way to escape the public exception hierarchy before
    // 0.19.1.
    pydict_to_hashmap_str(dict, context).map_err(crate::errors::configuration_type)
}

/// A `dict` as it is, or any other `collections.abc.Mapping` copied into one.
///
/// `None` means the value is not a mapping at all, which the caller reports
/// with its own message. The dict-valued options are annotated `Mapping`
/// because `dict` is invariant in its value type: a caller's `dict[str, str]`
/// is refused by a type checker for a parameter declared
/// `dict[str, str | int | ...]`. An annotation may not promise more than the
/// function takes, so a `types.MappingProxyType` or a `collections.UserDict`
/// has to work here too. The copy keeps the mapping's iteration order, which
/// feeds the generated XML.
pub(crate) fn mapping_as_dict<'py>(
    value: &Bound<'py, PyAny>,
) -> PyResult<Option<Bound<'py, pyo3::types::PyDict>>> {
    if let Ok(dict) = value.cast::<pyo3::types::PyDict>() {
        return Ok(Some(dict.clone()));
    }
    let Ok(mapping) = value.cast::<pyo3::types::PyMapping>() else {
        return Ok(None);
    };
    let dict = pyo3::types::PyDict::new(value.py());
    dict.update(mapping)?;
    Ok(Some(dict))
}

/// A `list` as it is, or any other `collections.abc.Sequence` copied into one.
///
/// The counterpart of [`mapping_as_dict`] for the list-valued options, which
/// are annotated `Sequence` for the same reason: `list` is invariant, so a
/// caller's `list[tuple[str, str]]` is refused for a parameter declared
/// `list[tuple[str, str] | tuple[str, str, str]]`. `None` means the value is
/// not a sequence. A `str` and a `bytes` are sequences to Python and are
/// refused here: `rich_text={"A1": "plain"}` would otherwise be read as five
/// one-character segments.
pub(crate) fn sequence_as_list<'py>(
    value: &Bound<'py, PyAny>,
) -> PyResult<Option<Bound<'py, pyo3::types::PyList>>> {
    if let Ok(list) = value.cast::<pyo3::types::PyList>() {
        return Ok(Some(list.clone()));
    }
    if value.is_instance_of::<pyo3::types::PyString>()
        || value.is_instance_of::<pyo3::types::PyBytes>()
        || value.cast::<pyo3::types::PySequence>().is_err()
    {
        return Ok(None);
    }
    let list = pyo3::types::PyList::empty(value.py());
    for item in value.try_iter()? {
        list.append(item?)?;
    }
    Ok(Some(list))
}

/// `String`-currency form of [`pydict_to_hashmap`], for the apply layer.
///
/// Apply-time code re-reads nested option dicts and returns `Result<_, String>`,
/// so it cannot take the `PyResult` form: flattening that `PyErr` with
/// `to_string()` renders it as `"<class>: <message>"` and the class name ends up
/// embedded in the message text the boundary then re-raises. The message itself
/// lives here once, so both currencies word it identically.
///
/// The two forms do not reach Python as the same class: a `String` from the
/// apply layer is a `ConfigurationError`, not the `ConfigurationTypeError` the
/// `PyResult` form raises for the same mistake at extract time. Changing that
/// changes the builtin base an existing `except` clause sees, which
/// `docs/stability.md` makes a 2.0.0 event, so the classes stay as they are
/// until then.
pub(crate) fn pydict_to_hashmap_str(
    dict: &Bound<'_, pyo3::types::PyDict>,
    context: &str,
) -> Result<HashMap<String, Py<PyAny>>, String> {
    let mut map = HashMap::new();
    for (k, v) in dict.iter() {
        let key: String = k.extract().map_err(|_| {
            format!(
                "{}: option dict keys must be strings, got {}",
                context,
                pytype_name(&k)
            )
        })?;
        map.insert(key, v.unbind());
    }
    Ok(map)
}

/// Detect whether a Python object is a Polars or Pandas DataFrame.
/// Returns true for Polars, false for Pandas.
/// Errors if the object is neither.
/// Look up `<module>.DataFrame`, but only for a module that is *already*
/// imported.
///
/// Consulting `sys.modules` rather than importing matters twice over: it keeps
/// a pandas-only caller from paying to import polars (and vice versa), and it
/// means this can never be what drags an optional dependency into the process.
/// If the caller is holding a polars DataFrame, polars is imported by
/// definition — so nothing reachable is missed.
fn imported_dataframe_class<'py>(py: Python<'py>, module_name: &str) -> Option<Bound<'py, PyAny>> {
    let modules = py.import("sys").ok()?.getattr("modules").ok()?;
    let module = modules.get_item(module_name).ok()?;
    module.getattr("DataFrame").ok()
}

pub(crate) fn is_polars_dataframe(df: &Bound<'_, PyAny>) -> Result<bool, String> {
    // `isinstance` against the real classes, so subclasses are accepted —
    // geopandas' GeoDataFrame, and anyone's `class MyFrame(pd.DataFrame)`.
    // Matching on the `__module__` prefix instead used to reject every one of
    // them (a subclass defined in a script reports `__main__`). This keeps the
    // property that motivated the prefix check: identification is by type, not
    // by probing for attributes, so a duck-typed object that merely happens to
    // have `.columns`/`.schema` (a Pydantic model, say) is still not mistaken
    // for a DataFrame.
    let py = df.py();
    for (module_name, is_polars) in [("polars", true), ("pandas", false)] {
        if let Some(class) = imported_dataframe_class(py, module_name) {
            if df.is_instance(&class).unwrap_or(false) {
                return Ok(is_polars);
            }
        }
    }

    let module = df
        .get_type()
        .getattr("__module__")
        .and_then(|m| m.extract::<String>())
        .unwrap_or_else(|_| String::new());
    let qualified = if module.is_empty() {
        pytype_name(df)
    } else {
        format!("{}.{}", module, pytype_name(df))
    };
    Err(format!(
        "Unsupported DataFrame type: {}. Expected a pandas or polars DataFrame \
         (subclasses are accepted).",
        qualified
    ))
}

/// Extract column names from a DataFrame (Polars or Pandas).
pub(crate) fn extract_columns(
    df: &Bound<'_, PyAny>,
    is_polars: bool,
) -> Result<Vec<String>, String> {
    if is_polars {
        let cols = df
            .getattr("columns")
            .map_err(|e| format!("Failed to access DataFrame columns: {}", e))?;
        cols.extract().map_err(|e: pyo3::PyErr| e.to_string())
    } else {
        let cols = df
            .getattr("columns")
            .map_err(|e| format!("Failed to access DataFrame columns: {}", e))?;
        let col_list = cols
            .call_method0("tolist")
            .map_err(|e| format!("Failed to list DataFrame columns: {}", e))?;
        let py_list = col_list
            .cast::<pyo3::types::PyList>()
            .map_err(|e| e.to_string())?;
        py_list
            .iter()
            .map(|col| col.str().map(|s| s.to_string()).map_err(|e| e.to_string()))
            .collect()
    }
}

/// Per-sheet configuration options (all optional, defaults to global settings)
#[derive(Debug, Default)]
pub(crate) struct SheetConfig {
    pub(crate) header: Option<bool>,
    pub(crate) autofit: Option<bool>,
    pub(crate) table_style: Option<Option<String>>, // None = use default, Some(None) = explicitly no style
    pub(crate) freeze_panes: Option<FreezePanes>,
    pub(crate) autofilter: Option<bool>,
    pub(crate) tab_color: Option<Option<u32>>, // None = use default, Some(None) = explicitly no colour
    pub(crate) startrow: Option<u32>,
    pub(crate) column_widths: Option<HashMap<String, f64>>, // Keys: "0", "1", "_all" for global cap
    pub(crate) table_name: Option<String>,
    pub(crate) header_format: Option<HashMap<String, Py<PyAny>>>,
    pub(crate) row_heights: Option<HashMap<u32, f64>>,
    pub(crate) column_formats: Option<IndexMap<String, HashMap<String, Py<PyAny>>>>, // Pattern -> format dict (ordered)
    pub(crate) conditional_formats: Option<ConditionalFormatConfigs>, // Column/pattern -> list of conditional format configs
    pub(crate) formula_columns: Option<IndexMap<String, String>>, // Column name -> formula template (ordered)
    pub(crate) merged_ranges: Option<Vec<MergedRange>>,           // (range, text, format)
    pub(crate) hyperlinks: Option<Vec<Hyperlink>>, // (cell, url, optional display_text)
    // The following feature maps use `IndexMap` (not `HashMap`) so their
    // iteration order follows Python dict insertion order — a `HashMap`'s
    // random iteration order would make generated workbooks non-reproducible
    // byte-for-byte across runs (the XML parts list objects in insertion
    // order).
    pub(crate) comments: Option<IndexMap<String, Comment>>, // cell_ref -> (text, author)
    pub(crate) validations: Option<IndexMap<String, ValidationConfig>>, // column name/pattern -> validation config
    pub(crate) rich_text: Option<IndexMap<String, Vec<RichTextSegment>>>, // cell_ref -> segments
    pub(crate) images: Option<IndexMap<String, ImageConfig>>,
    pub(crate) checkboxes: Option<IndexMap<String, CheckboxConfig>>,
    pub(crate) textboxes: Option<IndexMap<String, TextboxConfig>>,
    pub(crate) charts: Option<IndexMap<String, ChartConfig>>, // cell_ref -> chart options
    pub(crate) sparklines: Option<IndexMap<String, SparklineConfig>>, // location ref -> sparkline options
    pub(crate) pivot_tables: Option<IndexMap<String, PivotTableConfig>>, // location -> pivot table over this frame
    pub(crate) cells: Option<Vec<CellWrite>>,
    pub(crate) page_setup: Option<PageSetup>,
    pub(crate) sheet_view: Option<SheetView>,
    pub(crate) protection: Option<SheetProtection>,
    pub(crate) table_options: Option<TableOptions>,
    pub(crate) row_groups: Option<Vec<OutlineGroup>>,
    pub(crate) column_groups: Option<Vec<OutlineGroup>>,
    pub(crate) array_formulas: Option<IndexMap<String, ArrayFormula>>,
    pub(crate) ignore_errors: Option<IndexMap<String, IgnoredError>>,
    pub(crate) header_formats: Option<IndexMap<String, HashMap<String, Py<PyAny>>>>, // Pattern -> header format dict (ordered)
}

/// Where a sheet's panes are frozen.
///
/// `Header` is `freeze_panes=True`: the row below the header, which follows
/// `startrow` and does nothing on a sheet written without a header. `At` is
/// the `(row, col)` form, the top-left cell of the scrolling area, taken as
/// given whether or not there is a header.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum FreezePanes {
    #[default]
    Off,
    Header,
    At(u32, u16),
}

impl FreezePanes {
    /// The cell handed to `Worksheet::set_freeze_panes`, or `None` when nothing
    /// is frozen. `(0, 0)` is handed over as given, and the writer freezes
    /// nothing for it.
    pub(crate) fn cell(self, include_header: bool, startrow: u32) -> Option<(u32, u16)> {
        match self {
            FreezePanes::Off => None,
            // Follows `startrow`; nothing to freeze below when no header is written.
            FreezePanes::Header => include_header.then_some((startrow + 1, 0)),
            FreezePanes::At(row, col) => Some((row, col)),
        }
    }
}

/// Scalar configuration for writing a single sheet.
/// Groups the simple config fields to reduce parameter counts in `write_frame`
/// and the feature steps that follow it.
pub(crate) struct WriteConfig<'a> {
    pub(crate) include_header: bool,
    pub(crate) autofit: bool,
    pub(crate) table_style: Option<&'a str>,
    pub(crate) freeze_panes: FreezePanes,
    /// Filter buttons on the header row of a plain range (no table).
    pub(crate) autofilter: bool,
    /// Sheet tab colour as `0xRRGGBB`.
    pub(crate) tab_color: Option<u32>,
    /// Zero-based sheet row of the header (or of the first data row without one).
    pub(crate) startrow: u32,
    pub(crate) table_name: Option<&'a str>,
    pub(crate) row_heights: Option<&'a HashMap<u32, f64>>,
    pub(crate) constant_memory: bool,
    /// The frame's `table_options` is `dfs_to_xlsx`'s workbook-wide keyword,
    /// not its sheet's own: a refusal then names the switch for one sheet.
    pub(crate) table_options_from_keyword: bool,
}

/// Minimal "is this collection empty" trait so `present_complex_options` can
/// distinguish "present but empty" from "present with content". Per the
/// per-sheet empty-dict/list override (see `extract_dict_field!` /
/// `extract_list_field!` in `extract.rs`), an explicitly-passed empty dict or
/// list is a deliberate "off switch" that shadows a global default with
/// `Some(empty)` rather than `None`. Left unfiltered, that would make the
/// `constant_memory` skip warning fire for an option that does nothing
/// anyway. Implemented for every collection type used by a complex field
/// below (`HashMap`, `IndexMap`, `Vec`).
pub(crate) trait ComplexOptionValue {
    /// True if this option's value has no entries and thus has nothing to apply.
    fn is_empty_value(&self) -> bool;
}

impl<K, V> ComplexOptionValue for HashMap<K, V> {
    fn is_empty_value(&self) -> bool {
        self.is_empty()
    }
}

impl<K, V> ComplexOptionValue for IndexMap<K, V> {
    fn is_empty_value(&self) -> bool {
        self.is_empty()
    }
}

impl<T> ComplexOptionValue for Vec<T> {
    fn is_empty_value(&self) -> bool {
        self.is_empty()
    }
}

/// A `page_setup` with no key set, the empty dict included, sets nothing.
impl ComplexOptionValue for PageSetup {
    fn is_empty_value(&self) -> bool {
        *self == PageSetup::default()
    }
}

/// A `sheet_view` with no key set, the empty dict included, sets nothing.
impl ComplexOptionValue for SheetView {
    fn is_empty_value(&self) -> bool {
        *self == SheetView::default()
    }
}

/// `protection=False` and a `protection` dict with no key set protect nothing.
impl ComplexOptionValue for SheetProtection {
    fn is_empty_value(&self) -> bool {
        !self.on
    }
}

/// A `table_options` with no key set, the empty dict included, sets nothing.
impl ComplexOptionValue for TableOptions {
    fn is_empty_value(&self) -> bool {
        *self == TableOptions::default()
    }
}

/// Define the complex (feature) write-option fields in one place and generate
/// every structure that has to stay in lockstep with them:
///
/// - `ExtractedOptions` — owned `Option<T>` per field (global defaults).
/// - `EffectiveOpts<'a>` — borrowed `Option<&'a T>` per field (resolved, no clone of `Py<PyAny>`).
/// - `ExtractedOptions::as_effective` — single-sheet: borrow every field.
/// - `SheetConfig::merge_with` — multi-sheet: per-sheet value, else global fallback.
/// - `EffectiveOpts::present_complex_options` — names of the present fields,
///   so the `constant_memory` skip warning is derived, not hand-maintained.
///
/// Adding a feature option is now one line here (plus the matching field on the
/// hand-written `SheetConfig`, which `merge_with` references — a missing field
/// is a compile error, never a silent drift).
macro_rules! define_options {
    ($( $field:ident : $ty:ty ),+ $(,)?) => {
        /// Extracted and validated write options from Python parameters.
        /// Generated by `define_options!`.
        #[derive(Debug, Default)]
        pub(crate) struct ExtractedOptions {
            $( pub(crate) $field: Option<$ty>, )+
        }

        /// Resolved effective options for writing a single sheet (references
        /// only, avoids cloning `Py<PyAny>`). Generated by `define_options!`.
        pub(crate) struct EffectiveOpts<'a> {
            $( pub(crate) $field: Option<&'a $ty>, )+
        }

        impl ExtractedOptions {
            /// Create `EffectiveOpts` from this `ExtractedOptions` (all fields as references).
            pub(crate) fn as_effective(&self) -> EffectiveOpts<'_> {
                EffectiveOpts {
                    $( $field: self.$field.as_ref(), )+
                }
            }
        }

        impl SheetConfig {
            /// Merge per-sheet options with global defaults, returning `EffectiveOpts`.
            /// Per-sheet values take priority; global defaults are the fallback.
            pub(crate) fn merge_with<'a>(
                &'a self,
                global: &'a ExtractedOptions,
            ) -> EffectiveOpts<'a> {
                EffectiveOpts {
                    $( $field: self.$field.as_ref().or(global.$field.as_ref()), )+
                }
            }
        }

        impl EffectiveOpts<'_> {
            /// Every complex feature-option field name, in declaration order.
            /// Generated with the fields so it can never drift from the set;
            /// used by the `constant_memory` classification guard test to force
            /// a deliberate safe-vs-skipped decision when a field is added.
            /// Test-only: the runtime path uses `present_complex_options`.
            #[cfg(test)]
            pub(crate) const COMPLEX_OPTION_NAMES: &'static [&'static str] =
                &[$( stringify!($field) ),+];

            /// Names of the complex feature options currently present (`Some`)
            /// AND non-empty, in field-declaration order. An explicitly-passed
            /// empty dict/list is a deliberate no-op "off switch" (see
            /// `ComplexOptionValue`), so it is excluded here — it has nothing
            /// for `constant_memory` to skip. Generated alongside the fields so
            /// it can never drift from the set — used to derive the
            /// `constant_memory` skip warning.
            pub(crate) fn present_complex_options(&self) -> Vec<&'static str> {
                let mut present = Vec::new();
                $( if self.$field.is_some_and(|v| !v.is_empty_value()) { present.push(stringify!($field)); } )+
                present
            }
        }
    };
}

define_options! {
    column_widths: HashMap<String, f64>,
    header_format: HashMap<String, Py<PyAny>>,
    column_formats: IndexMap<String, HashMap<String, Py<PyAny>>>,
    conditional_formats: ConditionalFormatConfigs,
    formula_columns: IndexMap<String, String>,
    merged_ranges: Vec<MergedRange>,
    hyperlinks: Vec<Hyperlink>,
    comments: IndexMap<String, Comment>,
    validations: IndexMap<String, ValidationConfig>,
    rich_text: IndexMap<String, Vec<RichTextSegment>>,
    images: IndexMap<String, ImageConfig>,
    checkboxes: IndexMap<String, CheckboxConfig>,
    textboxes: IndexMap<String, TextboxConfig>,
    charts: IndexMap<String, ChartConfig>,
    sparklines: IndexMap<String, SparklineConfig>,
    pivot_tables: IndexMap<String, PivotTableConfig>,
    cells: Vec<CellWrite>,
    page_setup: PageSetup,
    sheet_view: SheetView,
    protection: SheetProtection,
    table_options: TableOptions,
    row_groups: Vec<OutlineGroup>,
    column_groups: Vec<OutlineGroup>,
    array_formulas: IndexMap<String, ArrayFormula>,
    ignore_errors: IndexMap<String, IgnoredError>,
    header_formats: IndexMap<String, HashMap<String, Py<PyAny>>>,
}

/// The complex options addressed by an absolute cell reference. On a sheet that
/// holds several frames they belong to the entry that names them and are not
/// inherited from the workbook-wide keyword by a second or later frame, or an
/// image given once would be inserted once per frame.
#[cfg(test)]
pub(crate) const CELL_ADDRESSED_OPTIONS: &[&str] = &[
    "merged_ranges",
    "hyperlinks",
    "comments",
    "rich_text",
    "images",
    "checkboxes",
    "textboxes",
    "charts",
    "sparklines",
    "pivot_tables",
    "array_formulas",
    "cells",
];

/// The complex options bound to a frame's own columns and rows. Every frame on
/// a sheet takes its own, or the workbook-wide default.
#[cfg(test)]
pub(crate) const FRAME_BOUND_OPTIONS: &[&str] = &[
    "header_format",
    "header_formats",
    "column_formats",
    "conditional_formats",
    "formula_columns",
    "validations",
    "table_options",
];

/// The complex options that describe a whole sheet. The first entry for a sheet
/// decides them.
#[cfg(test)]
pub(crate) const WHOLE_SHEET_OPTIONS: &[&str] = &[
    "column_widths",
    "page_setup",
    "sheet_view",
    "protection",
    "row_groups",
    "column_groups",
    "ignore_errors",
];

impl<'a> EffectiveOpts<'a> {
    /// Whether a `cells` entry gives a format without a value.
    pub(crate) fn formats_without_value(&self) -> bool {
        self.cells
            .is_some_and(|cells| cells.iter().any(|cell| cell.value.is_none()))
    }

    /// The options of a second or later frame on a sheet.
    ///
    /// The frame-bound options stay as merged. The cell-addressed ones are
    /// reduced to what this entry's own options dict gives, so that a
    /// workbook-wide `cells` or `images` is applied once per sheet, with the
    /// first entry. `column_widths` is the sheet's, decided by the first entry;
    /// the frame needs it only to know whether to estimate its widths.
    /// `page_setup`, `sheet_view`, `protection`, `row_groups`,
    /// `column_groups` and `ignore_errors` stay as merged: only the first entry's is applied, by
    /// `start_sheet` or `finish_sheet`, and a later entry that sets one is
    /// refused.
    ///
    /// Every field is listed in exactly one of `CELL_ADDRESSED_OPTIONS`,
    /// `FRAME_BOUND_OPTIONS` and `WHOLE_SHEET_OPTIONS`, which a test enforces,
    /// so a new option cannot be added without deciding this.
    pub(crate) fn for_later_frame(
        mut self,
        own: &'a SheetConfig,
        sheet_column_widths: Option<&'a HashMap<String, f64>>,
    ) -> Self {
        self.merged_ranges = own.merged_ranges.as_ref();
        self.hyperlinks = own.hyperlinks.as_ref();
        self.comments = own.comments.as_ref();
        self.rich_text = own.rich_text.as_ref();
        self.images = own.images.as_ref();
        self.checkboxes = own.checkboxes.as_ref();
        self.textboxes = own.textboxes.as_ref();
        self.charts = own.charts.as_ref();
        self.sparklines = own.sparklines.as_ref();
        self.pivot_tables = own.pivot_tables.as_ref();
        self.array_formulas = own.array_formulas.as_ref();
        self.cells = own.cells.as_ref();
        self.column_widths = sheet_column_widths;
        self
    }
}

#[cfg(test)]
mod several_frames_classification_tests {
    use super::{EffectiveOpts, CELL_ADDRESSED_OPTIONS, FRAME_BOUND_OPTIONS, WHOLE_SHEET_OPTIONS};

    /// Every complex option is cell-addressed, frame-bound or whole-sheet, and
    /// only one of the three. `for_later_frame` lists the fields by hand, so a
    /// field added to `define_options!` fails here until it is classified.
    #[test]
    fn every_complex_option_is_classified_for_several_frames() {
        for &name in EffectiveOpts::COMPLEX_OPTION_NAMES {
            let places = [
                CELL_ADDRESSED_OPTIONS.contains(&name),
                FRAME_BOUND_OPTIONS.contains(&name),
                WHOLE_SHEET_OPTIONS.contains(&name),
            ];
            assert_eq!(
                places.iter().filter(|&&p| p).count(),
                1,
                "complex option '{}' must be in exactly one of CELL_ADDRESSED_OPTIONS, \
                 FRAME_BOUND_OPTIONS and WHOLE_SHEET_OPTIONS, and `for_later_frame` must \
                 treat it accordingly",
                name
            );
        }
        assert_eq!(
            EffectiveOpts::COMPLEX_OPTION_NAMES.len(),
            CELL_ADDRESSED_OPTIONS.len() + FRAME_BOUND_OPTIONS.len() + WHOLE_SHEET_OPTIONS.len(),
            "a classification list names an option that does not exist"
        );
    }
}

#[cfg(test)]
mod complex_option_presence_tests {
    use super::{ExtractedOptions, SheetConfig};
    use std::collections::HashMap;

    /// An explicitly-passed empty per-sheet dict/list must shadow ("turn off")
    /// a non-empty global default rather than being dropped and falling back
    /// to it. `column_widths` (`HashMap<String, f64>`) needs no PyO3 types, so
    /// it stands in for every complex option's `merge_with` behavior.
    #[test]
    fn empty_per_sheet_value_overrides_non_empty_global_after_merge() {
        let mut global = ExtractedOptions::default();
        let mut global_widths = HashMap::new();
        global_widths.insert("0".to_string(), 20.0);
        global.column_widths = Some(global_widths);

        let sheet = SheetConfig {
            column_widths: Some(HashMap::new()),
            ..Default::default()
        };

        let effective = sheet.merge_with(&global);
        let widths = effective.column_widths.expect(
            "explicit empty per-sheet dict must merge to Some(empty), not fall back to global",
        );
        assert!(
            widths.is_empty(),
            "per-sheet empty dict must win over the non-empty global default"
        );
    }

    /// A present-but-empty complex option is a no-op "off switch" and must not
    /// trigger the `constant_memory` skip warning for a feature that does
    /// nothing anyway.
    #[test]
    fn present_complex_options_excludes_empty_collections() {
        let opts = ExtractedOptions {
            column_widths: Some(HashMap::new()),
            ..Default::default()
        };
        let effective = opts.as_effective();
        assert!(
            !effective
                .present_complex_options()
                .contains(&"column_widths"),
            "an explicitly-empty column_widths dict has nothing to apply and \
             should not appear as 'present' for the constant_memory warning"
        );

        let mut opts_non_empty = ExtractedOptions::default();
        let mut widths = HashMap::new();
        widths.insert("0".to_string(), 10.0);
        opts_non_empty.column_widths = Some(widths);
        let effective_non_empty = opts_non_empty.as_effective();
        assert!(
            effective_non_empty
                .present_complex_options()
                .contains(&"column_widths"),
            "a non-empty column_widths dict must still be reported as present"
        );
    }

    /// When a sheet does not mention the option at all, the global default
    /// still applies (merge_with's ordinary fallback path is unaffected by
    /// the empty-dict "off switch" behavior above, which only changes
    /// behavior for an explicitly-present value). Moved here from
    /// `extract.rs`'s former `sheet_config_merge_tests` module, which
    /// duplicated `merge_with` coverage that belongs with its owner.
    #[test]
    fn absent_per_sheet_column_widths_falls_back_to_global() {
        let mut global = ExtractedOptions::default();
        let mut global_widths = HashMap::new();
        global_widths.insert("0".to_string(), 20.0);
        global.column_widths = Some(global_widths);

        let sheet = SheetConfig::default();
        let effective = sheet.merge_with(&global);
        let widths = effective
            .column_widths
            .expect("no per-sheet value present, global default should apply");
        assert_eq!(widths.get("0"), Some(&20.0));
    }
}

#[cfg(test)]
mod reject_unknown_keys_tests {
    use super::reject_unknown_keys;

    /// comments['<ref>'] dict form only accepts 'text' and 'author'; a typo'd
    /// key must be named in the error alongside the valid keys.
    #[test]
    fn comments_dict_rejects_typo_key() {
        let keys = ["text", "auhtor"];
        let err =
            reject_unknown_keys(keys, "comments['A1']", None, &["text", "author"]).unwrap_err();
        assert!(err.contains("unknown option 'auhtor'"), "{}", err);
        assert!(err.contains("Valid: text, author"), "{}", err);
    }

    /// checkboxes['<ref>'] dict form only accepts 'checked' and 'format'.
    #[test]
    fn checkboxes_dict_rejects_typo_key() {
        let keys = ["checked", "fromat"];
        let err = reject_unknown_keys(keys, "checkboxes['A1']", None, &["checked", "format"])
            .unwrap_err();
        assert!(err.contains("unknown option 'fromat'"), "{}", err);
        assert!(err.contains("Valid: checked, format"), "{}", err);
    }

    /// cells['<ref>'] dict form: a stray key like 'bold' (which belongs in a
    /// format dict elsewhere, not here) must be rejected, not silently dropped.
    #[test]
    fn cells_dict_rejects_stray_bold_key() {
        let keys = ["value", "bold"];
        let allowed = &[
            "value",
            "num_format",
            "align_horizontal",
            "align_vertical",
            "wrap_text",
        ];
        let err = reject_unknown_keys(keys, "cells['A1']", None, allowed).unwrap_err();
        assert!(err.contains("unknown option 'bold'"), "{}", err);
        assert!(
            err.contains("Valid: value, num_format, align_horizontal, align_vertical, wrap_text"),
            "{}",
            err
        );
    }

    #[test]
    fn accepts_all_valid_keys() {
        let keys = ["value", "num_format"];
        let allowed = &[
            "value",
            "num_format",
            "align_horizontal",
            "align_vertical",
            "wrap_text",
        ];
        assert!(reject_unknown_keys(keys, "cells['A1']", None, allowed).is_ok());
    }

    /// A typo'd key (e.g. "min_colour" instead of "min_color") must be
    /// rejected by name, with the valid keys listed for the resolved
    /// conditional-format type via `qualifier`.
    #[test]
    fn qualifier_is_included_when_present() {
        let keys = ["type", "min_colour"];
        let err = reject_unknown_keys(
            keys,
            "conditional_formats['A:A']",
            Some("2_color_scale"),
            &["type", "min_color", "max_color"],
        )
        .unwrap_err();
        assert!(
            err.contains("unknown option 'min_colour'"),
            "error should name the bad key: {}",
            err
        );
        assert!(
            err.contains("Valid for 2_color_scale: type, min_color, max_color"),
            "error should list the valid keys under the qualifier: {}",
            err
        );
        assert!(
            err.contains("conditional_formats['A:A']"),
            "error should include the range: {}",
            err
        );
    }
}

#[cfg(test)]
mod array_constant_tests {
    use super::has_array_constant;

    /// A brace outside literals is an array constant, wherever it stands.
    #[test]
    fn finds_a_constant_anywhere_outside_literals() {
        for formula in [
            "=A2={1}",
            "=OR(A2={1,2})",
            "=SUM({1,2})>A1",
            "={1}",
            "=\"a\"&{1}",
            "='s'!A1={1}",
            "=\"a\"\"b\"={1}",
            "='it''s'!A1={1}",
        ] {
            assert!(has_array_constant(formula), "{formula}");
        }
    }

    /// Braces inside a string literal or a quoted sheet name are text.
    #[test]
    fn ignores_braces_inside_literals() {
        for formula in [
            "=A2>0",
            "=A2=\"a{b\"",
            "=A2=\"}{\"",
            "='my{sheet'!A1",
            "=\"a\"\"{\"\"b\"=A1",
            "='it''s{'!A1",
            "=\"it's {\"=A1",
            "='say \"{'!A1",
            "=\"unterminated {",
            "='unterminated {",
        ] {
            assert!(!has_array_constant(formula), "{formula}");
        }
    }
}
