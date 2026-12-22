//! Arbitrary cell write application helpers.

use crate::parse::{
    merge_format_dicts, parse_cell_range, parse_cell_ref, parse_column_format,
    unwritable_table_header,
};
use crate::types::{CellWrite, EffectiveOpts, Hyperlink, RichTextSegment};
use crate::write::{
    write_py_value_with_format, CellFormat, WrittenAs, DATETIME_NUM_FORMAT, DATE_NUM_FORMAT,
};
use pyo3::prelude::*;
use pyo3::types::PyString;
use rust_xlsxwriter::{Format, Worksheet};
use std::borrow::Cow;
use std::collections::HashMap;

/// What a cell carries before a `cells` entry without a `value` formats it.
///
/// The crate has no getter for a cell's format, and setting one replaces the
/// whole of it, so the format is kept here as the dict it was built from.
pub(crate) struct CellBase {
    pub(crate) format: HashMap<String, Py<PyAny>>,
    /// Decides whether the format takes the date or datetime default.
    pub(crate) written: WrittenAs,
}

/// The cells of one sheet that a `cells` entry formats without a value. Empty
/// for almost every export. `write_frame` fills in those inside its frame; the
/// rest stay as created: no format, no date.
pub(crate) type FormatBases = HashMap<(u32, u16), CellBase>;

/// Collect the cells that `writes`, all cell-addressed writes on one sheet,
/// format without a value.
///
/// A cell that another option writes is refused: its format belongs to that
/// option, which has its own place for it. Array formulas are not looked at
/// here, because [`check_array_writes`] refuses every write into them.
pub(crate) fn format_only_cells(writes: &[CellWriteSpan<'_>]) -> Result<FormatBases, String> {
    let mut single = HashMap::new();
    let mut merged = Vec::new();
    for write in writes {
        match write.value {
            HeaderValue::Cell(_) | HeaderValue::Array => {}
            HeaderValue::Merge => merged.push(write),
            HeaderValue::Link(_) | HeaderValue::Rich(_) | HeaderValue::Checkbox => {
                single.insert((write.first_row, write.first_col), write);
            }
        }
    }
    let mut bases = FormatBases::new();
    for target in writes.iter().filter(|w| !w.changes_content()) {
        let (row, col) = (target.first_row, target.first_col);
        let other = single.get(&(row, col)).copied().or_else(|| {
            merged.iter().copied().find(|m| {
                (m.first_row..=m.last_row).contains(&row)
                    && (m.first_col..=m.last_col).contains(&col)
            })
        });
        if let Some(other) = other {
            return Err(format!(
                "{}: a format without 'value' cannot go on a cell that {} writes; \
                 give the format there",
                target.option, other.option
            ));
        }
        bases.insert(
            (row, col),
            CellBase {
                format: HashMap::new(),
                written: WrittenAs::Other,
            },
        );
    }
    Ok(bases)
}

/// Apply arbitrary cell writes to a worksheet
///
/// `bases` holds every cell that an entry without a value formats, and is kept
/// up to date here, so that such an entry builds on an earlier one.
pub(crate) fn apply_cells(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    cells: &[CellWrite],
    bases: &mut FormatBases,
) -> Result<(), String> {
    let date_format = Format::new().set_num_format(DATE_NUM_FORMAT);
    let datetime_format = Format::new().set_num_format(DATETIME_NUM_FORMAT);
    // An unformatted empty string is a no-op in rust_xlsxwriter. Explicit
    // overrides must clear an existing value, so even a plain override gets
    // a default format (which makes empty values real blank writes).
    let default_format = CellFormat::new(Format::new());
    let sheet = worksheet.name();

    for cell in cells {
        let position = (cell.row, cell.col);
        let Some(value) = &cell.value else {
            let (Some(over), Some(base)) = (&cell.format, bases.get_mut(&position)) else {
                continue; // extraction requires a format, `format_only_cells` lists the cell
            };
            let merged = merge_format_dicts(py, Some(&base.format), over);
            let format = CellFormat::new(parse_column_format(py, &merged, &cell.context)?);
            worksheet
                .set_cell_format(cell.row, cell.col, base.written.pick(&format))
                .map_err(|e| format!("{}: {}", cell.context, e))?;
            base.format = merged;
            continue;
        };
        let fmt = cell
            .format
            .as_ref()
            .map(|format| parse_column_format(py, format, &cell.context).map(CellFormat::new))
            .transpose()?;
        let header_text = cell.header_text.borrow_mut().remove(&sheet);
        let value = header_text
            .as_ref()
            .map_or_else(|| value.bind(py), |text| text.bind(py).as_any());
        let written = write_py_value_with_format(
            worksheet,
            cell.row,
            cell.col,
            value,
            &date_format,
            &datetime_format,
            Some(fmt.as_ref().unwrap_or(&default_format)),
        )
        // Explicit cell overrides are disabled on constant-memory sheets.
        .map_err(|e| e.to_string())?;
        if let Some(base) = bases.get_mut(&position) {
            base.format = cell
                .format
                .as_ref()
                .map(|format| merge_format_dicts(py, None, format))
                .unwrap_or_default();
            base.written = written;
        }
    }
    Ok(())
}

/// Cell-value writes in the same order as apply_cell_options. Pivot sources
/// protect their original fields; regular tables can take the final text.
#[derive(Clone, Copy)]
enum HeaderValue<'a> {
    Cell(&'a CellWrite),
    Link(&'a Hyperlink),
    Rich(&'a [RichTextSegment]),
    Checkbox,
    Array,
    Merge,
}

#[derive(Clone)]
pub(crate) struct CellWriteSpan<'a> {
    pub(super) sheet: &'a str,
    pub(crate) option: String,
    pub(crate) first_row: u32,
    pub(crate) first_col: u16,
    pub(crate) last_row: u32,
    pub(super) last_col: u16,
    value: HeaderValue<'a>,
}

impl CellWriteSpan<'_> {
    pub(crate) fn is_array(&self) -> bool {
        matches!(self.value, HeaderValue::Array)
    }

    /// Whether this replaces what the cell holds. A `cells` entry without a
    /// value changes the format only, so a header keeps its text.
    pub(super) fn changes_content(&self) -> bool {
        !matches!(self.value, HeaderValue::Cell(cell) if cell.value.is_none())
    }
}

/// Array output cells are inseparable. Check the combined writes of every
/// frame on this sheet before allowing the writer to populate the rectangle.
pub(crate) fn check_array_writes(writes: &[CellWriteSpan<'_>]) -> Result<(), String> {
    if !writes.iter().any(CellWriteSpan::is_array) {
        return Ok(());
    }
    let (arrays, others): (Vec<_>, Vec<_>) = writes.iter().partition(|w| w.is_array());
    crate::parse::check_disjoint_ranges(
        "array_formulas",
        arrays.iter().map(|a| {
            (
                a.option.as_str(),
                (a.first_row, a.first_col, a.last_row, a.last_col),
            )
        }),
    )?;
    // The writer materialises a zero in every non-anchor cell. Bound the
    // total allocation per worksheet to the equivalent of one full column.
    let mut remaining = u64::from(crate::parse::MAX_ROW_1BASED);
    for a in arrays {
        let size =
            u64::from(a.last_row - a.first_row + 1) * u64::from(a.last_col - a.first_col + 1);
        remaining = remaining.checked_sub(size).ok_or_else(|| {
            format!(
                "{} exceeds the worksheet limit of 1048576 array output cells",
                a.option
            )
        })?;
        if let Some(other) = others.iter().find(|w| {
            a.first_row <= w.last_row
                && w.first_row <= a.last_row
                && a.first_col <= w.last_col
                && w.first_col <= a.last_col
        }) {
            return Err(format!("{} overlaps {}", a.option, other.option));
        }
    }
    Ok(())
}

pub(crate) fn cell_writes<'a>(sheet: &'a str, opts: &EffectiveOpts<'a>) -> Vec<CellWriteSpan<'a>> {
    let mut writes = Vec::new();
    let mut add = |coords: (u32, u16, u32, u16), option: String, value| {
        let (first_row, first_col, last_row, last_col) = coords;
        writes.push(CellWriteSpan {
            sheet,
            option,
            first_row,
            first_col,
            last_row,
            last_col,
            value,
        });
    };
    for (range, _, _) in opts.merged_ranges.into_iter().flatten() {
        if let Ok(span) = parse_cell_range(range) {
            add(
                span,
                format!("merged_ranges['{range}']"),
                HeaderValue::Merge,
            );
        }
    }
    let mut single = |cell: &str, option: &str, value| {
        if let Ok((row, col)) = parse_cell_ref(cell) {
            add((row, col, row, col), format!("{option}['{cell}']"), value);
        }
    };
    for link in opts.hyperlinks.into_iter().flatten() {
        single(&link.0, "hyperlinks", HeaderValue::Link(link));
    }
    for (cell, segments) in opts.rich_text.into_iter().flatten() {
        single(cell, "rich_text", HeaderValue::Rich(segments));
    }
    for cell in opts.checkboxes.into_iter().flat_map(|m| m.keys()) {
        single(cell, "checkboxes", HeaderValue::Checkbox);
    }
    for (address, array) in opts.array_formulas.into_iter().flatten() {
        add(
            array.area,
            format!("array_formulas['{address}']"),
            HeaderValue::Array,
        );
    }
    for cell in opts.cells.into_iter().flatten() {
        add(
            (cell.row, cell.col, cell.row, cell.col),
            cell.context.clone(),
            HeaderValue::Cell(cell),
        );
    }
    writes
}

fn check_table_header(
    sheet: &str,
    name: &str,
    edit: Option<&CellWriteSpan<'_>>,
) -> Result<(), String> {
    if let Some(reason) = unwritable_table_header(name) {
        let shown: String = name.chars().take(40).collect();
        let cut = if shown.len() < name.len() { "..." } else { "" };
        let context = edit.map_or_else(String::new, |edit| format!("{}: ", edit.option));
        return Err(format!(
            "sheet '{sheet}': {context}column {shown:?}{cut} cannot be the header of a table: \
             {reason}. Rename the column, or leave out table_style for this sheet."
        ));
    }
    Ok(())
}

fn cell_header_text<'a>(py: Python<'a>, sheet: &str, cell: &'a CellWrite) -> Option<Cow<'a, str>> {
    let value = cell.value.as_ref()?.bind(py).cast::<PyString>().ok()?;
    if value.is_exact_instance_of::<PyString>() {
        return Some(value.to_string_lossy());
    }
    // The cell writer uses Python str(), which a subclass can override.
    // Call it once for this sheet and keep that exact text for apply_cells.
    let text = value.to_string();
    cell.header_text
        .borrow_mut()
        .insert(sheet.to_owned(), PyString::new(py, &text).unbind());
    Some(Cow::Owned(text))
}

pub(crate) fn table_headers<'a>(
    py: Python<'_>,
    sheet: &str,
    columns: &'a [String],
    writes: &[CellWriteSpan<'_>],
) -> Result<Cow<'a, [String]>, String> {
    if writes.is_empty() {
        for name in columns {
            check_table_header(sheet, name, None)?;
        }
        return Ok(Cow::Borrowed(columns));
    }
    let mut final_writes = vec![None; columns.len()];
    for write in writes.iter().filter(|w| w.changes_content()) {
        if let Some(slot) = final_writes.get_mut(usize::from(write.first_col)) {
            if matches!(write.value, HeaderValue::Merge) {
                return Err(format!("{} overlaps an Excel table header", write.option));
            }
            *slot = Some(write);
        }
    }
    columns
        .iter()
        .zip(final_writes)
        .map(|(original, edit)| {
            let name = match edit {
                None => Cow::Borrowed(original.as_str()),
                Some(edit) => {
                    let text = match edit.value {
                        HeaderValue::Cell(cell) => cell_header_text(py, sheet, cell),
                        HeaderValue::Rich(parts) => Some(Cow::Owned(
                            parts.iter().map(|(text, _)| text.as_str()).collect(),
                        )),
                        HeaderValue::Link((_, url, label, _)) => {
                            // Excel displays mail addresses, internal anchors and file paths without their URL scheme.
                            Some(match label.as_deref().filter(|s| !s.is_empty()) {
                                Some(label) => Cow::Borrowed(label),
                                None if url.starts_with("file://") => Cow::Owned(
                                    url.replacen("file:///", "", 1).replacen("file://", "", 1),
                                ),
                                None => Cow::Borrowed(
                                    url.strip_prefix("mailto:")
                                        .or_else(|| url.strip_prefix("internal:"))
                                        .unwrap_or(url),
                                ),
                            })
                        }
                        HeaderValue::Checkbox | HeaderValue::Merge | HeaderValue::Array => None,
                    };
                    text.filter(|s| !s.is_empty()).ok_or_else(|| {
                        format!(
                            "{}: an Excel table column header must be nonempty text",
                            edit.option
                        )
                    })?
                }
            };
            check_table_header(sheet, &name, edit)?;
            Ok(name.into_owned())
        })
        .collect::<Result<Vec<_>, _>>()
        .map(Cow::Owned)
}
