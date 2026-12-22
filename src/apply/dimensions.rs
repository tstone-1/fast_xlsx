//! Column width application helpers.

use rust_xlsxwriter::Worksheet;
use std::collections::HashMap;

/// Set one column's width, naming the column in any failure.
///
/// The five call sites used to share the message "Failed to set column width",
/// which told a caller with a dict of widths nothing about which entry Excel
/// refused. `column_widths` is keyed by column index, so the index is the key
/// the caller wrote.
fn set_width(worksheet: &mut Worksheet, col_idx: u16, width: f64) -> Result<(), String> {
    worksheet
        .set_column_width(col_idx, width)
        .map(|_| ())
        .map_err(|e| format!("column_widths['{}']: {}", col_idx, e))
}

/// Apply an explicitly-given column width for every key in `widths` that
/// names a column index at or beyond `col_count` (i.e. outside the
/// written range the `0..col_count` loops in this module cover). `"_all"`
/// covers the written columns only, formula columns included, so it never
/// applies here.
/// Extraction (`extract_column_widths`) already validated every integer key
/// fits Excel's column range, so a stray non-integer/"_all" key is just
/// skipped rather than erroring again here.
fn apply_out_of_range_column_widths(
    worksheet: &mut Worksheet,
    col_count: u16,
    widths: &HashMap<String, f64>,
) -> Result<(), String> {
    for (key, &width) in widths {
        if key == "_all" {
            continue;
        }
        if let Ok(col_idx) = key.parse::<u16>() {
            if col_idx >= col_count {
                set_width(worksheet, col_idx, width)?;
            }
        }
    }
    Ok(())
}

/// Apply column widths to worksheet, supporting '_all' global cap
pub(crate) fn apply_column_widths(
    worksheet: &mut Worksheet,
    col_count: u16,
    widths: &HashMap<String, f64>,
) -> Result<(), String> {
    let global_width = widths.get("_all").copied();

    for col_idx in 0..col_count {
        let col_key = col_idx.to_string();
        // Specific column overrides '_all'
        if let Some(width) = widths.get(&col_key) {
            set_width(worksheet, col_idx, *width)?;
        } else if let Some(width) = global_width {
            set_width(worksheet, col_idx, width)?;
        }
    }
    apply_out_of_range_column_widths(worksheet, col_count, widths)
}

/// Apply column widths with autofit and cap: autofit each column to content, then cap at '_all'.
/// Uses pre-computed content widths to apply min(autofit, cap) per column.
///
/// Caller must ensure this is NOT called in constant_memory mode (autofit is unsupported).
pub(crate) fn apply_column_widths_with_autofit_cap(
    worksheet: &mut Worksheet,
    col_count: u16,
    widths: &HashMap<String, f64>,
    content_widths: &[f64],
) -> Result<(), String> {
    let global_cap = widths.get("_all").copied().unwrap_or(f64::MAX);

    for col_idx in 0..col_count {
        let col_key = col_idx.to_string();
        if let Some(width) = widths.get(&col_key) {
            // Specific width overrides autofit and cap
            set_width(worksheet, col_idx, *width)?;
        } else {
            // Autofit capped at '_all'
            let autofit_width = content_widths
                .get(col_idx as usize)
                .copied()
                .unwrap_or(8.43); // Excel default
            let capped = autofit_width.min(global_cap);
            set_width(worksheet, col_idx, capped)?;
        }
    }
    apply_out_of_range_column_widths(worksheet, col_count, widths)
}
