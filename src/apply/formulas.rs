//! Formula column application helpers.

use indexmap::IndexMap;
use rust_xlsxwriter::{Format, Worksheet};

/// Apply formula columns to worksheet
/// Formula templates can use {row} which is replaced with the actual row number (1-based)
pub(crate) fn apply_formula_columns(
    worksheet: &mut Worksheet,
    formula_columns: &IndexMap<String, String>,
    start_col: u16,
    header_row: Option<u32>,
    data_start_row: u32,
    data_end_row: u32,
    header_formats: &[Option<Format>],
) -> Result<u16, String> {
    let mut col_offset = 0u16;

    for (col_name, formula_template) in formula_columns {
        let col_idx = start_col
            .checked_add(col_offset)
            .ok_or("Formula column index exceeds u16 limit")?;

        // Write header for formula column (only when headers are enabled)
        if let Some(header_row) = header_row {
            if let Some(Some(fmt)) = header_formats.get(usize::from(col_offset)) {
                worksheet
                    .write_string_with_format(header_row, col_idx, col_name, fmt)
                    .map_err(|e| {
                        format!(
                            "formula_columns['{}']: failed to write the column header: {}",
                            col_name, e
                        )
                    })?;
            } else {
                worksheet
                    .write_string(header_row, col_idx, col_name)
                    .map_err(|e| {
                        format!(
                            "formula_columns['{}']: failed to write the column header: {}",
                            col_name, e
                        )
                    })?;
            }
        }

        // Write formula for each data row
        for row in data_start_row..=data_end_row {
            // Replace {row} with actual row number (Excel is 1-based)
            let excel_row = row
                .checked_add(1)
                .ok_or("Formula row index exceeds u32 limit")?;
            let formula = formula_template.replace("{row}", &excel_row.to_string());

            worksheet
                .write_formula(row, col_idx, formula.as_str())
                .map_err(|e| {
                    format!(
                        "formula_columns['{}']: failed to write the formula at row {}: {}",
                        col_name, row, e
                    )
                })?;
        }

        col_offset = col_offset
            .checked_add(1)
            .ok_or("Formula column count exceeds u16 limit")?;
    }

    Ok(col_offset)
}

/// The writer stores the formula at the top left and pads the rest with zeros.
pub(crate) fn apply_array_formulas(
    worksheet: &mut Worksheet,
    arrays: &IndexMap<String, crate::types::ArrayFormula>,
) -> Result<(), String> {
    for (address, array) in arrays {
        let (top, left, bottom, right) = array.area;
        let formula = array.formula.as_str();
        if array.dynamic {
            worksheet.write_dynamic_array_formula(top, left, bottom, right, formula)
        } else {
            worksheet.write_array_formula(top, left, bottom, right, formula)
        }
        .map_err(|e| format!("array_formulas['{address}']: {e}"))?;
    }
    Ok(())
}
