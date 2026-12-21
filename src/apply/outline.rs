//! The `row_groups` and `column_groups` options: Excel outline groups.
//!
//! Every group was checked by `extract_outline_groups`: inside the grid,
//! nested or apart, at most seven deep, and a collapsed column group not ending
//! on the last column. The crate counts a row's level up once per group that
//! covers it, so the order of the calls does not matter.

use crate::types::OutlineGroup;
use rust_xlsxwriter::Worksheet;

/// Apply `row_groups`.
///
/// Called right after the worksheet is created, before any frame is written:
/// a `constant_memory` worksheet writes each `<row>` element to disk when the
/// next row starts, with the level and hidden flag it has at that moment, and
/// a group set afterwards is accepted without an error and never reaches the
/// file. The same order is used without `constant_memory`, so both paths run
/// the same code. `row_heights`, set later, keeps a row's level.
pub(crate) fn apply_row_groups(
    worksheet: &mut Worksheet,
    groups: &[OutlineGroup],
) -> Result<(), String> {
    for group in groups {
        let result = if group.collapsed {
            worksheet.group_rows_collapsed(group.first, group.last)
        } else {
            worksheet.group_rows(group.first, group.last)
        };
        result.map_err(|e| {
            format!(
                "row_groups ('{}:{}'): {}",
                group.first + 1,
                group.last + 1,
                e
            )
        })?;
    }
    Ok(())
}

/// Apply `column_groups`.
///
/// Called after the column widths and the autofit: the crate's autofit does
/// not narrow a column that already has settings of its own, and a group
/// gives the column such settings, so a grouped column would keep at least
/// the default width. `<cols>` is written when the workbook is saved, so the
/// late call is safe under `constant_memory` too.
pub(crate) fn apply_column_groups(
    worksheet: &mut Worksheet,
    groups: &[OutlineGroup],
) -> Result<(), String> {
    for group in groups {
        // Safe: `extract_outline_groups` bounds columns by Excel's last, 16383.
        let (first, last) = (group.first as u16, group.last as u16);
        let result = if group.collapsed {
            worksheet.group_columns_collapsed(first, last)
        } else {
            worksheet.group_columns(first, last)
        };
        result.map_err(|e| format!("column_groups: {}", e))?;
    }
    Ok(())
}
