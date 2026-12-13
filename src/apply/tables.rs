//! The `table_options` option: the settings of the Excel table `table_style` writes.

use super::CellWriteSpan;
use crate::types::{TableColumnTotal, TableOptions, TotalFunction};
use rust_xlsxwriter::{Formula, Table, TableColumn, TableFunction};

/// Apply the table-wide keys of a validated `table_options` to a table.
///
/// A key that was not given calls nothing, so the table keeps the writer's
/// default, which is Excel's: banded rows and filter buttons on, everything
/// else off. A table with no key set is written as without the option.
pub(crate) fn apply_table_options(mut table: Table, options: &TableOptions) -> Table {
    if let Some(on) = options.total_row {
        table = table.set_total_row(on);
    }
    if let Some(on) = options.banded_rows {
        table = table.set_banded_rows(on);
    }
    if let Some(on) = options.banded_columns {
        table = table.set_banded_columns(on);
    }
    if let Some(on) = options.first_column {
        table = table.set_first_column(on);
    }
    if let Some(on) = options.last_column {
        table = table.set_last_column(on);
    }
    if let Some(on) = options.autofilter {
        table = table.set_autofilter(on);
    }
    if let Some(text) = &options.alt_text {
        table = table.set_alt_text(text);
    }
    if let Some(text) = &options.alt_text_title {
        table = table.set_alt_text_title(text);
    }
    table
}

/// Give a table column the total-row cell of a validated `columns` entry.
///
/// The writer writes the cell itself: the label as text, a function as a
/// `SUBTOTAL` formula over the column (or the caller's formula) with a cached
/// result of 0, which Excel recalculates when it opens the file; a reader of
/// the cached values (openpyxl with `data_only=True`, pandas) sees 0.
pub(crate) fn apply_column_total(column: TableColumn, total: &TableColumnTotal) -> TableColumn {
    if let Some(label) = &total.label {
        return column.set_total_label(label);
    }
    match &total.function {
        Some(function) => column.set_total_function(match function {
            TotalFunction::Average => TableFunction::Average,
            TotalFunction::Count => TableFunction::Count,
            TotalFunction::CountNumbers => TableFunction::CountNumbers,
            TotalFunction::Max => TableFunction::Max,
            TotalFunction::Min => TableFunction::Min,
            TotalFunction::Sum => TableFunction::Sum,
            TotalFunction::StdDev => TableFunction::StdDev,
            TotalFunction::Var => TableFunction::Var,
            TotalFunction::Custom(text) => TableFunction::Custom(Formula::new(text.as_str())),
        }),
        None => column,
    }
}

/// Refuse a cell-addressed write into a table's total row.
///
/// The writer writes each total-row cell itself, and Excel reports a table
/// whose total-row cells were overwritten as corrupt (the writer's own
/// documentation of `set_total_label`).
pub(crate) fn reject_total_row_writes(
    writes: &[CellWriteSpan<'_>],
    sheet: &str,
    total_row_idx: u32,
    col_count: u16,
) -> Result<(), String> {
    let sheet = sheet.to_lowercase();
    let hit = writes.iter().find(|w| {
        w.sheet.to_lowercase() == sheet
            && (w.first_row..=w.last_row).contains(&total_row_idx)
            && w.first_col < col_count
    });
    match hit {
        Some(write) => Err(format!(
            "{} writes cell {}, in the total row of the table that table_options adds \
             ({}:{}); the table writes that row itself, so keep the write out of it",
            write.option,
            rust_xlsxwriter::utility::row_col_to_cell(total_row_idx, write.first_col),
            rust_xlsxwriter::utility::row_col_to_cell(total_row_idx, 0),
            rust_xlsxwriter::utility::row_col_to_cell(total_row_idx, col_count - 1),
        )),
        None => Ok(()),
    }
}
