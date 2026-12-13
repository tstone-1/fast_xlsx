//! The `sheet_view` option: how a sheet looks and behaves when the workbook is opened.

use crate::types::{PageView, SheetView, SheetVisibility};
use rust_xlsxwriter::Worksheet;

/// Apply a validated `sheet_view` to a worksheet.
///
/// Every value was checked by `extract_sheet_view`, so `set_zoom` cannot reach
/// its stderr warning. The checks that need every sheet of the call (one active
/// sheet, the active sheet not hidden) and the ones that need `freeze_panes`
/// ran before the first sheet was written. A key that was not given calls no
/// setter, so the XML stays as it was without the option.
///
/// `False` for `hidden`, `active`, `selected` and `first_tab` is the writer's
/// default and calls nothing: their setters also change the sheet's other
/// state flags (`set_active(true)` selects and unhides the sheet), so only a
/// request for the non-default state reaches them, hidden first.
///
/// Called by `finish_sheet` on the constant-memory path too: every setting
/// here is stored on the worksheet and written into `<sheetView>` and
/// `workbook.xml` when the workbook is saved, after the rows.
pub(crate) fn apply_sheet_view(worksheet: &mut Worksheet, view: &SheetView) -> Result<(), String> {
    if let Some(zoom) = view.zoom {
        worksheet.set_zoom(zoom);
    }
    if let Some(enable) = view.show_gridlines {
        worksheet.set_screen_gridlines(enable);
    }
    if let Some(enable) = view.right_to_left {
        worksheet.set_right_to_left(enable);
    }
    match view.view {
        Some(PageView::Normal) => {
            worksheet.set_view_normal();
        }
        Some(PageView::PageLayout) => {
            worksheet.set_view_page_layout();
        }
        Some(PageView::PageBreakPreview) => {
            worksheet.set_view_page_break_preview();
        }
        None => {}
    }
    // The crate's flags are the reverse of Excel's settings: "symbols above"
    // is summary rows *not* below, written as `<outlinePr summaryBelow="0">`.
    if let Some(below) = view.summary_rows_below {
        worksheet.group_symbols_above(!below);
    }
    if let Some(right) = view.summary_columns_right {
        worksheet.group_symbols_to_left(!right);
    }
    if let Some(show) = view.show_zeros {
        // The crate's flag is "hide zeros".
        worksheet.set_hidden_zeroes(!show);
    }
    if let Some((first_row, first_col, last_row, last_col)) = view.selection {
        worksheet
            .set_selection(first_row, first_col, last_row, last_col)
            .map_err(|e| format!("sheet_view: 'selection': {}", e))?;
    }
    if let Some((row, col)) = view.top_left_cell {
        worksheet
            .set_top_left_cell(row, col)
            .map_err(|e| format!("sheet_view: 'top_left_cell': {}", e))?;
    }
    if let Some((row, col)) = view.freeze_panes_top_left_cell {
        worksheet
            .set_freeze_panes_top_cell(row, col)
            .map_err(|e| format!("sheet_view: 'freeze_panes_top_left_cell': {}", e))?;
    }
    match view.hidden {
        Some(SheetVisibility::Hidden) => {
            worksheet.set_hidden(true);
        }
        Some(SheetVisibility::VeryHidden) => {
            worksheet.set_very_hidden(true);
        }
        Some(SheetVisibility::Visible) | None => {}
    }
    if view.selected == Some(true) {
        worksheet.set_selected(true);
    }
    if view.active == Some(true) {
        worksheet.set_active(true);
    }
    if view.first_tab == Some(true) {
        worksheet.set_first_tab(true);
    }
    Ok(())
}

/// Warning indicators are worksheet metadata. No previously written cell is revisited.
pub(crate) fn apply_ignore_errors(
    worksheet: &mut Worksheet,
    rules: &indexmap::IndexMap<String, crate::types::IgnoredError>,
) -> Result<(), String> {
    for (address, rule) in rules {
        let (top, left, bottom, right) = rule.area;
        worksheet
            .ignore_error_range(top, left, bottom, right, rule.kind)
            .map_err(|e| format!("ignore_errors['{address}']: {e}"))?;
    }
    Ok(())
}
