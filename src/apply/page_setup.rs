//! The `page_setup` option: how a sheet prints.

use crate::types::{PageSetup, PrintImage, PRINT_SECTIONS};
use rust_xlsxwriter::{HeaderImagePosition, Image, Worksheet};

/// Apply a validated `page_setup` to a worksheet.
///
/// Every value was checked by `extract_page_setup`, so the setters that only
/// warn on stderr (`set_print_scale`, `set_header`, `set_footer`) cannot reach
/// their warning, and scale and fit-to-pages never arrive together. A key that
/// was not given calls no setter at all, so the sheet keeps Excel's default and
/// the XML stays as it was without the option.
///
/// Called by `finish_sheet` on the constant-memory path too: every setting
/// here is stored on the worksheet and written when the workbook is saved,
/// after the rows, so setting it after the data still reaches the file.
pub(crate) fn apply_page_setup(worksheet: &mut Worksheet, setup: &PageSetup) -> Result<(), String> {
    match setup.landscape {
        Some(true) => {
            worksheet.set_landscape();
        }
        Some(false) => {
            worksheet.set_portrait();
        }
        None => {}
    }
    if let Some(number) = setup.first_page_number {
        worksheet.set_print_first_page_number(number);
    }
    if let Some(paper) = setup.paper_size {
        worksheet.set_paper_size(paper);
    }
    if let Some(margins) = setup.margins {
        // `set_margins` keeps Excel's default for a negative value, which is
        // how a margin the caller left out stays at that default.
        let [left, right, top, bottom, header, footer] = margins.map(|m| m.unwrap_or(-1.0));
        worksheet.set_margins(left, right, top, bottom, header, footer);
    }
    if let Some((first_row, first_col, last_row, last_col)) = setup.print_area {
        worksheet
            .set_print_area(first_row, first_col, last_row, last_col)
            .map_err(|e| format!("page_setup: 'print_area': {}", e))?;
    }
    if let Some((first, last)) = setup.repeat_rows {
        worksheet
            .set_repeat_rows(first, last)
            .map_err(|e| format!("page_setup: 'repeat_rows': {}", e))?;
    }
    if let Some((first, last)) = setup.repeat_columns {
        worksheet
            .set_repeat_columns(first, last)
            .map_err(|e| format!("page_setup: 'repeat_columns': {}", e))?;
    }
    if let Some((width, height)) = setup.fit_to_pages {
        worksheet.set_print_fit_to_pages(width, height);
    }
    if let Some(scale) = setup.scale {
        worksheet.set_print_scale(scale);
    }
    if let Some(enable) = setup.print_gridlines {
        worksheet.set_print_gridlines(enable);
    }
    if let Some(enable) = setup.print_headings {
        worksheet.set_print_headings(enable);
    }
    if let Some(enable) = setup.black_and_white {
        worksheet.set_print_black_and_white(enable);
    }
    if let Some(enable) = setup.draft {
        worksheet.set_print_draft(enable);
    }
    if let Some(enable) = setup.center_horizontally {
        worksheet.set_print_center_horizontally(enable);
    }
    if let Some(enable) = setup.center_vertically {
        worksheet.set_print_center_vertically(enable);
    }
    if let Some(over_then_down) = setup.over_then_down {
        // The crate's flag is "down, then over", Excel's default.
        worksheet.set_page_order(!over_then_down);
    }
    if let Some(breaks) = &setup.row_breaks {
        worksheet
            .set_page_breaks(breaks)
            .map_err(|e| format!("page_setup: 'row_breaks': {}", e))?;
    }
    if let Some(breaks) = &setup.column_breaks {
        worksheet
            .set_vertical_page_breaks(breaks)
            .map_err(|e| format!("page_setup: 'column_breaks': {}", e))?;
    }
    for (key, part) in [("header", &setup.header), ("footer", &setup.footer)] {
        let Some(part) = part else { continue };
        let header = key == "header";
        if header {
            worksheet.set_header(&part.text);
        } else {
            worksheet.set_footer(&part.text);
        }
        use HeaderImagePosition::{Center, Left, Right};
        for (i, position) in [Left, Center, Right].into_iter().enumerate() {
            let Some(source) = &part.images[i] else {
                continue;
            };
            let context = |e| format!("page_setup['{key}_images']['{}']: {e}", PRINT_SECTIONS[i]);
            let image = match source {
                PrintImage::Path(path) => Image::new(path),
                PrintImage::Data(bytes) => Image::new_from_buffer(bytes),
            }
            .map_err(context)?;
            if header {
                worksheet.set_header_image(&image, position)
            } else {
                worksheet.set_footer_image(&image, position)
            }
            .map_err(context)?;
        }
    }
    if let Some(enable) = setup.header_footer_scale_with_doc {
        worksheet.set_header_footer_scale_with_doc(enable);
    }
    if let Some(enable) = setup.header_footer_align_with_margins {
        worksheet.set_header_footer_align_with_page(enable);
    }
    Ok(())
}
