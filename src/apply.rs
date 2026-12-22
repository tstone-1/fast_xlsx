//! Excel application functions for applying features to worksheets.
//!
//! The feature implementations live in focused submodules; this facade keeps
//! the public crate-local API stable for the conversion pipeline.

mod annotations;
mod cells;
mod chart_ranges;
mod charts;
mod conditional_formats;
mod dimensions;
mod formulas;
mod media;
mod outline;
mod page_setup;
mod pivot;
mod protection;
mod rich_text;
mod sheet_view;
mod sparklines;
mod tables;
mod validations;

pub(crate) use annotations::{apply_comments, apply_hyperlinks, apply_merged_ranges};
pub(crate) use cells::{
    apply_cells, cell_writes, check_array_writes, format_only_cells, table_headers, CellWriteSpan,
    FormatBases,
};
pub(crate) use charts::apply_charts;
pub(crate) use conditional_formats::apply_conditional_formats;
pub(crate) use dimensions::{apply_column_widths, apply_column_widths_with_autofit_cap};
pub(crate) use formulas::{apply_array_formulas, apply_formula_columns};
pub(crate) use media::{apply_checkboxes, apply_images, apply_textboxes};
pub(crate) use outline::{apply_column_groups, apply_row_groups};
pub(crate) use page_setup::apply_page_setup;
pub(crate) use pivot::{plan_pivot_tables, FrameArea, PivotRequest};
pub(crate) use protection::apply_protection;
pub(crate) use rich_text::apply_rich_text;
pub(crate) use sheet_view::{apply_ignore_errors, apply_sheet_view};
pub(crate) use sparklines::apply_sparklines;
pub(crate) use tables::{apply_column_total, apply_table_options, reject_total_row_writes};
pub(crate) use validations::apply_validations;
