# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.19.0] - 2026-12-22

### Added

- `header_formats` formats the headers of single columns by name or pattern, on top of
  `header_format`. It also matches the names in `formula_columns` and works in
  constant-memory mode (#94).
- `across_columns` in a conditional format makes one rule over all columns a key matches,
  so that a colour scale, data bar, icon set, `top`, `bottom`, `average`, `duplicate` or
  `unique` rule covers them as one block (#96).
- A `cells` entry without `value` keeps the cell's content and puts its format keys on top
  of the format the cell has. Before, it raised `ConfigurationError` (#95).

### Fixed

- `column_widths={"_all": ...}` now also sizes the columns added by `formula_columns`,
  which kept Excel's default width. With `autofit=True` they are fitted to their header,
  up to the cap (#93).

## [1.18.0] - 2026-12-21

### Added

- `x2_axis` and `y2_axis` are accepted on bar charts that have a series with
  `secondary_axis`. `x2_axis` is the secondary value axis with its scale. They stay
  refused on a bar chart with a `combine` chart.
- `row_groups` accepts a collapsed group that ends on Excel's last row.

### Changed

- An image or textbox `alt_text` over 255 characters now emits a `RuntimeWarning`
  naming the cell. The text was already left out of the file, with a message on stderr only.
- Updated rust_xlsxwriter to 0.107.0.

### Fixed

- A constant-memory export whose temporary file could not be written, for example on a
  full disk, panicked inside the writer. It now raises `FileError` with the
  operating system's `errno`, and an existing output file is kept.
- Formulas that refer to a quoted sheet name such as `'GROUPBY(2026)'` no longer get
  `_xlfn.` inserted into the name, which broke the reference.
- Collapsed groups with summaries above or to the left mark only the summary row or
  column, as Excel does, and no longer the one after the group as well.
- Scatter series that set a marker or a line write their elements in the order the file
  format defines. Excel opened the earlier files too.

## [1.17.0] - 2026-12-13

### Added

- `sheet_view` now accepts selections inside or across frozen panes.
- `images` accepts `fit_to_cell="centered"` to centre an image without changing its proportions.
- `page_setup` accepts `first_page_number` and images in the left, centre and right sections
  of printed headers and footers via `header_images` and `footer_images`.
- Document property text values now accept up to 32,768 UTF-16 units, up from
  255. Custom property names still have a limit of 255 units.
- Named table totals now accept column headers containing `@`. Custom formulas
  still need the apostrophe escape for a literal `@`.
- `array_formulas` writes fixed arrays and dynamic spill formulas in DataFrame
  exports. Overlapping output ranges raise `ConfigurationError`.
- `ignore_errors` suppresses specific Excel warning indicators on cells or ranges
  without changing the saved values or formulas.
- `sheet_view` accepts `hidden_rows`, `hidden_columns`, `default_row_height` and
  `hide_unused_rows`, including in constant-memory exports.
- `read_only_recommended=True` asks Excel to suggest opening a DataFrame export read-only.
  Readers can still edit the workbook.
- `page_setup` accepts a single cell or whole columns for `print_area`, column ranges
  such as `'A:B'` for `repeat_columns`, and paper indices 42-47 and 50-118.

### Changed

- Updated rust_xlsxwriter to 0.106.0. Custom numeric document properties now
  use up to 15 significant digits. For example, `0.12345678901234568` becomes
  `0.123456789012346`. Large and small finite values such as `1e22` and `1e-21`
  are accepted, as are literal `_x0041_` sequences in `hyperlink_base`.
- Polynomial trendlines accept order 6 and moving averages accept periods up
  to 255. A period at least as large as a known series length previously
  produced no visible trendline and now raises `ConfigurationError`.
- Headers and footers accept escaped long codes such as `&&[Page]` as literal text.
  Single-level outlines record their depth, and collapsed groups with summaries
  above or to the left mark the summary row or column in both export modes.

## [1.16.1] - 2026-12-12

### Fixed

- Out-of-bounds chart name references previously redirected to another cell now raise
  `ConfigurationError`. Malformed sheet quotes in chart names and inconsistent DataFrame row iterators
  now raise `ConfigurationError` instead of risking a panic or an incomplete frame.
  Combined scatter series without X values now raise the same error as standalone
  scatter series instead of writing an invalid reference.
- Lone surrogates in `paper_size` and sheet visibility now raise `ConfigurationError`.
  Handlers catching only `UnicodeEncodeError` should catch `ConfigurationError` instead.
- ZIP writer failures now retain the underlying filesystem error number on
  `FileError`. Permission failures raise its `FilePermissionError` subclass.

## [1.16.0] - 2026-12-11

### Added
- `row_groups` and `column_groups`: Excel outline groups of rows and columns, given as
  ranges such as `'5:20'` or `'C:E'`, or as `{'rows': '5:20', 'collapsed': True}` for a
  group that opens collapsed. Groups nest up to seven deep and work with
  `constant_memory=True`. Two new `sheet_view` keys, `summary_rows_below` and
  `summary_columns_right`, put the group buttons above or left of the groups. See
  [Grouping rows and columns](https://tstone-1.github.io/xlsxturbo/outline/).

### Security
- serde 1.0.230; 1.0.229, which the lockfile held, was yanked

### Changed
- Rust dependencies refreshed (memchr 2.8.4, getrandom 0.4.4, borsh 1.9.0); the bundled
  license notice names the new versions.

### Documentation
- The compatibility page now states how empty strings, dates before 1900-03-01, the 1904
  date system, text such as `=1+1` or `001`, and integers past 15 digits compare with what
  Excel stores; the formulas page states that formula columns carry 0 as cached result.
  Each statement is checked against a workbook Excel wrote itself, kept in
  `tests/excel_native/`.

## [1.15.2] - 2026-12-08

### Fixed

- An array constant such as `{1,2}` in a data validation formula or a conditional format
  formula now raises `ConfigurationError`. Previously the formula was written as given,
  and Excel opened the file only after offering to repair it, wherever the constant
  stood (`=A2={1}`, `=OR(A2={1,2})`, `=SUM({1,2})>A1`). This covers a validation's
  `formula`, `source`, bounds and `value`, and a conditional format's `formula` and its
  `'formula'` thresholds of colour scales, data bars and icons. Braces inside a `"..."`
  string or a quoted sheet name are text and are still written. Array constants in
  worksheet formulas (`formula_columns`, cell writes) are unchanged.

## [1.15.1] - 2026-12-06

### Fixed

- Sparkline data and date ranges now retain lowercase cell references and quoted sheet
  names containing `!`. Previously a valid data range could be rejected or its date axis
  silently dropped. A grouped destination must match the source row count (column count
  with `column_order=True`), preventing a group from plotting cells outside its source.
- Formatting an `ExportOptions` bundle now masks range passwords in custom sequences
  such as `collections.UserList`, which previously exposed them in logs.
- Filesystem errors retain their `errno` when sent between Python processes. Windows
  disk-full errors now set `errno.ENOSPC` so callers can handle them consistently.
- With a fixed creation timestamp, equal sheet-scoped names referring to the same range
  now have a stable order across exports. Previously the same inputs could yield different files.
- Table date totals retain their format when the column also contains non-finite floats
  written as blanks or precision-protected integers written as text. Previously those
  inputs could display the total as a serial number.
- A signed row such as `A+2` previously addressed A2. Malformed references and
  out-of-grid sparkline date ranges and textbox links now raise configuration errors.
- Chart size validation now applies the documented scaled-size cap to default dimensions
  selected with zero. A chart line that requests nonzero transparency without an explicit
  color now emits a `RuntimeWarning` and keeps its automatic color. Previously it stayed opaque silently.
- The per-sheet type hints now allow explicit `None` to inherit `header`, `autofit`,
  `autofilter`, `freeze_panes` and `startrow`.
- The Python command now accepts a leading plus on a compression level, such as `-c +6`, as the Rust command does.
- New Unix exports use the permission bits the filesystem grants a new 0644 file in the
  destination directory. Previously a restrictive umask such as 0077 could still produce
  a group- and world-readable workbook.
  Replacing a file retains its existing mode.

## [1.15.0] - 2026-12-06

### Added
- `page_setup`: a new keyword argument of `df_to_xlsx` and `dfs_to_xlsx`, and a per-sheet
  option, that sets how a sheet prints: `orientation`, `paper_size`, `margins`,
  `print_area`, `repeat_rows`, `repeat_columns`, `fit_to_pages`, `scale`,
  `print_gridlines`, `print_headings`, `black_and_white`, `draft`, `center_horizontally`,
  `center_vertically`, `page_order`, `row_breaks`, `column_breaks`, `header`, `footer`,
  `header_footer_scale_with_doc` and `header_footer_align_with_margins`. Margins left out
  keep Excel's defaults. Every value is checked before the workbook is written, including
  the ones the writer would only warn about (a scale outside 10-400, a header over 255
  characters), and `scale` with `fit_to_pages` is refused rather than one silently
  winning. It describes the whole sheet, works with `constant_memory=True`, and has the
  shapes `PageSetupOptions`, `PageMargins`, `PageOrientation`, `PageOrder` and `PaperName`
  in `xlsxturbo.types`. See the new Printing page.
- `sheet_view`: a new keyword argument of `df_to_xlsx` and `dfs_to_xlsx`, and a per-sheet
  option, that sets how a sheet looks when the workbook is opened: `zoom`,
  `show_gridlines`, `right_to_left`, `view` (`'normal'`, `'page_layout'`,
  `'page_break_preview'`), `show_zeros`, `selection`, `top_left_cell` and
  `freeze_panes_top_left_cell`, and the sheet state keys `hidden` (`True` or
  `'very_hidden'`), `active`, `selected` and `first_tab`. Every value is checked before the
  workbook is written, including a zoom outside 10-400, which the writer would only warn
  about. The sheet state is checked across every sheet of the call (one active sheet, never
  hidden; one first tab) and refused with `WorkbookValidationError` where the writer would
  silently unhide a sheet or let the last setting win. `view='page_layout'` with frozen
  panes, and a scroll position for frozen panes without them, are refused. Beside frozen
  panes, `top_left_cell` is refused, and `selection` and `freeze_panes_top_left_cell` must
  lie in the scrolling area, the latter scrolling a frozen axis only. The three cell keys
  take plain references (no `$`, sheet name, whole column or row, leading zero or space).
  It describes the
  whole sheet, works with `constant_memory=True`, and has the shapes `SheetViewOptions` and
  `SheetViewMode` in `xlsxturbo.types`. See the new Sheet view page.
- `properties`: a new workbook-level keyword argument of `df_to_xlsx` and `dfs_to_xlsx`
  that sets the document properties: `title`, `subject`, `author`, `manager`, `company`,
  `category`, `keywords`, `comments`, `status`, `hyperlink_base`, `created` and `custom`
  (name to `str`, `int`, `float`, `bool` or timezone-aware `datetime`, numpy scalars
  included). `created` fixes the creation time, so two exports of the same data are
  byte-identical in every archive member. Datetimes must carry a time zone and are stored
  in UTC, to the second; `pd.NaT` is refused by name, and an exception raised by the
  value's own `tzinfo` propagates unchanged. Every value is checked before the workbook is
  written: text over 255 characters, with a control character, U+FFFE, U+FFFF or a lone
  surrogate, a whole number outside the 32-bit range Excel stores, a non-finite float, a
  float written with more than 22 characters, an empty custom text and two custom names
  that differ only in case are refused. The writer would store `NaN`, or write `1e22` as a
  1 and 22 zeros, without a word, and Excel for Mac refuses to open a workbook whose custom
  number is written with 23 characters or more. A `hyperlink_base` holding `_x`, four hex
  digits and `_` is refused, since the writer does not escape it there and Excel would
  read it as a character code. Not a per-sheet option; it works with `constant_memory=True` and has the shape
  `DocumentProperties` in `xlsxturbo.types`. See the new Document properties page.
- `protection`: a new keyword argument of `df_to_xlsx` and `dfs_to_xlsx`, and a per-sheet
  option, that protects a sheet. `True` protects with Excel's defaults; a dict takes
  `password` and one permission per action users keep (`objects`, `scenarios`,
  `format_cells`, `format_columns`, `format_rows`, `insert_columns`, `insert_rows`,
  `insert_hyperlinks`, `delete_columns`, `delete_rows`, `select_locked_cells`,
  `select_unlocked_cells`, `sort`, `autofilter`, `pivot_tables`), plus
  `unprotected_ranges`, ranges users may still edit, each a range string or a dict with
  `range`, `name` and `password`. `False` and `{}` protect nothing, so per sheet they switch
  a workbook-wide `protection` off; `numpy.bool_` is taken wherever a bool is. The
  password is Excel's legacy 16-bit hash and is no security; it must be 1 to 255 printable
  ASCII characters, since the writer's hash of any other character is not proven to match
  the password typed in Excel, and an empty one is refused. No error message quotes a
  password or any character of it, and the repr of `ExportOptions` shows the sheet and
  range passwords in `protection` as `'***'`.
  Duplicate range titles, a range title that is not a plain name, and
  `select_unlocked_cells=False` with locked cells still selectable are refused. Ranges take
  plain references, as the cell keys of `sheet_view` do. It describes the whole sheet,
  works with `constant_memory=True`, and has the shapes `ProtectionOptions` and
  `UnprotectedRange` in `xlsxturbo.types`. The cell format keys `locked` and `hidden` take
  effect with it. See the new Sheet protection page.
- Formats: `underline` also takes a style name (`'single'`, `'double'`,
  `'single_accounting'`, `'double_accounting'`); `True` still means a single underline.
- Formats: new keys `strikethrough` and `font_script` (`'superscript'` / `'subscript'`),
  also in `rich_text` segments.
- Formats: `border_left_color`, `border_right_color`, `border_top_color` and
  `border_bottom_color` colour one side over `border_color`; `border_diagonal`,
  `border_diagonal_type` (`'up'`, `'down'`, `'up_down'`) and `border_diagonal_color` draw a
  diagonal border.
- Formats: `pattern` (18 fill patterns) with `fg_color` as the pattern colour; `bg_color`
  stays the background.
- Formats: `rotation` (-90 to 90, or 270 for vertical text), `indent` (0 to 250), `shrink`
  and `reading_order` (`'context'`, `'left_to_right'`, `'right_to_left'`).
- Formats: `locked` and `hidden`, the cell protection flags. They take effect once the
  sheet is protected.
- Conditional format rules take `strikethrough`, `underline` `'single'`/`'double'`, the
  side border colours, `pattern` and `fg_color` in their `format`.
- Charts: `x_axis`, `y_axis`, `x2_axis` and `y2_axis` take a dict with the axis title and
  its font, the tick-label font and number format, min/max, major/minor units and date unit
  types, log base, display units, reverse, hidden, gridlines and their lines, label
  position, alignment and interval, tick marks, crossing, date or text axis, and the axis
  line and fill. `x_axis_name` and `y_axis_name` keep working.
- Charts: `series` items take `line`/`border`, `fill`, `marker`, `smooth`, `data_labels`,
  `trendline`, `y_error_bars`, `x_error_bars`, `gap`, `overlap`, `secondary_axis`,
  `invert_if_negative`, `invert_if_negative_color`, `points` (per-point formats such as pie
  slice colours) and `show_in_legend`.
- Charts: `title_font`, `title_overlay`, `show_title`, `legend_font`, `legend_overlay`,
  `legend_delete_series`, `chart_area`, `plot_area`, `show_empty_cells_as`,
  `show_hidden_data`, `show_na_as_empty_cell`, `up_down_bars`, `high_low_lines`,
  `drop_lines`, `hole_size`, `rotation`, `alt_text`, `decorative`, `object_movement`,
  `scale_width`, `scale_height` and `data_table` options.
- Charts: `combine` draws a second chart type on the same plot, for example a line on the
  secondary axis over columns.
- Charts: a key the chart type or axis cannot show raises instead of being dropped.
- Data validations: new types `date` and `time` (bounds given as Python `date`, `datetime`
  or `time` values), `custom` (a `formula` that must be true) and `any` (shows only an input
  or error message).
- Data validations: `criteria` with `value` gives every comparison (`equal_to`,
  `not_equal_to`, `greater_than`, `less_than`, `greater_than_or_equal_to`,
  `less_than_or_equal_to`, `between`, `not_between`).
- Data validations: a bound or value may be a formula starting with `=`, such as `'=$H$1'`
  or `'=TODAY()'`, and a `list` can take its entries from cells or a defined name with
  `source`.
- Data validations: `error_style` (`stop`, `warning`, `information`), `ignore_blank`,
  `show_input_message`, `show_error_message` and, for lists, `show_dropdown`.
- Conditional formats: new types `top` and `bottom` (with `percent`), `average`,
  `duplicate`, `unique`, `time_period` and `formula`, and the `cell` criteria `errors` and
  `no_errors`; `stop_if_true` on all rule-based types.
- Conditional formats: colour scales and data bars take `min_type` and `max_type` (number,
  percent, percentile, formula, lowest, highest, and `automatic` for data bars); a 3-colour
  scale also takes `mid_type` and `mid_value`.
- Conditional formats: data bars take `negative_bar_color`, `negative_border_color`,
  `show_border`, `axis_position`, `axis_color` and `bar_only`; icon sets take `icons` for
  per-icon thresholds, icons from another set, or no icon.
- Images: `data` takes the image as bytes instead of a `path`. New keys `x_offset`,
  `y_offset`, `width`, `height` (pixels, the image's resolution taken into account),
  `keep_aspect_ratio`, `fit_to_cell` (`stretch` or `keep_aspect_ratio`), `url` and `tip`,
  `decorative` and `object_movement`.
- Textboxes: `align_horizontal`, `align_vertical` and `text_direction`; border keys
  `line_width`, `line_dash_type`, `line_transparency` and `show_line`; fill keys
  `fill_transparency`, `show_fill`, `fill_pattern` and `fill_gradient`; also `url` and
  `tip`, `text_link` (show a cell's value), `object_movement`, and `strikethrough` in `font`.
- Comments: `visible`, `width`, `height`, `font_name`, `font_size`, `bg_color`,
  `show_author_prefix` and `alt_text`.
- `table_options`: a new keyword argument of `df_to_xlsx` and `dfs_to_xlsx`, and a
  per-sheet option, for the Excel table that `table_style` writes: `total_row`, with
  `columns` mapping a column name or pattern to a `total_function` (`average`, `count`,
  `count_nums`, `max`, `min`, `std_dev`, `sum`, `var`, or a formula starting with `=`) or
  a `total_label`; `banded_rows`, `banded_columns`, `first_column`, `last_column`,
  `autofilter` (a table without filter buttons) and `alt_text` / `alt_text_title`. It
  needs a table: without `table_style`, or with `header=False`, it is refused rather than
  ignored. The total row is counted wherever the frame's extent matters: the next frame
  on the sheet, the room below `startrow`, the capped autofit, and pivot tables, whose
  source stops above it; a cell write into it is refused. The `(rows, columns)` a call
  returns does not count the total row. A total is a formula with a cached result of 0,
  which Excel recalculates on opening. A `sum`, `average`, `max` or `min` total takes the
  format of the column's values, so a total of a date column shows a date and a total of a
  `column_formats` currency column shows currency; a count, `std_dev`, `var`, a formula of
  your own and a label stay unformatted. A named function on a column whose header holds
  `@` is refused, since the writer does not escape it; in a formula of your own an `@` is
  taken only in a string, a quoted sheet name or escaped as `'@`. An empty `total_label`,
  `alt_text` or `alt_text_title` is refused. Each frame has its own table, so the option is
  set per entry, and `'table_options': {}` in an entry's options switches the
  workbook-wide one off for it; `constant_memory=True` skips it with the table. The shapes are `TableOptions`, `TableColumnOptions` and `TableTotalFunction` in
  `xlsxturbo.types`.
- Hyperlinks: an entry may be a dict `{'cell', 'url', 'text', 'tip', 'format'}`, adding a
  screen tip and a cell format. Tuples are unchanged and the two forms can be mixed.
- Sparklines: `show_empty_cells_as` (`gaps`, `zero` or `connected`), with the names of the
  chart key of the same name.
- New shapes in `xlsxturbo.types`: `ChartFont`, `ChartLine`, `ChartFill`,
  `ChartElementFormat`, `ChartMarkerOptions`, `ChartDataLabelOptions`,
  `ChartTrendlineOptions`, `ChartErrorBarsOptions`, `ChartAxisOptions`, `ChartUpDownBars`,
  `ChartDataTableOptions`, `ChartCombineOptions`, `ConditionalIcon`, `HyperlinkOptions`,
  `ImageDataOptions`, `ObjectMovement`, `TextboxGradientFill` and `TextboxPatternFill`.

### Fixed
- A `formula_columns` template that ends with an array constant, such as
  `'=SUM(A{row}*{1,2})+{3}'`, keeps its closing brace. It was written without it, and
  Excel offered to repair the file (rust_xlsxwriter strips a trailing `}`; reported
  upstream).

### Changed
- The message for an unknown key in a chart, series, comment or hyperlink entry lists the
  new keys in its "Valid:" part. The exception classes are unchanged.
- A hyperlink entry given as a dict with an unknown key raises `ValueError`
  (`ConfigurationError`) where any dict raised `TypeError` before, because a dict is now a
  valid entry. A dict without `cell` or `url` still raises `TypeError`
  (`ConfigurationTypeError`).

## [1.14.2] - 2026-12-06

### Fixed
- Cell text that looks like rich-string XML, such as `<r>abc</r>`, is saved as text. It
  previously read back as an empty or shortened string, because rust_xlsxwriter copied
  it into the file unescaped (fixed in rust_xlsxwriter 0.105.0). Header names and CSV
  values were affected too; the constant-memory path was not.

### Changed
- rust_xlsxwriter 0.105.0. Its other fixes concern options xlsxturbo does not expose
  (Excel 2010+ icon sets, row grouping, shape and chart fonts).
- Patch updates of the terminal-colour crates the command-line binary uses (anstyle
  family), which bring in windows-sys 0.101.0.

## [1.14.1] - 2026-12-02

### Changed
- rust_xlsxwriter 0.104.0 and zip 9.9.0. The new rust_xlsxwriter release only adds custom
  ribbon UI, which xlsxturbo does not expose.
- CI and the release workflow install only Python packages uploaded at least 3 days ago
  (`PIP_UPLOADED_PRIOR_TO`, with a pinned pip that honours it), and Dependabot waits 3 days
  before proposing a pip or cargo update. The release wheels are built with the exact
  maturin that CI tests (`requirements-build.txt`, 1.16.0) instead of the newest release
  at build time.

### Fixed
- Pandas complex values retain their imaginary component as text, including in
  constant-memory mode and beside float columns. They previously became real numbers
  unless an integer column happened to select a different row iterator.
- A final timestamp that rounds into year 10000 is saved as text. It previously
  produced an out-of-range Excel date. CSV and DataFrame exports now reject
  input beyond Excel's grid even when the last out-of-bounds field is empty.
- A text edit to a table header now updates its table column name too. Previously the
  worksheet and table could disagree. A non-text or empty final header, a duplicate
  name or a merged header raises `ConfigurationError` before the file is saved.
  Table names are shortened to Excel's 255 UTF-16-unit limit and checked again
  for a cell-reference collision after truncation.
- Lowercase chart references and quoted sheet names containing an exclamation mark
  retain their category labels. Exact-match conditional formats distinguish literal
  quote characters and empty text from Excel formula syntax.
- Reading per-sheet options from a dict subclass preserves its keys. An absent
  option inherits the workbook default even if the dict defines a missing-key factory.
- An inaccessible symlink target raises `FilePermissionError` and leaves the link
  intact. Other resolution failures retain their OS error. Saving below a regular
  file now reports the OS error instead of a missing directory. Short stream writes
  copy bounded chunks on retry.
- Manual release runs build and test even on a tag, and only a tag push can publish.
  Release checks require nonempty artifacts and generate an SBOM for each wheel target.
  The older-major CI jobs verify the installed DataFrame library major.
- Executable documentation examples write under the test directory. The Excel checker
  reports a lost COM connection as inconclusive (exit 2).

## [1.14.0] - 2026-11-23

### Added
- `pivot_tables`: native Excel pivot tables over the frame they are given with, on the
  frame's own sheet (`'F3'`) or on another sheet (`'Summary!A3'`), which is created when
  the workbook has none of that name. Row, column, filter and value fields, the eleven
  value functions, captions, number formats, the style gallery, the three layouts and the
  grand totals. Works under `constant_memory`. Excel builds the table when the file is
  opened. A mistake is refused before anything is written, as `ConfigurationError`:
  among others a value field caption equal to a column name, and a `cells`,
  `hyperlinks`, `merged_ranges`, `rich_text` or `checkboxes` entry that writes into the
  header row of a frame a pivot table reads. See [Pivot tables](https://tstone-1.github.io/xlsxturbo/pivot-tables/).

### Fixed
- A `decimal` validation with a `min` or `max` beyond Excel's largest number,
  9.99999999999999E+307, gave a workbook Excel refused to open, with no error from the
  export. `validations={"n": {"type": "decimal", "max": sys.float_info.max}}` and
  `"max": 1e308` wrote the bound as given. Such a bound now raises `ConfigurationError`;
  leave the bound out for a one-sided rule. A bound up to 9.99999999999999E+307 is
  written as before.
- The release workflow uploads to PyPI only after the SBOM job has succeeded, so a failed
  SBOM job can no longer leave a PyPI release without a GitHub Release.
- `scripts/coverage_report.py` exits 1 when the report succeeded but the uninstrumented
  build could not be restored.
- `scripts/excel_open_check.ps1` reported a workbook Excel was still busy with as
  `REFUSED`, skipped a path that matched nothing and exited 0, and exited 1 when Excel
  could not be started. It now retries a busy call and reports `BUSY`, and exits 2
  whenever it could not check; a file name with `[` or `]` is found.
- Documentation: the `except ValueError` example in the errors page used a call that
  raises a `TypeError`; the rich-text option list named `bg_color`, which is not accepted,
  and left out `font_name`; formula columns beside a table are sized by `column_widths`
  and `autofit`; a CSV cell `Inf.` stays text; an all-timedelta frame in nanoseconds is
  written as a number; a per-sheet `None` switches off only value options such as
  `table_style`, a dict or list option needs `{}` or `[]`; the capability matrix stated a
  fixed count of constant-memory options.
- A control character such as U+0001, U+000B or U+001F, or U+FFFE or U+FFFF, in a sheet
  name, a font name, a number format, a validation title or message, a hyperlink, a
  textbox or an image alt text gave a workbook Excel refused to open. It is now written in
  Excel's escaped form. U+0000 in a sheet name, which Excel does not allow, now raises
  `ConfigurationError` instead.
- A sheet or table named with literal `_xHHHH_` text, such as `_x000D_`, kept that text
  only in the cells: Excel read the name as an escaped character. It is now escaped.
- A sheet named `TRUE` or `FALSE` (any case) with `autofilter=True` gave a workbook Excel
  refused to open, because the filter range named the sheet without quotes.
- A table column name with a tab, a carriage return, another control character or
  `_xHHHH_` text is now written into the table instead of being refused. 1.13.2 refused
  these because the writer could not express them; rust_xlsxwriter 0.103.0 can. A name
  longer than 255 characters is still refused.

### Changed
- rust_xlsxwriter 0.103.0, which brings the fixes above (upstream #216, #217) and pivot
  tables.
- The `chrono` crate is no longer a dependency. It is unmaintained
  ([RUSTSEC-2026-0543](https://rustsec.org/advisories/RUSTSEC-2026-0543)), and xlsxturbo
  used it only to check a date, count days and match the ten date and datetime patterns
  of CSV type detection. That code is now in the project (`src/parse/civil.rs`). Output
  does not change: before `chrono` was removed, both ran side by side over all
  191,491,529 dates of the accepted year range, 899,496 times of day, 43 million
  timestamps and 80 million generated texts, and every result was identical to the bit.
  17 other crates that only `chrono` needed left the build, and
  `THIRD-PARTY-LICENSES.md` is shorter by those.

## [1.13.2] - 2026-11-13

### Fixed
- A `table_style` on a frame with a column name the table writer cannot express gave a
  workbook Excel refused to open. Such a name holds a tab, a carriage return or another
  control character, contains text of the form `_x000D_`, or is longer than 255
  characters. The call now raises `ConfigurationError` (a `ValueError`) that names the
  sheet, the column and the reason. A line feed in a column name is unaffected, and so is
  the same column name on a sheet without a table. This is a repair under the
  documented-contract exception of the
  [stability policy](https://tstone-1.github.io/xlsxturbo/stability/).

## [1.13.1] - 2026-11-10

### Fixed
- A `decimal` validation with only `min` or only `max` wrote the largest float as the
  missing bound, and Excel refused to open the workbook. A single bound is now written as
  a one-sided rule ("greater than or equal to" / "less than or equal to"). `whole_number`
  and `text_length` with one bound also write a one-sided rule now, where they wrote a
  range up to the type's limit.
- A missing duration (`NaT`) in a pandas frame whose columns are all timedeltas is now an
  empty cell; it was written as the text `NaT`. The same holds for a numpy
  `timedelta64('NaT')` in an object column. The text of a present duration is unchanged.
- `conditional_formats` and `validations` were not checked at all on a DataFrame without
  data rows. An unknown type or key, a bad value and a pattern that matches no column now
  raise `ConfigurationError` on an empty frame as on a populated one.
- The type stub now gives `compression_level`, `startrow` and `freeze_panes` the defaults
  the functions really have (`None`, meaning level 6, row 0 and no freeze), so a type
  checker no longer refuses an explicit `None` that the runtime accepts. `ExportOptions`
  follows.

  The fixes below are repairs under the documented-contract exception of the
  [stability policy](https://tstone-1.github.io/xlsxturbo/stability/): each call wrote
  something other than what was asked for, and now raises `ConfigurationError` (a
  `ValueError`) instead.
- `validations={"col": {"type": "decimal"}}` with neither `min` nor `max` is refused. It
  wrote a workbook Excel could not open. `whole_number` and `text_length` without bounds
  are unchanged.
- A `list` validation value containing a comma is refused, with the item's index in the
  message: Excel split it into several dropdown entries. An empty `values` list is
  refused too; it wrote a dropdown with no entries.
- A fixed scale (`data_bar`, `2_color_scale`, `3_color_scale`) with `min_value` greater
  than `max_value` is refused. Equal bounds are still accepted.
- A single-value `cell` rule with `value=True` or `False` is refused. It was written as
  the number 1 or 0. The message for a wrong `value` type now names the type it got.
- A cell reference containing a non-ASCII letter is refused. `ß1` was accepted as `SS1`,
  and a dotless i or a long s as `I1` or `S1`, which put the comment, image or cell in a
  different place than the key said.

### Changed
- The release workflow checks that the tag matches the version in `pyproject.toml` and
  `Cargo.toml`, and that `CHANGELOG.md` has a section for it, before any wheel is built
  or uploaded. Before, the changelog check ran after the upload to PyPI.
- `scripts/coverage_report.py` puts an uninstrumented build back into the venv when it
  finishes, also after a failure, and no longer leaves `default_*.profraw` files in the
  repository root.
- zip 9.3.0 -> 9.5.0, which adds `zeroize` and `constant_time_eq` to the crates linked
  into the extension; both are named in the bundled license notice.

### Documentation
- The duration section of DataFrame export states what is written for each frame shape,
  unit and library, and its conversion advice divides by one day, which `[h]:mm:ss` needs.
- The performance page names the three tables that are put together from several
  benchmark runs; it said every table was printed by a script.

## [1.13.0] - 2026-11-05

### Added
- `min_value` and `max_value` on `data_bar`, `2_color_scale` and `3_color_scale` conditional
  formats fix the ends of the scale to numbers. Before, each column scaled from its own
  lowest to its own highest value, so bars in neighbouring columns could not be compared.
  `ConditionalFormat` already declared both keys, so a type checker accepted them on these
  types while the runtime raised `ConfigurationError` (#67).

### Fixed
- `header_format` now applies to the header row of an Excel table. With `table_style` set,
  the header cells came out unformatted, with no error or warning: rust_xlsxwriter's
  `add_table` rewrote the header row without the format. The format now goes onto each
  table column (#66).

### Removed
- **Python 3.10 support.** It reached upstream end of life in October 2026. `pip` handles
  the drop without any action on your part: a 3.10 interpreter resolves to 1.12.2, which
  stays on PyPI and keeps working. Move to 3.11 or newer to receive further releases. As
  with 3.9 in 1.1.0, a dropped Python version is a minor release under the
  [stability policy](https://tstone-1.github.io/xlsxturbo/stability/).

  By the end, the 3.10 CI legs tested older libraries rather than this one: the current
  pandas, polars and numpy publish no 3.10 wheels, so those legs ran pandas 2.3.3, polars
  2.0.0 and numpy 2.2.6 while every other leg ran pandas 3.1, polars 2.1 and numpy 2.4 or
  newer.

### Changed
- Wheels are now `abi3-py311` rather than `abi3-py310`; one wheel per platform still serves
  every supported version, 3.11 through 3.15.
- CI runs the test suite on Python 3.11, 3.12 and 3.15 on Linux and on 3.11 and 3.12 on
  Windows and macOS, where it ran 3.10 before.
- `benchmarks/benchmark.py` rotates the order of the compared libraries by one place per
  run. Before, xlsxturbo always ran first and pandas + openpyxl always last.
- New `benchmarks/benchmark_compression.py` and `benchmarks/benchmark_threads.py` generate
  the compression-level and thread-scaling tables on the performance page, which were
  measured by hand before. Each checks that every output holds the same workbook. The
  thread script times `csv_to_xlsx` beside `df_to_xlsx`, so the claim that the CSV path
  scales further across threads is now measured.
- `benchmarks/benchmark_parallel.py` checks that both modes write the same workbook and
  has a `--markdown` output.
- The performance page is re-measured with xlsxturbo 1.12.2, polars 2.1.0 and pandas 3.1.0.
  A new section compares every supported Python (3.11-3.15) on four machines. xlsxturbo's
  time varies by at most 4% between them, while the other libraries are 9-13% faster on
  3.15 than on 3.14 on Windows and 0-4% on macOS.

## [1.12.2] - 2026-10-29

### Fixed
- Interleaved frames on different sheets now validate automatic table names in worksheet
  order. Valid exports previously rejected as duplicate names now succeed; actual
  collisions now raise `WorkbookValidationError` before saving instead of `FileError`.
- Conditional-format numeric thresholds now reject NaN and infinity with
  `ConfigurationError` instead of serializing them as non-numeric formula tokens.
- Corrected the `ExportOptions.as_sheet_options()` docstring's stale option count.

Fixed upstream in rust_xlsxwriter 0.102.0, taken with the update:
- A text rule in `conditional_formats` (`contains`, `begins_with`, ...) whose value held a
  double quote wrote an invalid formula, and one with non-ASCII text used the wrong length.
- Conditional format rule priorities now follow the order the rules were given in when
  ranges repeat.
- Placing many comments, images or charts on a sheet with `row_heights` or `column_widths`
  took quadratic time.

### Changed
- Removed the Python release SBOM that inventoried generator tooling rather than the
  released package. The Rust dependency SBOM remains attached to releases.
- pyo3 0.29.3 -> 0.30.1, zip 9.0.5 -> 9.1.3, rust_xlsxwriter 0.101.0 -> 0.102.0.

## [1.12.1] - 2026-10-21

### Fixed
- `constant_memory=True` with a temporary folder the process may not write raised a plain
  `FileError` with no `errno`, so `except PermissionError` missed it. It now raises
  `FilePermissionError` with `errno` `EACCES`, like every other refused write. A temporary
  folder that does not exist stays `FileError`, now with `errno` `ENOENT`. Fixed upstream in
  rust_xlsxwriter (#213), taken with the update to 0.101.0.

### Changed
- rust_xlsxwriter 0.100.0 -> 0.101.0.

## [1.12.0] - 2026-10-19

### Added
- `compression_level`, the zip compression of the saved file, from 1 (fastest, largest)
  to 9; the default stays 6. Accepted by `df_to_xlsx`, `dfs_to_xlsx`, `csv_to_xlsx` and
  `ExportOptions`, and by both commands as `-c` / `--compression-level`. Level 1 made a
  100,000-row `df_to_xlsx` 28% faster and `csv_to_xlsx` 34% faster, for a file 68% larger;
  level 5 was 12-16% faster for a file 0.2% larger. A level outside 1 to 9 raises
  `ConfigurationError`, a value that is not an integer `ConfigurationTypeError`. It is a
  workbook option, so a per-sheet options dict refuses it.

## [1.11.1] - 2026-10-19

### Fixed
- Comments with more than one author named the wrong author: three notes by Zed, Amy and
  Zed were written as Author, Zed and Author. Each note now names its own author.
  The defect was in rust_xlsxwriter (upstream #198), fixed by the update to 0.100.0.
- `constant_memory=True` with no writable temporary folder (a `TMPDIR`, `TEMP` or `TMP`
  pointing at a folder that does not exist) crashed with `PanicException`, which
  `except Exception` does not catch. It now raises `FileError`, naming the folder.

### Changed
- rust_xlsxwriter 0.99.1 -> 0.100.0, which also moves the zip crate from 8.6 to 9.0.

## [1.11.0] - 2026-10-13

### Added
- Several entries of `dfs_to_xlsx` may name the same sheet. Each writes its frame at its
  own `startrow`, so small tables that belong together can share a sheet. Every frame
  starts in column A. Tables, formats, formula columns, conditional formats and
  validations belong to the frame that asks for them. `autofit`, `freeze_panes`,
  `tab_color`, `column_widths` and `row_heights` describe the whole sheet and are set by
  its first entry; a later entry that sets one raises `ConfigurationError`. A keyword
  option addressed by cell reference, such as `cells` or `images`, is applied once per
  sheet. With `constant_memory=True` the frames of a sheet are listed from top to
  bottom. (#53)

- `FilePermissionError`, a `FileError` that is also a `PermissionError`. It is raised
  in place of a plain `FileError` when the operating system refuses the read or write
  (`EACCES` or `EPERM`): an output workbook that is open in Excel on Windows, a folder
  the process may not write to, a CSV input it may not read. An `except PermissionError`
  written around `pandas.to_excel` now also catches the same failure from xlsxturbo.
  Handlers for `FileError`, `OSError` and `ValueError` are unaffected, and `errno` is
  set as before. (#54)
- `FrameOverlapError`, raised when two frames on one sheet share a row. See below.

### Changed
- Two `dfs_to_xlsx` entries with the same sheet name raised `FileError` during the save.
  The name is now valid. What is still refused is two frames that share a row: that
  raises `FrameOverlapError` before anything is written, naming both entries and their
  rows. Two entries without a `startrow` both start in row 1, so this is what a repeated
  name without an offset raises. `FrameOverlapError` is a `WorkbookValidationError` and,
  for compatibility, also a `FileError`: an `except FileError`, `except OSError` or
  `except ValueError` around such a call catches it as before. Its `errno` is `None`. (#53)

## [1.10.0] - 2026-10-13

### Added
- `freeze_panes` also takes `(row, col)`: the zero-based top-left cell of the scrolling
  area, as XlsxWriter's `freeze_panes(row, col)` takes it. `(1, 1)` keeps the header row
  and the first column in view. `True` keeps its meaning. A tuple is taken as given, also
  with `header=False`; a position outside the grid is refused by name. (#49)
- `tab_color` in `df_to_xlsx` and `dfs_to_xlsx` (also per sheet): the colour of the sheet
  tab, as `'#RRGGBB'` or a named colour. A per-sheet `None` removes a workbook-wide
  colour. A colour that cannot be read is refused. (#50)
- `autofilter` in `df_to_xlsx` and `dfs_to_xlsx` (also per sheet): filter buttons on the
  header row of a plain range, with no Excel table. The filter covers the header and the
  data rows, formula columns included, and follows `startrow`. Together with a
  `table_style` or with `header=False` it raises `ConfigurationError`. (#51)
- The dict-valued options accept any mapping, for example a `types.MappingProxyType`,
  and the list-valued ones any sequence, for example a tuple: `merged_ranges`,
  `hyperlinks`, the segment lists in `rich_text` and a rule list in
  `conditional_formats`. Each is read in its own order. A string is still refused where
  a list is expected. (#52)

### Changed
- The dict-valued options are annotated `Mapping` and the list-valued ones `Sequence`, in
  the stubs, in `SheetOptions` and in `ExportOptions`; `sheets` in `dfs_to_xlsx` is a
  `Sequence` too. A variable annotated with a narrower type, such as `dict[str, str]`
  for `cells` or `list[tuple[str, str]]` for `hyperlinks`, now passes a strict type
  checker. `column_widths` is declared as three mappings, so `dict[int, float]` and
  `dict[str, int]` pass as well. (#52)
- With `autofit=True` and a `column_widths` `'_all'` cap, a header that carries a filter
  button (from a `table_style` or from `autofilter=True`) is fitted about 2.3 characters
  wider, to leave room for the button. In Excel an all-capitals header such as
  `PRODUCT_CATEGORY_ID` lost its last character behind the button before and now shows
  in full. Existing files with a table and such a cap get slightly wider columns where
  the header is the longest entry. The cap still applies. The fit counts characters, so
  a header of very wide letters can still be cut.
- `freeze_panes`, `autofilter` and `tab_color` work with `constant_memory=True`.
  `freeze_panes` was skipped there with a warning before, although it never needed a
  second pass over the rows.
- A non-string name or reference in `defined_names` raises `ConfigurationTypeError`
  naming the entry. It raised a plain `TypeError` before; `ConfigurationTypeError` is a
  `TypeError`, so existing handlers still catch it.

## [1.9.0] - 2026-10-13

### Added
- Python 3.15 is supported. The published `abi3` wheel already installs and runs on it;
  this adds the trove classifier and the row on the stability page, and CI now runs the
  suite on 3.15 in place of 3.14.
- The test suite runs against polars 2. The test range is `polars>=1.44.2,<3`, and one CI
  leg stays on polars 1. On Python 3.15 polars 1.44.2 cannot build a datetime column, so
  use polars 2.0 or newer there; the stability page has the detail.

### Changed
- Rust dependencies refreshed; the wheels are built with pyo3 0.29.3.

## [1.8.0] - 2026-09-30

### Added
- `startrow` in `df_to_xlsx` and `dfs_to_xlsx` (also per sheet): the zero-based row of
  the header, as in pandas' `to_excel`, leaving the rows above free for a title or notes
  written with `cells`, `merged_ranges` or `rich_text`. The table, freeze panes, formula
  columns, conditional formats and validations move with the frame; cell references and
  `row_heights` stay absolute. Works with `constant_memory=True`. A frame that does not
  fit below the offset is refused before anything is written. The migration guide has a
  `to_excel(startrow=...)` example.
- `benchmarks/benchmark.py --styled` runs an equivalent-output workload: every writer
  produces the same Excel table, number formats and column widths, and each output is
  checked for them as well as for its values. The default workload lets each library
  write its own defaults, which differ in styling. Every report now names its workload.
- `docs/performance.md` publishes styled and default results with peak memory, all
  measured under the cell-by-cell output check. The README quotes the styled ratios
  (3.6x / 6x / 8.6x) and no longer calls the ratios stable across systems.
- The README shows writing to an `io.BytesIO`, and says that the finished file is held
  in memory, including with `constant_memory=True`.

## [1.7.0] - 2026-09-29

### Added
- Benchmarks support mixed, numeric and string workloads, plus an optional isolated
  peak-memory measurement on macOS/Linux.
- `output_path` in `df_to_xlsx`, `dfs_to_xlsx` and `csv_to_xlsx` accepts a binary
  file-like object (`io.BytesIO`, a file opened `"wb"`, a web response body) as well as
  a path, for downloads and uploads that need no temporary file. The workbook is
  serialised in memory during the save and written to the object only once the save
  has succeeded, so conversion/save failures write nothing. Delivery errors may
  leave partial bytes in the writer. A text stream is refused with
  `ConfigurationTypeError`. `xlsxturbo.types` gains `BinaryWriter` and `OutputTarget`
  to annotate it.
- `pip install xlsxturbo` now installs an `xlsxturbo` command, and `python -m xlsxturbo`
  runs it. It converts a CSV file with the same options, output and exit codes as the
  Rust binary that source builds produce, which the wheel has never contained. The
  command's options and exit codes are covered by the stability promise.
- A migration guide (`docs/migrating.md`) with side-by-side examples for pandas
  `to_excel`, XlsxWriter, openpyxl and `polars.write_excel`, and a table of every
  difference in output. Every example runs in the test suite, and each converted
  workbook is compared with the original by cell value and, for the formatting
  examples, by number format, header style, freeze pane and table style.

### Fixed
- Explicit blank `cells` overrides now clear existing DataFrame values without
  requiring a format. Previously `None`, empty strings and missing/non-finite values
  silently kept the old value when no format was supplied, contrary to the documented
  overwrite contract.
- Binary `io.RawIOBase` outputs now raise `FileError` with `errno.EAGAIN` when
  `write()` returns `None` (would-block), instead of reporting success without delivering
  the archive. Response-style writers may still return `None` to accept all bytes.
- Conditional formats now reject `font_size`, `align_horizontal`, `align_vertical`
  and `wrap_text`, which were accepted but never written into the rule. As with
  `font_name` and `quote_prefix`, explicit `None` remains an absent value. The type
  annotations now match the supported properties; ordinary cell formats are unchanged.
- Validation titles are now written and type-checked even without a matching message;
  previously title-only options were silently ignored. Decimal bounds reject NaN and
  infinity, and whole-number bounds reject booleans instead of treating them as 0/1.
  These repairs and the conditional-format and blank-cell repairs above restore the
  existing contracts under the documented-contract exception in `docs/stability.md`.
- Migration-example tests now declare their PyArrow dependency in the CI/release test
  requirements, so the pandas-to-polars examples also run outside the development venv.
- Benchmarks compare every generated cell outside the timed write, detecting missing
  interior values even when worksheet dimensions match. Failed runs remain visible
  with counts and errors, missing measurements are not fabricated, and any failed run
  or warmup returns a nonzero exit status.
- The rich-text roadmap now lists the supported `font_name` key instead of `bg_color`.
- The option-shape table in `docs/api-reference.md` said `column_widths`,
  `column_formats` and `formula_columns` are all keyed by column index, name or
  pattern. `column_widths` takes an index or `"_all"`, `column_formats` a name or
  pattern, and `formula_columns` the name of the column it adds.

## [1.6.0] - 2026-09-24

### Added
- A reusable `format` dictionary for individual cell writes, supporting the full
  column-format style vocabulary. Existing shorthand fields take precedence.

### Fixed
- A date or datetime written with a format that sets no `num_format` now keeps its
  date number format. Before, any format replaced it: `column_formats={"d": {"bold":
  True}}` on a date column, or a `cells` entry with `format`, `font_name` or another
  styling key, wrote every date as a bare serial (`46289` for 2026-09-24) with the
  `General` format. This contradicted the documented "formatted as date" behaviour, so
  it is repaired under the documented-contract exception in `docs/stability.md`. An
  explicit `num_format` is still used as given.
- `rich_text` segments now reject `bg_color`. A segment is an inline run, which has no
  fill in the file format, so the key was accepted and written nowhere, although the
  docs say keys that cannot render are rejected. It is still accepted by every
  cell-level format.
- `font_size` in any format, a textbox font `size` and a sparkline `line_weight` are
  refused when NaN, infinite or negative, and sparkline `custom_max`/`custom_min` and
  image `scale_width`/`scale_height` when NaN or infinite. rust_xlsxwriter wrote these
  into the XML as given (`<sz val="NaN"/>`, `lineWeight="NaN"`). Large finite values
  are still written through, as for `row_heights`.
- An explicit `None` for `font_name` or `quote_prefix` in a conditional format is now
  treated as absent, as it is everywhere else, instead of being refused.
- Two failures now name the option key that caused them: a `cells` key beyond Excel's
  grid (`cells['ZZZZ1']: ...`) and an image file that cannot be opened
  (`images['C3']: Failed to load image ...`). The exception classes are unchanged.
- CSV write errors report a 1-based row and column, like CSV parse errors.
- Type annotations for `cells` values include `None`, `date` and `datetime`, which
  the runtime has always accepted.

## [1.5.1] - 2026-09-18

### Changed
- Update rust_xlsxwriter to 0.99.1. Its fix for formats dropped from dynamic-array
  formulas does not change xlsxturbo output: `formula_columns` writes formulas
  without a cell format.
- Raise the polars floor in the test requirements to 1.44.2.

### Fixed
- `scripts/gen_third_party_licenses.py` now reads cargo-about's output through
  `--output-file`. cargo-about 0.9 on Windows refuses to write to a redirected stdout
  when PowerShell is a parent process, which stopped the license notice from being
  regenerated there.

## [1.5.0] - 2026-09-13

### Added
- `font_name` in header, column, merged-range and rich-text formats, and individual
  cell writes.
- `quote_prefix` in header, column and merged-range formats, and individual cell
  writes. It sets Excel's quote marker without changing the stored value or type.

## [1.4.1] - 2026-09-06

### Fixed
- Preserve pandas integer values when a DataFrame mixes integer columns with
  floating-point or complex columns, or signed and unsigned integer columns. Shared
  array conversion could previously round large integers before the Excel precision
  safeguard saw them.
- Report filesystem errors encountered while reading CSV records as `FileError`
  with an available `errno`, instead of classifying them as configuration errors.
  **Handler compatibility:** these failures previously raised `ConfigurationError`.
  Handlers catching only `ConfigurationError` or `OptionError` must now catch
  `FileError`; existing `ValueError` handlers continue to work. Malformed CSV text
  still raises `ConfigurationError`.
- Interleave sequential and parallel CSV benchmark measurements to reduce timing
  bias from running each mode in a separate block.
- Sparse `ExportOptions` bundles now preserve omitted fields through `deepcopy`
  and pickle round trips, including transport to worker processes. Previously these
  operations caused every unset field to be forwarded as an invalid option value.
- Clarified that frozen option bundles share mutable nested values, that importing
  option types requires the installed extension, and that output creation timestamps
  prevent whole-file byte reproducibility. Corrected the hyperlink option shape
  and the release checklist to refresh, rebuild and stage the versioned artifacts.
- **A test compared two exports byte for byte including the timestamped archive part, so it
  failed whenever the two writes straddled a second boundary.**
  `test_bundle_and_keywords_produce_identical_bytes` iterated every member of both archives,
  and `docProps/core.xml` records the creation time at one-second resolution — the one part
  `docs/stability.md` and `TestGeneratedFileDeterminism` already name as non-reproducible.
  Two exports take about 2 ms, so the flake fired rarely; it failed both Windows CI legs of
  a Dependabot PR on 2026-09-03, where the exports landed at `:20` and `:21`. The part is
  now excluded, with a guard that fails if it ever leaves the archive so the exclusion
  cannot quietly stop comparing anything. `TIMESTAMPED_PART` moved to `tests/helpers.py`,
  so the two tests that care about it share one definition. Test-only; no library behaviour
  changed.

### Changed
- Clarified the stability policy's narrow exception for fixes that restore the
  pre-existing documented contract, with regression tests and explicit release notes.
- Refreshed compatible Rust and development dependencies and regenerated the
  bundled third-party license notice.

## [1.4.0] - 2026-09-02

### Fixed
- **CSV integers too large for `i64` are written as text instead of being silently
  rounded.** `parse_value` tried `i64` and fell straight through to `f64`, which parses any
  run of digits, so a CSV cell `12345678901234567890` reached the workbook as
  12345678901234567000 and a digit string long enough to parse as infinity reached it as an
  empty cell. Both contradicted the documented guarantee — kept all along on the DataFrame
  path — that integers above 2^53 are written as text. Values within `u64` are canonicalised
  (a leading `+` or leading zeros are dropped, as the `i64` arm already did); past that the
  caller's digits are written through unchanged. A test in `src/parse/boundaries.rs` had
  accepted the rounded float as long as it was "large", so it could not see the defect; it
  now compares digits. The new property test's generator was shown to reach the boundary:
  its minimal failing input under mutation is 21 digits long.
- **Option failures name the option, and the key inside it, in the documented
  `<feature>['<key>']: <message>` form.** The parsers under `src/parse/` take a value rather
  than an option name, so naming the option is the caller's job, and 29 call sites across
  `conditional_formats`, `charts`, `validations`, `header_format`, `column_formats`,
  `rich_text`, `merged_ranges`, `comments`, `hyperlinks`, `images`, `checkboxes`,
  `textboxes`, `sparklines`, `formula_columns`, `column_widths` and `cells` were not doing
  it. A `conditional_formats` dict holding two entries answered `Unknown criteria 'bogus'`
  with no indication which entry was meant; a `header_format` with three colour keys
  answered `Unknown color: nope` for any of them. The existing sentence is unchanged and
  only prefixed, so `except` clauses and message matching on the old text keep working.
- **A failure opening a CSV input now names the path.** It read `Failed to open input file:
  No such file or directory (os error 2)` — every word true, and none of it telling a caller
  who built the path from parts what was actually opened. The save side has always named its
  path. A failure setting a row height likewise names the row.
- **A DataFrame with rows and no columns no longer writes a phantom one-column table.**
  `pd.DataFrame(index=range(3))` with a `table_style` produced a table over `A1:A4` carrying
  the writer's generated header `Column1` — a column nobody asked for in a sheet that holds
  nothing else. The table gate checked the row count and not the column count.
- **`df_to_xlsx`'s docstring documented 25 of its 26 parameters.** `header_format` was
  absent entirely, and `table_name` sat six entries away from where `dfs_to_xlsx` lists it.
  Found by a new parity guard, not by reading. The two `Args:` blocks now list the same
  options in the same order, and `tests/test_api_surface.py` keeps them that way.
- **`help(WorkbookValidationError)` named one of its two raise sites.** It still said "Its
  one raise site is the pre-check that rejects two sheets claiming the same table name"
  after 1.3.0 added the defined-name collision check, which `docs/errors.md` already
  documented correctly — the second time this docstring has gone stale by counting raise
  sites. It now names the subjects instead, and a test asserts both are named.
- **The `Raises:` sections said `ValueError`.** `ConfigurationTypeError` is a `TypeError`,
  so the line had been incomplete since 0.19.0; they now point at `XlsxTurboError` and its
  subclasses, and at the errors page. Two "see README" pointers, for the validation type
  aliases and the conditional-format icon names, point at the docs pages that carry those
  lists — the README stopped carrying them in the 0.19.0 split. `docs/errors.md`'s
  unknown-key example matches the message the code actually produces.
- `docs/api-reference.md` said `df_to_xlsx` and `dfs_to_xlsx` return `None`. They return
  the rows and columns written — `tuple[int, int]` and `list[tuple[int, int]]`, the header
  row counted when `header=True`. The `ChartOptions` example on the same page used
  unqualified ranges (`"B2:B10"`), which the library refuses; it now uses sheet-qualified
  ones and says why. And the page documented "Six classes" and drew an exception tree
  without `OptionError`: there are seven, and `OptionError` is the one most callers should
  catch, since it is what makes `except OptionError` mean "anything wrong with what I
  passed".
- **`THIRD-PARTY-LICENSES.md` named the wrong version of five crates since 1.3.0, the
  writer itself among them.** The release commit refreshed `Cargo.lock` (`rust_xlsxwriter`
  0.98.2 -> 0.99.0, which was the release's subject; `cc` 1.4.3 -> 1.4.4, `log` 0.4.33 ->
  0.4.34, `either` 1.17.0 -> 1.18.0, `crc32fast` 1.5.0 -> 1.5.1) without regenerating the notice,
  and the guard in `tests/test_third_party_licenses.py` compared crate names only, so a
  version bump was invisible to it; the generator's own `--check`, which would have seen
  it, runs in no CI job. The notice is regenerated, the guard now compares versions against
  what `Cargo.lock` resolves, and `AGENTS.md` says to regenerate after `cargo update`.
- `docs/formatting.md` documented `border_*` as string-only (they take a bool too), omitted
  `center_across` and `distributed` from the horizontal alignments and `justify` and
  `distributed` from the vertical ones, and described merged-range formats as font-only
  when they accept the whole `header_format` set. Every accepted value in the corrected
  lists was measured against the library, not read off the source.

### Changed
- **`df_to_xlsx` and `dfs_to_xlsx` release the GIL while writing the archive.** Serialising
  and compressing the workbook touches no Python object, and it measured as the larger half
  of a call — so holding the interpreter lock across it meant threaded exports did not run
  in parallel at all. Four threads now finish a batch in about 43% of single-threaded wall
  time, against 98-102% before, measured on the 32-core machine `docs/performance.md`
  describes; single-threaded cost is unchanged. The gain plateaus near 2.3x because reading
  values out of the DataFrame still holds the GIL and cannot be detached. `csv_to_xlsx`
  already released the GIL for its whole conversion and is unaffected. No API change, and
  nothing to opt into.

  `tests/test_concurrency.py` pins both halves: that concurrent writes off one shared frame
  produce correct workbooks — including a failure raised from inside the GIL-free region —
  and that four threads beat one by a wide enough margin. The timing case runs once per
  entry point.

  Output is unaffected: the same workbook built before and after the change is identical in
  13 of its 14 archive members, differing only in `docProps/core.xml`, which records the
  creation time and has never been reproducible between runs.
- **`row_heights` validates its own keys and values, and its failures are in the exception
  hierarchy.** It was the one dict option still typed straight into the PyO3 signature
  (`HashMap<u32, f64>`), so the binding's conversion decided everything and none of the
  validation its neighbours got in 1.2.0 applied. Measured through the shipped 1.3.0 wheel:
  `{True: 40}` sized row 2 (`bool` subclasses `int`), `{0: True}` set a height of one point,
  and `{-1: 20}` or `{2**40: 20}` raised `builtins.OverflowError` — an `ArithmeticError`, so
  caught by neither `except XlsxTurboError` nor the `except (XlsxTurboError, TypeError)`
  that `docs/errors.md` recommends for option mistakes. A bool key or value is now
  `ConfigurationTypeError`, and an index outside `0..=1048575` is `ConfigurationError`, each
  naming the entry (`row_heights['-1']: must be a non-negative row index`). The per-sheet
  form goes through the same extractor, so a mistake reads identically wherever it is
  written; its own wrong-type message used to read "must be a dict ..., got dict". This is
  a defect fix rather than the exception change `docs/stability.md` counts as a 2.0.0 event:
  the previous behaviour was a wrong result or an unclassified `ArithmeticError`, not a
  promised value, and 1.2.0 reclassified `column_widths` bools on the same basis. The stub
  annotation is unchanged.
- **A negative, NaN or infinite `column_widths` or `row_heights` value now raises instead of
  reaching the writer.** rust_xlsxwriter does `round() as u32` internally, so
  `column_widths={0: -5}` wrote `<col min="1" max="1" width="0" hidden="1"
  customWidth="1"/>` — an off-by-sign in a caller's width calculation made the column
  *disappear*, silently. NaN and infinity gave widths of 0.71 and 0.57 characters, and
  `row_heights={0: inf}` a row height of 3,221,225,471 points against Excel's 409-point
  maximum. All of these are now `ConfigurationError: column_widths['0']: width must be a
  finite, non-negative number, got -5`. Zero is still accepted, since that is how a column
  is hidden on purpose.
- **A list item of the wrong shape in `sheets`, `merged_ranges` or `hyperlinks` is now a
  `ConfigurationTypeError` naming the index.** `len()` and `get_item(0)` propagated PyO3's
  own error unclassified, so `dfs_to_xlsx([5], p)` raised `builtins.TypeError: object of
  type 'int' has no len()` and `dfs_to_xlsx([{"a": 1, "b": 2}], p)` raised
  `builtins.KeyError: 0` — and a `KeyError` escapes even the documented catch-all. The
  message is now `sheets[0]: expected a (df, sheet_name[, options]) tuple, got int`. A
  `list` is accepted where a tuple is, as before; a `str` is not, since a two-character
  string would otherwise be read as a two-element spec.
- **A table name the writer assigns itself is now visible to both name pre-checks.**
  rust_xlsxwriter names every unnamed table `Table{id}` from a workbook-wide counter during
  the save, and the pre-checks could not see those names — so
  `df_to_xlsx(df, p, table_style="Medium9", defined_names={"Table1": "..."})` and a workbook
  mixing an explicit `table_name="Table2"` with an auto-named sheet both still failed as
  `FileError: Failed to save workbook to '...': Name 'Table1' has already been used in this
  workbook`, naming neither the sheet nor the option. Both are now
  `WorkbookValidationError` naming the sheet and both names, and the message explains where
  a name the caller never wrote came from. The counter was measured against
  `xl/tables/table*.xml` rather than reasoned about: it counts tables in sheet order, an
  explicitly named table consumes an id without using the generated name, and a sheet that
  creates no table consumes none. `docs/tables.md` says so.
- **A symlink at `output_path` is written through again.** `persist` is a rename, so since
  0.18.0's atomic save an export to `latest.xlsx -> archive/2026-09.xlsx` replaced the
  *link* and left the archive byte-unchanged — a pipeline could stop updating its target
  with nothing to see. The destination is resolved before the staging file is placed, so the
  rename stays within one filesystem and stays atomic. A link whose target does not exist
  falls back to creating a regular file at the link's own path. Documented under "Output
  File Safety" in `docs/compatibility.md`.
- **The CSV integer screens are behind a length gate, so ordinary cells do not pay for
  them.** Every non-integer cell — every float, every word, every date — was attempting a
  `u64` parse and a byte scan before reaching the float branch. Both screens now sit behind
  `trimmed.len() >= 19`, which is exact rather than generous: `i64::MAX` is 19 digits, so
  the shortest integer literal that can fail the `i64` parse above is 19 bytes, and a sign
  or a leading zero only makes it longer. Behaviour is unchanged for every input the screens
  exist for. Measured through two release wheels, interleaved ABBA over eight rounds of a
  300k-row conversion: median pairwise ratio 1.0064, against an identical-binary control
  whose own ratios span 0.9825 to 1.0250 — the two builds are indistinguishable, and the
  saving is below this workload's floor because the xlsx write dominates it.
- **Over-limit column widths and row heights stay accepted, and the decision is measured
  and pinned.** Excel caps a column at 255 characters and a row at 409.5 points. Widths
  above the cap never leave the writer (255, 300 and 1,000,000 all store the same width),
  and Excel clamps an over-limit row height when it loads the file: with the recovery probe
  on Excel for Mac 16, `row_heights={0: 500}` and `{0: 1e6}` drew no repair prompt and both
  read back as 409.5, while a deliberately corrupted control in the same run did draw the
  prompt. Refusing these values would therefore be a breaking change for no defect — unlike
  the 1.2.0 name screens, which existed because Excel objected to the file. A test pins the
  decision so a later tidy-up has to re-measure rather than assume, and `docs/formatting.md`
  states the caps and the clamping.
- `cargo update`: flate2 1.1.9 -> 1.1.10 (which drops its `miniz_oxide` backend and keeps
  `zlib-rs`, taking `adler2` out of the tree with it), indexmap 2.14.0 -> 2.14.1, syn 3.0.3
  -> 3.0.4. `THIRD-PARTY-LICENSES.md` regenerated; the MIT crate count falls from 95 to 92.
- **`textboxes[...]['font']` reports a non-dict value with the type it received**, and its
  nested errors use the same `'font'` quoting as every other nested dict.
- **The CLI exits 2 for a usage error and 1 for a conversion failure.** An invalid
  `--date-order` exited 1, the same code as an unreadable input or a malformed CSV, so a
  caller could not tell "you typed the command wrong" from "the conversion failed" — and
  the binary disagreed with its own argument parser, since clap already exits 2 for the
  usage errors it rejects itself. `tests/cli.rs` pins both codes and carries a control
  asserting clap's value, so the two halves cannot drift apart again. The CLI is outside
  the stability promise (`docs/stability.md`) and is not shipped in the wheel;
  `docs/csv-conversion.md` lists the codes.
- The release SBOM job pins `cargo-cyclonedx@0.5.9` and the CI audit job pins
  `cargo-audit@0.22.2`. `--locked` pins a tool's dependencies, not the tool, so both were
  free to take a breaking upgrade — the release path being the worse of the two, since
  `github-release` needs the SBOM artifact and PyPI publish has already happened by then.
  The `cargo-audit` binary cache is now keyed on that version instead of a fixed `-bin-v1`,
  which never missed: the cached binary was whatever the first run installed, and no bump
  could reach the runner.

### Added
- `tests/test_build_is_current.py` fails when the built extension is older than the tracked
  Rust sources, `Cargo.toml`, `Cargo.lock` or `pyproject.toml`, naming the newer file and
  the rebuild command. A stale extension produces confident wrong readings rather than an
  error; on 2026-09-02 it cost two rounds of diagnosis aimed at source that was never the
  problem. CI is unaffected — every job builds immediately before pytest.
- `tests/test_error_context.py`: every option failure that goes through a `src/parse/`
  helper is asserted to name its option and key, 33 cases with two controls; blanking
  every context site reddens exactly the 33.
- `tests/test_docs_site.py::TestApiReferenceMatchesTheLibrary`. `docs/api-reference.md`
  calls itself authoritative and nothing read it — `tests/test_stability_policy.py`
  deliberately exempts exception names from its surface check, so this was the one
  documented surface with no mechanical reader. It asserts neither DataFrame entry point
  is documented as returning `None`, that the exception section names every `*Error` in
  `xlsxturbo.__all__` (derived, not listed), and that the stated class count matches. Each
  has an emptiness control; all four were shown to go red.
- `tests/test_ci_config.py::TestCargoInstalledToolsArePinned`. Every `cargo install` line
  in a workflow must name a version, and where a cache key exists for the installed binary
  it must carry that version — otherwise the pin cannot reach the runner even deliberately.
- `tests/test_api_surface.py` compares the `Args:` blocks of the two entry-point docstrings;
  it went red on its first run (see Fixed).

### Documentation
- `docs/stability.md` said one `abi3` wheel per platform covers "every supported version".
  It does not cover free-threaded builds: on `python3.13t`/`python3.14t` there is no usable
  wheel, so `pip` falls back to the source distribution and needs a Rust toolchain. The page
  now says so. Measured on 3.14.7t and 3.15.0rc1t, against the ordinary 3.14.7 as a control.
  No code change — the wheels, and what they support, are unchanged.
- `CONTRIBUTING.md` and the pull-request template no longer restate the feature-wiring
  checklist, the CI flags, or where option shapes live; they point at `AGENTS.md` and
  `BUILD.md`. Restating is how all three drifted: the checklist still sent `TypedDict`s to
  `xlsxturbo.pyi` two releases after they moved to `python/xlsxturbo/types.py`, both files
  asked for a `README.md` update for new options (per-feature examples belong on the docs
  page since 0.19.0), and the checks list was missing `--release` on `cargo test` — the
  exact drift `BUILD.md` was corrected for.
- The hand-maintained crate counts in `README.md`, `pyproject.toml`, `AGENTS.md` and
  `scripts/gen_third_party_licenses.py` are gone. Four copies of one number had reached
  three different values, none of them current; the generated notice counts them.
  `docs/api-reference.md` likewise no longer states how many names `xlsxturbo.types.__all__`
  exports — that count was correct and would have gone stale silently.
- The `dfs_to_xlsx` `sheets` parameter is documented as accepting a `list` of the same
  shape wherever a tuple is shown. Behaviour is unchanged — lists have always been
  accepted, and refusing them now would be a breaking narrowing for no gain. The tuple
  stays the recommended form and the one the type stubs describe.
- `docs/compatibility.md` says why a dangling symlink at the output path gets a regular
  file at the link's own path rather than a file at its missing target: following the link
  would write to a path the caller never named, in a directory that need not exist.
- `BUILD.md`'s Pre-Push Checklist gained step 12, `mkdocs build --strict`, copied verbatim
  from the `Docs / Build site` job. Nothing ran the documentation build locally, so a
  broken link or a page missing from the nav was found only after a push.
- The dangling-symlink test could not fail: its assertions ran through `Path.exists()`,
  which follows the link, so they were satisfied both by the pinned behaviour and by the
  one it rules out. It now asserts the link path is a regular file and that the missing
  target was not created; a mutation that follows the link leaves the three original
  assertions green and is caught only by the new ones.

### Internal
- **The workbook lifecycle has one "finish" site.** `Workbook::new`, `apply_defined_names`
  and the detached save were written out in both `convert.rs` and `lib.rs`, and the cost is
  on record: the first draft of the GIL release wrapped only the `convert.rs` copy and the
  whole suite stayed green. `convert::finish_workbook` now holds the defined names and the
  save for both entry points, with one classification site; `convert_dataframe_to_xlsx`
  takes a `&WriteConfig` instead of seven scalars. `ConvertError` still has exactly two
  variants. `tests/test_concurrency.py` still measures the speedup per entry point.
- **The thread-scaling test interleaves its two legs.** Best-of-3 per leg protects against a
  hiccup inside a leg, not against machine load covering the whole serial block — which
  inflates the serial time and produces a pass with the feature absent, the one outcome that
  test exists to refuse. It was observed doing exactly that during a review, against a
  build with no GIL release at all. The legs now alternate, and a passing run records its
  ratio with `record_property` so the number reaches the junit output instead of vanishing.
- `write_py_value_with_format` no longer carries three copies of the pre-1900 text fallback
  or two of the year/month/day extraction. Output is unchanged, measured: over 35 value
  types through both callers, every member of the archive is byte-identical except
  `docProps/core.xml`. `apply_merged_ranges` resolves the cell format once instead of
  calling `merge_range` in two arms that differed only in which format they passed; the
  five `column_widths` call sites share one helper; the unreachable emptiness guard in
  `apply_rich_text` is gone, since `extract_rich_text` has refused empty segment lists
  since 1.2.0.
- `tests/test_options.py` wrote its probe workbook into `tests/`, which `.gitignore`
  un-ignores; it uses `tmp_path` now.

## [1.3.0] - 2026-08-23

### Changed
- **`rust_xlsxwriter` 0.98.2 -> 0.99.0**, and the dependency floor moves with it. 0.99.0 is
  the release of upstream [#189](https://github.com/jmcnamara/rust_xlsxwriter/issues/189):
  it validates table names and defined names against Excel's rules, and it requires the two
  kinds to be unique *against each other*, which is what the new pre-check below reports.
  Some calls that used to succeed now raise, in every case because the workbook they wrote
  was one Excel offers to repair — a `defined_names` key containing a character Excel
  forbids (`My-Name`, `Total$`, `x=y`), one of Excel's logical constants (`TRUE`), or one of
  its internally reserved names (`_xlnm.Print_Area`). Table names are unaffected: they are
  sanitized before the crate sees them.
- The crate's message for an empty defined name changed with it, from `Name '' cannot be
  empty in Excel` to `Name cannot be blank`. The `defined_names['<key>']:` prefix that
  xlsxturbo puts in front of it is unchanged.

### Fixed
- **A `table_name` that Excel reads as a cell reference *with trailing text* is now
  sanitized too.** Excel stops reading an R1C1 form once it has the index and ignores
  whatever follows, so `"R2D2"` is the reference `R2` and `"R1_total"` is `R1` — both drew
  Excel's recovery prompt when written verbatim, as did `"C3PO"`, `"R1C1x"` and
  `"R1C16385"`. The check tested the whole string, so all of them passed through untouched
  and reached the saved workbook. They now gain the `_` prefix like `"Q1"`. Only the leading
  index has to exist, which is why `"R1C16385"` is prefixed although that column is past the
  grid; a name that never reaches an index is not a reference and is untouched (`"RCx"`,
  `"Rate1"`). The same rule now applies to `defined_names`, where a reference-shaped key is
  refused rather than rewritten — `"R1C1D"` was in the test suite as an *ordinary* name
  until Excel said otherwise.
- **A `table_name` of `"TRUE"` or `"FALSE"`, in any case, is now sanitized.** They are
  Excel's logical constants and it reserves them as names; a table named `"true"` drew the
  same recovery prompt as one named `"Q1"`. `"TRUE"` becomes `"_TRUE"`. Names that merely
  start with one (`"TRUEX"`, `"Falsehood"`) are untouched.
- **A `table_name` written in decomposed form is no longer mangled.** `sanitize_table_name`
  screens with an allowlist of `is_alphanumeric() || '_'`, and a combining mark is neither, so
  `"Verkäufe"` typed as `"Verka" + U+0308` reached the workbook as `Verka_ufe` and `"がくせい"`
  in NFD as `か_くせい` — silently, with no warning, for names Excel accepts. The name is now
  normalised to NFC before the screen runs, which repairs every mark that has a precomposed
  form. Normalisation is NFC and deliberately not NFKC: NFKC folds `U+FF21` FULLWIDTH A to
  ASCII `A`, which would turn a distinct name into the cell reference `A1` and then into
  `_A1`.

  Marks with **no** composed form are still rewritten — `"ไม่"` (Thai tone mark `U+0E48`) and
  `"हिन्दी"` (Hindi virama `U+094D`) become `ไม_` and `हिन_दी` — because closing that gap means
  widening the allowlist or inverting it to a denylist, which changes what is *accepted* and
  needs an audit in that direction. `marks_without_a_composed_form_are_still_rewritten` pins
  the current behaviour so the change cannot land unnoticed.

  Table names only. Defined names are refused rather than rewritten and never went through
  this screen.

### Added
- `unicode-normalization` as a direct dependency, for the NFC fix above. It was not
  previously in the tree, transitively or otherwise, and brings `tinyvec` and
  `tinyvec_macros` with it.
- **A pre-check for a table name that collides with a `defined_names` key**, raising
  `WorkbookValidationError` before anything is written. Excel requires the two kinds of name
  to be unique against each other and repairs a workbook carrying a table `Sales` beside a
  defined name `Sales` in any scope. rust_xlsxwriter 0.99.0 enforces it, but from inside
  `Workbook::save`, where this library classifies a failure as `FileError` — so without the
  pre-check the caller is told their *file* failed, in a message naming neither the sheet nor
  the option. Names are compared after sanitization and ignoring case, so `table_name="My
  Sales"` collides with a defined name `My_Sales`, and a sheet-scoped key such as
  `"Sheet1!Sales"` collides as much as a global one. A sheet that creates no table — no
  `table_style`, or an empty DataFrame — claims no name and cannot collide.

## [1.2.0] - 2026-08-17

### Changed
- **`rust_xlsxwriter` 0.98.1 -> 0.98.2**, and the dependency floor moves with it: the
  requirement is now `0.98.2`, not `0.98`, because the empty-name screen removed below only
  holds if the fix is present.
- **A `table_name` that collides with a cell reference is now sanitized like every other
  invalid name.** Excel forbids table names that address a cell, and rust_xlsxwriter 0.98.2
  does not check the rule (`Table::set_name` stores verbatim), so `table_name="Q1"` reached
  the saved workbook. `sanitize_table_name` now prefixes `_` — `Q1` becomes `_Q1` — for
  A1-style references inside the grid (case-insensitive, up to `XFD1048576`), the R1C1
  forms (`RC`, `R1C1`, with grid-bounded indices), and the selection shortcuts `R`/`C`,
  which Excel reserves separately. Names *beyond* the grid
  (`AAAA1`, `A1048577`) address no cell, so Excel accepts them and they pass through
  unchanged; the check runs on the already-sanitized string, so `1Q1 -> _1Q1` is not
  prefixed twice. A zero-padded row counts by the row it parses to — measured against
  Excel 16.112, which offers to repair a workbook whose table is named `A01` exactly as
  for `Q1`, so `A01` is prefixed while `A0` (row zero, addressing nothing) passes
  through. Rules table added to `docs/tables.md`. The missing validation is reported
  upstream as
  [rust_xlsxwriter#189](https://github.com/jmcnamara/rust_xlsxwriter/issues/189); the
  sanitize contract here stays either way, since it is `table_name`'s own behaviour and
  not a workaround.
- **A `defined_names` key that is a cell reference now raises `ConfigurationError`** instead
  of reaching the file — rejected rather than renamed, because a silently renamed defined
  name breaks every formula that references it. Sheet-qualified keys (`Sheet1!Q1`) are
  judged on their local part, matching what `define_name` itself validates. The A1/R1C1
  shape detector is written once, in `src/parse/cell_refs.rs`, and shared with the table
  sanitizer.
- **A Python `bool` is now rejected where a number is expected.** `column_widths={True: 20}`
  silently set column B's width and `textboxes={..., "width": True}` made a 1-unit box,
  because `bool` is an `int` subclass and pyo3's integer extraction accepts it — the trap
  the data plane already ordered its branches around (`write.rs`). Rejection covers
  `column_widths` keys (`ConfigurationTypeError`) and every `OptionMap` numeric field —
  chart/textbox/image sizes and offsets, `font_size`, sparkline weights, validation bounds
  (`ConfigurationError`, matching how those fields already classify a wrong-typed string).
  Genuine boolean options (`bold`, `wrap_text`, ...) are untouched.
- **`rich_text` with an empty segment list now raises `ConfigurationError` naming the cell**
  instead of being silently dropped — the same posture as an empty chart `series`, which has
  always errored.
- **A chart-level `data_range`, `values_range`, `values`, `name` or `series_name` beside
  `series` now raises `ConfigurationError`** naming every conflicting key at once, instead
  of being silently ignored while the `series` list won. `categories_range`/`categories`
  beside `series` is deliberately unaffected: the series branch reads it as the documented
  shared fallback for series items that carry none of their own.
- **CSV parse errors report a 1-based row number on both conversion paths.** Both the
  sequential and the parallel converter said `row 0` for the first record; they now agree
  with the `line N` that csv's own error text embeds. Exception classes unchanged
  everywhere above; all of these reject previously-accepted nonsense input and stay inside
  the hierarchy, so pre-0.19 `except ValueError`/`except TypeError` code keeps working.

### Fixed
- **Four apply-time type errors no longer embed a raw `TypeError:` inside their message.**
  `conditional_formats` `'type'`/`'criteria'` and `validations` `'type'`/`'values'` read
  `invalid 'type': TypeError: 'int' object is not an instance of 'str'` — a flattened
  `PyErr` rendered mid-string, the same defect class 1.1.1 fixed for chart series and
  textbox fonts, one layer down. They now go through the `OptionMap` accessors and read
  `'type' must be a string, got int`; a `values` list with a non-string item names the
  offending index (`item 0 is int`), and an explicit `None` for these keys now means unset.
  The guard in `tests/test_errors.py` that should have caught this matched `^\w+Error: `
  anchored to the message head — structurally blind to a class name at offset 42 — and now
  searches the whole message, with the four sites added to its probe matrix.

### Added
- **A source scan pins the "raise only through `crate::errors`" rule.** Zero violations
  existed, and zero tests would have noticed one: a `new_err` added to `lib.rs` would
  escape the hierarchy silently. `tests/test_errors.py` now scans `src/**/*.rs` for PyErr
  constructions (`new_err(`, `PyErr::new`, `PyErr::from_type(`, `create_exception!`)
  outside `src/errors.rs`, with controls asserting the scan found the sources and that the
  one allowed site actually matches — so a broken glob reads as red, not clean. Mentions
  (`is_instance_of::<PyKeyError>`) stay legal; the scan forbids constructions.
- **The two CSV pipelines now share one skeleton, and a test couples what remains apart.**
  Reader construction, workbook setup, formats, record validation and save were a ~50-line
  near-verbatim copy between the sequential and parallel converters — the one duplication
  with no guard. The shared parts are now written once; the row loops stay separate because
  routing the sequential path through the chunk machinery would add a per-row allocation to
  the hot path the parallel benchmark measures (stated at the site). A CLI test asserts
  both paths report the identical 1-based row for the same malformed file.
- **CI installs `maturin>=1.9,<2.0`, matching the build backend's floor.** Four workflow
  lines still said `>=1.4` while `pyproject.toml` pins 1.9 for the PEP 639 license-files
  behaviour; pip's newest-wins resolution masked the contradiction. A guard in
  `tests/test_ci_config.py` now compares every workflow maturin spec against the
  `[build-system]` floor, with a fail-on-zero-matches control — proven necessary: with the
  specs unpinned the floor assertion passed vacuously and only the control went red.

### Removed
- **The empty-`defined_names` screen is gone — upstream fixed the panic.** Until 0.98.1
  `Workbook::define_name` called `chars().next().unwrap()` on the local part of the name, so
  `""` and `"Sheet1!"` aborted the process instead of returning an error, and
  `apply_defined_names` rejected them before the call. 0.98.2 returns
  `ParameterError("Name '' cannot be empty in Excel")` instead
  ([rust_xlsxwriter#186](https://github.com/jmcnamara/rust_xlsxwriter/issues/186), filed
  2026-08-16 and released the next day). Both inputs still raise `ConfigurationError`, and the
  message still names the `defined_names` key that was rejected — the crate reports only the
  local part, so `"Sheet1!"` and `""` produce the same `Name ''` text from it, and the key
  comes from xlsxturbo's own wrapper. The two tests that covered the screen are replaced by
  three that cover the crate's behaviour, including one for that key; pinned back to 0.98.1
  they fail, because a Rust panic reaches Python as `pyo3_runtime.PanicException` rather than
  a `ValueError`.

## [1.1.2] - 2026-08-16

### Added
- **`THIRD-PARTY-LICENSES.md`, shipped in the wheel.** The wheel contains compiled code
  from 92 Rust crates under MIT, Apache-2.0, Unicode-3.0 and Zlib, and every one of those
  licenses requires the copyright notice to travel with the binary; `LICENSE` covers only
  xlsxturbo's own code, so until now the wheel carried none of them. maturin already wrote
  a CycloneDX SBOM into it, but an SBOM records *which* license applies and not the notice
  text those licenses ask for. Generated from the dependency tree by
  `python scripts/gen_third_party_licenses.py --write` (cargo-about, config in `about.toml`,
  template in `scripts/`), and delivered by PEP 639 `license-files`, which puts it and
  `LICENSE` in `<dist>.dist-info/licenses/`.
- `tests/test_third_party_licenses.py` compares the notice against `cargo metadata` in both
  directions, so a new dependency cannot ship without its notice and a hand-edited file is
  caught. It also pins `requires = ["maturin>=1.9"]` together with the `license-files`
  declaration: PEP 639 landed in maturin 1.9.0, and an older backend ignores the key and
  builds a wheel carrying neither notice with nothing going red.

### Removed
- **The `data_bar`-beside-sparkline refusal is gone — upstream fixed the defect.**
  `rust_xlsxwriter` 0.98.1 balances the `<ext>` elements it emits for that pair, so the two
  features can now be used together on one worksheet and the workbook opens. Filing the
  report is what ended it: [rust_xlsxwriter#185](https://github.com/jmcnamara/rust_xlsxwriter/issues/185)
  was opened on 2026-08-15 and released as 0.98.1 the next morning, after the workaround had
  been carried across two releases unreported. Removed with it: `reject_databar_with_sparklines`
  and its call in `convert.rs`, `tests/upstream_defect.rs` (which failed on the version bump
  exactly as it was written to), the `zip` dev-dependency it needed, and the "One combination
  is refused outright" section of `docs/errors.md`. `TestDataBarBesideSparklines` in
  `tests/test_options.py` replaces the guard's tests and asserts the opposite — that the pair
  writes well-formed worksheet XML; pinned back to 0.98.0 it fails with a `ParseError`, which
  is what shows it is measuring the fix rather than passing by default.

### Changed
- The build backend floor moves from `maturin>=1.4` to `maturin>=1.9`, for the PEP 639
  `license-files` support that ships the notice above. Source builds only; installing a
  published wheel is unaffected.
- `rust_xlsxwriter` 0.97.1 → 0.98.1, and eleven transitive crates refreshed within their
  declared ranges (cc, find-msvc-tools, futures-core/task/util, js-sys, portable-atomic,
  and the four wasm-bindgen crates). No API change.
- CI pins `github/codeql-action` at v4.37.6. Its `init`, `autobuild` and `analyze` entry
  points share one config and must move together; Dependabot files one PR per path, so
  each of its three PRs failed with `Loaded a configuration file for version '4.37.6', but
  running version '4.37.4'` and none could pass alone.
- Unreleased work now accumulates under `## [Unreleased]` in this file, and gains its
  version number and date only at release time. The previous convention wrote the version
  in early (`## [1.1.2] - Unreleased`), which `release-notes.sh` matches — it tests
  `## [<version>]` as a prefix and ignores the rest of the line — so a tag pushed before
  the date was filled in would have published a GitHub Release whose notes say Unreleased,
  with no job failing. `## [Unreleased]` matches no tag and fails the release job instead.
  `BUILD.md` step 2 and `tests/test_ci_config.py::TestChangelogHeadings` now say so.

## [1.1.1] - 2026-08-06

### Fixed
- **A `DATA_BAR` conditional format beside sparklines no longer writes a corrupt workbook.**
  The guard that refuses the databar+sparkline pair (a known rust_xlsxwriter 0.97.x defect —
  the writer emits unbalanced `<ext>` elements and Excel reports the file as damaged) matched
  its type string case-sensitively, while the dispatcher that applies conditional formats
  lowercases first. So `data_bar` was refused and `DATA_BAR` slipped past the guard, was
  applied as a real data bar, and produced exactly the silently-corrupt file the guard exists
  to prevent — accepted input, successful return, a workbook Excel calls damaged. The guard
  now normalizes case the same way the dispatcher does, and the guard's test covers the case
  axis as well as the spelling axis.
- **The `cells` option's nested `num_format`, `align_horizontal`, and `align_vertical` values
  are classified, and an explicit `None` reads as unset.** A wrong-typed value — say
  `cells={"A1": {"value": 1, "num_format": 42}}` — raised the binding's own bare `TypeError`,
  outside the documented exception hierarchy; it is now a `ConfigurationTypeError` naming the
  cell, the key, and the offending type (still a `TypeError`, so existing handlers keep
  working). Passing `None` for any of these keys, `wrap_text` included, previously raised the
  same bare error; it now means "not given", matching every other optional value in the API.
- **Apply-time errors for nested option dicts no longer carry a stray class-name prefix.**
  A non-string key in a chart `series` item or a textbox `font` dict produced a message
  beginning `ConfigurationTypeError: ...` on an exception that is not one — the class name of
  an internal error surviving as message text. The message now reads like every other
  configuration error. (The exception class itself is unchanged; aligning it with the
  extract-time `ConfigurationTypeError` changes the builtin base an `except` clause sees,
  which the stability policy reserves for 2.0.0.)
- **The duplicate-table-name pre-check folds names with full Unicode case rules.** It
  compared with an ASCII-only fold, so two table names differing only by non-ASCII case —
  `TÄBLE` and `täble` — passed the pre-check and collided only during the save, as a
  `FileError` naming neither sheet. The pre-check now uses the same case fold as the
  underlying writer's own uniqueness check and reports both sheet names up front.
- **`docs/errors.md` and the exception docstrings now describe save-time classification as it
  is.** Workbook rules the writer only checks while serialising — a duplicate sheet name, a
  chart range naming a sheet that does not exist — surface as `FileError`, and an image file
  that cannot be read surfaces as `ConfigurationError`; the documentation claimed otherwise
  in both directions. The docs and the `FileError`/`WorkbookValidationError` docstrings state
  the actual behavior, with a worked example of each. (Reclassifying the failures themselves
  is a builtin-base change and waits for 2.0.0.)
- **`uv.lock` is current again, and a test now keeps it that way.** The 1.1.0 release bumped
  the version and raised `requires-python` to `>=3.10` without re-running `uv lock`, so the
  tracked lockfile went on recording `xlsxturbo 0.21.0` plus resolution legs for Python 3.9,
  which the project no longer supports. Nothing read the lockfile in CI, so nothing noticed.
  The lockfile is regenerated, and `tests/test_ci_config.py` asserts the locked version
  matches `pyproject.toml` — that test fails the next release that skips the re-lock.
- **Two stale in-source documents told the next reader the opposite of the design.** The
  `ConvertError` rustdoc still described the `From<String>` default whose removal was the
  point of the 0.21.0 redesign, and the module docstring pointed benchmark readers at README
  tables that moved to the documentation site in 0.19.0. Both now match reality, as do
  `BUILD.md`'s release-workflow job lists, which had drifted behind the five-leg smoke test.

- **Every published wheel is now smoke-tested on a runner of its own architecture.** Two of
  the five — Linux `aarch64` and macOS `x86_64` — were built, published to PyPI, and never
  executed anywhere. Both are cross-compiled, and when the pipeline was written no hosted
  runner of either architecture existed. They do now (`ubuntu-24.04-arm` and
  `macos-15-intel`), so the release workflow installs and runs the full test suite against
  all five before publishing.

  Each leg also asserts the platform tag of the wheel it downloaded and prints the runner's
  own architecture. Without that, a mistyped artifact name silently installs some other wheel
  twice and two green legs look exactly like coverage.

  Nothing had compared the build matrix with the smoke-test matrix, which is why the gap
  survived every release. `tests/test_stability_policy.py` now does, in both directions, and
  ties the "Smoke-tested before publish" column on the
  [stability page](https://tstone-1.github.io/xlsxturbo/stability/) to the workflow — so a
  new build target fails the suite until it has a leg, and a leg naming an artifact no job
  uploads fails in an ordinary test run instead of after every wheel has built.
- **`ExportOptions` field types now match the signature they mirror.** Five fields disagreed
  with `df_to_xlsx`. Four had decayed to `Any` inside a container — `column_widths`,
  `merged_ranges`, `hyperlinks`, `checkboxes` — so a bundle gave an IDE nothing for exactly
  the options where the shape is hardest to remember, which is most of the reason the class
  exists.

  The fifth is the one worth naming: `row_heights` was `dict[int, float]` while the function
  accepts `dict[int, int | float]`. That direction is worse than `Any` — a checker rejected
  `row_heights={1: 30}`, which works at runtime, so correct code was reported as wrong.
- **`SECURITY.md` was three minor versions out of date.** It described the project as
  pre-1.0, named `0.18.x` as the supported line, and said what would happen "once 1.0 ships"
  — while the package was at 1.1.0. A support table that names an unsupported version as
  supported is worse than no table. It now states the 1.1.x line, and says plainly why a
  1.0.x security release is the one exception (a Python 3.9 interpreter resolves to 1.0.0
  and cannot take a fix shipped on 1.1).
- Issue-template version placeholders suggested `0.18.0` and `0.17.2`, including a worked
  benchmark example comparing two pre-1.0 releases.

### Changed
- **`dfs_to_xlsx`'s docstring documents `conditional_formats` pattern matching.** Both
  functions share the same implementation, which matches column names and wildcard patterns
  alike; the multi-sheet docstring said "column names" only, under-documenting a working
  feature.
- **Format-key lists are composed, not restated.** The cell-scope key list restated all six
  font-scope keys by hand; the scopes now compose, so a font-level key added once cannot
  diverge the rich-text and cell scopes silently. User-visible key lists in unknown-key
  errors are unchanged, including their order.
- Rust dependencies refreshed within their declared ranges: rust_xlsxwriter 0.97.1 (the
  databar+sparkline defect is verified still present there — the guard and its signal test
  stay), pyo3 0.29.2, clap 4.6.6, and the transitive tail. Test floor for polars raised to
  1.43.2 (Dependabot #31).

### Internal
- `tests/test_options_types_match_the_stub.py` compares every `ExportOptions` field
  annotation against the corresponding `df_to_xlsx` parameter in `xlsxturbo.pyi`, as source
  text, in both directions. Two surfaces describing the same options is the arrangement that
  drifts, and nothing was watching this pair — the field *set* was pinned, the field *types*
  were not.
- `tests/test_public_docs_are_current.py` — every correctness gate in this repository points
  inward, at options, types, errors and workflows. None read the public policy documents, so
  those drifted across five releases without a red build and an external reviewer found them.
  The new tests tie `SECURITY.md` and the issue templates to the declared version.

  Written twice, which is the part worth recording. The first version matched
  `placeholder:` line by line and could not fail its own control: a Python-version
  placeholder counted toward the population, so removing an xlsxturbo one left the count
  above threshold. It also could not see inside a block scalar, which is exactly where one of
  the stale references was hiding. Parsing the issue-form YAML and keying on the field `id`
  fixed both — and only then did the control go red on the mutation written for it.

## [1.1.0] - 2026-07-30

### Removed
- **Python 3.9 support.** It reached upstream end of life in October 2025. `pip` handles the
  drop without any action on your part: a 3.9 interpreter resolves to 1.0.0, which stays on
  PyPI and keeps working. Move to 3.10 or newer to receive further releases.

  A dropped Python version is a minor release under the
  [stability policy](https://tstone-1.github.io/xlsxturbo/stability/) published in 1.0.0, not
  a 2.0.0 event — the reasoning is on that page, and this is the first release to exercise it.

  The floor was not costing nothing. In the two days before this release it blocked pytest 9,
  numpy 2.1+ and polars 1.37+ from the test matrix — each requires 3.10 — and it forced
  `python/xlsxturbo/types.py` to spell every union `Union[str, int]` where `str | int` is the
  natural form.

### Changed
- Wheels are now `abi3-py310` rather than `abi3-py39`; one wheel per platform still serves
  every supported version, 3.10 through 3.14.
- `python/xlsxturbo/types.py` uses PEP 604 unions throughout, including module-level aliases
  such as `PathArg`. Type checking is unaffected; `typing.get_type_hints()` on the option
  shapes now works on every supported version rather than only from 3.10.
- Test-dependency floors raised to what 3.10 makes reachable: `pytest>=9.1.1`,
  `numpy>=2.2.6`, `pandas>=2.3.3`, `polars>=1.43.1`. Test-only; the published wheel has no
  runtime dependencies.
- **CI now runs the test suite against both pandas 2 and pandas 3.** The declared range was
  `<3` while pandas 3 was released and was what development actually ran on, so local runs
  and CI had silently stopped testing the same library. The ceiling moves to `<4` and a
  fourth `python-test` leg installs `requirements-test-pandas2.txt`, which layers the main
  file and overrides only the pandas ceiling — every floor stays single-sourced.

  Worth a job rather than an assumption because pandas 3 changed defaults this library is
  directly exposed to: Copy-on-Write, and PyArrow-backed strings as the default `str` dtype,
  in a library whose whole job is detecting types. Both majors pass, measured on each before
  the change was made.

### Internal
- **Two guards fired on this change, as designed, and that is the result worth recording.**
  The stability page's version table went red against the classifiers and the CI matrix, and
  the Dependabot hold registered in `tests/test_ci_config.py` went red because its reason —
  pytest 9 needs 3.10 — had expired. Neither was an obstacle to work around; each named the
  work that had to accompany the drop, which is what both were built for one day earlier.
- Guards that existed only for 3.9 were **deleted rather than weakened**: the two tests
  pinning the `Union[...]` spelling in `types.py`, and the ruff `keep-runtime-typing` setting
  that stopped `--fix` undoing them. The constraint is now enforced by the language version,
  which is stronger than a test.
- `HELD_BACK_MAJORS` is empty and the Dependabot `ignore` block is gone. The mechanism stays,
  restructured so it is not vacuous with nothing held: the live check is now that no
  major-version `ignore` may exist without a registered expiry condition, which needs no
  entries to do its job.

## [1.0.0] - 2026-07-30

**No behaviour changes. Nothing was renamed, removed, or reinterpreted.** 1.0.0 is the
version that stops reserving the right to.

The API surface was fixed over 0.19.0–0.21.0 — the exception hierarchy, the runtime option
types, `ExportOptions`, and the four design questions the review left open. What remained
for 1.0 was to say what is now promised, and to make the promise checkable rather than
aspirational.

### Added
- **[Stability and support](https://tstone-1.github.io/xlsxturbo/stability/)** — the public
  surface named exhaustively, what does and does not count as a breaking change, the
  deprecation policy, the supported Python and platform matrices, and what is guaranteed
  about generated files.

  The policy in one line: everything reachable from `import xlsxturbo` without a leading
  underscore is covered and will not break before 2.0.0. Anything removed gets a
  `DeprecationWarning` naming its replacement and its removal version, shipped for at least
  one minor release and at least six months, with removal only in a major.

  The page is checked against what it describes rather than kept in step by hand
  (`tests/test_stability_policy.py`): the Python table against the trove classifiers and the
  CI matrix in both directions, `requires-python` against the oldest row, the platform table
  against the wheel targets in `release.yml`, and the surface table against `__all__`.

- **A measured statement about output determinism.** Two exports of identical data are *not*
  identical files — `docProps/core.xml` records the creation time — but every other member
  of the archive is byte-identical across runs. Both halves are pinned by tests, so the
  caveat cannot rot into folklore and a future non-determinism elsewhere cannot hide behind
  it.

  Worth stating because the obvious measurement lies: two exports written inside the same
  clock second hash identically, which reads as full reproducibility. The test waits out a
  second deliberately.

### Changed
- `Development Status :: 5 - Production/Stable` is now accurate. It has been declared since
  well before this release while the version stayed on `0.x`, which is a contradiction —
  a 0.x version reserves the right to break anything.
- Test-dependency floors raised to the versions CI already resolves: `openpyxl>=3.1.5`,
  `pyyaml>=6.0.3`. Test-only, so the published wheel — which has no runtime dependencies —
  is unaffected.

### Known and unchanged
- **Python 3.9 is supported and is past upstream end of life** (October 2025). Dropping it is
  a user-visible change, not a tidy-up, so it will happen in a future minor release and be
  announced. The cost of keeping it is visible in `python/xlsxturbo/types.py`, which writes
  `Union[str, int]` where every other supported version would allow `str | int`.
- **`NaN`, `Inf` and `Infinity` as text still empty their cell.** Documented in
  [DataFrame export](https://tstone-1.github.io/xlsxturbo/dataframe-export/) since 0.21.0 and
  deliberately not changed here: fixing it means changing the value written for an input that
  already works, which is exactly what this release promises not to do outside a major.

### Internal
- `pytest` stays on 8, and the reason is recorded where it can expire. pytest 9
  requires Python 3.10 while this project supports 3.9, so the 3.9 CI jobs cannot resolve it
  at all; nothing in the suite is otherwise incompatible with it. The weekly Dependabot PR is
  silenced by an `ignore` entry — and because a silenced PR simply stops arriving, that entry
  is tied to `requires-python` by a test, in both directions: while 3.9 is supported the
  ignore must exist, and the moment the floor moves past 3.10 the ignore must be gone. Raising
  the Python floor now fails the suite until the hold is released with it.

## [0.21.0] - 2026-07-30

Four open design questions from the 1.0 review, decided rather than inherited. Every change
here is additive: no class was renamed or removed, no builtin base changed, and no existing
`except` clause means anything different than it did.

### Added
- **`OptionError` — one class meaning "anything wrong with what you passed."**
  `ConfigurationError` (bad value) and `ConfigurationTypeError` (wrong type) were siblings, so
  a caller who wanted both had to catch a tuple, while `XlsxTurboError` also swept up
  filesystem failures and unsupported DataFrames — which are not the caller's options at all.

  ```python
  try:
      xlsxturbo.df_to_xlsx(df, path, **user_supplied_options)
  except xlsxturbo.OptionError as exc:
      return {"error": f"bad export options: {exc}"}
  except xlsxturbo.FileError as exc:
      return {"error": f"could not write the file: {exc}"}
  ```

  Added by **reparenting, not renaming**: both classes keep their names and their builtin
  bases, and `OptionError` takes no builtin of its own — one there would land on both children
  and make every bad *value* a `TypeError` too.
- **`FileError.errno` is populated**, so a full disk can be told from a missing directory
  without matching on message text:

  ```python
  except xlsxturbo.FileError as exc:
      if exc.errno == errno.ENOSPC:
          ...
  ```

  `strerror` and `filename` deliberately stay `None`: `OSError` rewrites its own `str()` into
  `[Errno n] strerror: 'filename'` the moment `filename` is set, discarding the message — which
  already carries the path and the context. Setting `errno` alone leaves `str()` byte-identical,
  which is what makes this additive rather than a break.

  On Windows the value is the POSIX equivalent, not the native Win32 code, so a comparison
  against `errno.ENOENT` means the same thing on every platform. Where no meaningful number is
  available it stays `None` — compare against a constant, not for truthiness.

### Fixed
- **`typing.get_type_hints()` now works on Python 3.9** for every option shape. The field
  annotations in `xlsxturbo.types` used PEP 604 unions (`str | None`), which 3.9 cannot
  evaluate; `from __future__ import annotations` hid that at import time, so the failure
  surfaced only for a framework that resolves hints — pydantic, FastAPI, attrs, or anything
  building a schema from a type. 35 annotations are now spelled `Union[...]` / `Optional[...]`,
  verified on a real 3.9 interpreter.

  **Python 3.9 support is unchanged.** Dropping it would have solved the same problem while
  also removing users; the PEP 604 syntax was a maintainer convenience.

### Internal
- **`ConvertError` no longer has a blanket `From<String>`.** It mapped every untagged pipeline
  failure to `Config`, and thence to `ConfigurationError` — so a filesystem failure added later
  silently blamed the caller's options, and nothing failed. Two such misclassifications had been
  found and written down before it was removed. Each of the 14 sites now names its category, and
  a new failure site does not compile until it chooses one.

  This goes further than the review proposed, which was an `Internal` fallback variant. A
  fallback that still exists is still a default, and the default was the bug.
- **Property tests over `src/parse/`**, stated as round-trips, idempotences and equivalences
  to the `str` method each parser claims to implement, plus boundary tests for the Excel
  serial-date scale, the 1900 leap-year gap and the 2^53 integer cutoff.

  Two of the properties did not test what they appeared to, and were only found by mutating
  the code they guard: one could reach its failing input roughly once in seventy thousand
  draws, and one never entered the branch it was written for at all. Both generators were
  narrowed until the interesting case is common. Every property and every boundary test has
  since been shown to go red under a deliberate single-edit mutation of the code it covers.
- **`scripts/coverage_report.py`** reports coverage of the Rust core and the Python layer.
  Deliberately no threshold, in CI or out of it: the useful output is *which* branches are
  unexercised.

  It measures both test suites together because neither is honest alone. `cargo test` on its
  own reports 26% and shows every `src/apply/*.rs` file at zero — those paths are covered
  thoroughly, from Python. The Python suite alone misses the parser branches only the Rust
  property tests reach.

### Documentation
- **The type-detection table now covers the three places a value changes kind.** All three
  were already the implemented behaviour and none was written down: any spelling of a
  non-finite number (`nan`, `+Inf`, `Infinity`, …) becomes an empty cell — which is a trap for
  a *text* column that happens to contain one of those words; dates before 1900-03-01 are
  written as text because Excel numbers them a day out; and integers past 2^53 are written as
  text so no digits are lost.

## [0.20.0] - 2026-07-30

### Added
- **`ExportOptions` — the export options as one reusable, typed object.**
  `df_to_xlsx` takes 27 parameters, which is unpleasant for a call with ten options and gives
  you nowhere to keep a set of options you use more than once:

  ```python
  from xlsxturbo import ExportOptions

  REPORT = ExportOptions(freeze_panes=True, autofit=True, header_format={"bold": True})
  xlsxturbo.df_to_xlsx(df, "out.xlsx", **REPORT.as_kwargs())
  ```

  The same bundle serves the multi-sheet path via `as_sheet_options()`, which drops the two
  workbook-level options a per-sheet dict rejects. It is frozen, so it is safe as a shared
  constant; `dataclasses.replace` derives a variant and `merged_with()` layers a sparse
  override without resetting everything else.

  **Every keyword argument still works, unchanged, and nothing is deprecated.** The compiled
  entry points are untouched: the bundle lowers to the keywords they already accept rather
  than wrapping them. A wrapper would have had to either duplicate all 27 parameters or
  collapse them to `**kwargs` — and showing `**kwargs` where an editor currently shows 27
  named, typed parameters would have cost more discoverability than the object adds.

  An option left unset is omitted when lowering; an option set to `None` is passed through.
  The two are different: per-sheet, `table_style=None` means "no table on this sheet",
  overriding a workbook default.

  Only one new public name. The per-feature shapes (`ChartOptions`, `ValidationOptions`, ...)
  remain `TypedDict`s in `xlsxturbo.types` — they already describe themselves to a type
  checker, and grouped `LayoutOptions`/`TableOptions`-style objects were dropped because the
  natural groups are two to five fields and none earned a public class.

### Changed
- **A `data_bar` conditional format and a sparkline on the same worksheet are now refused.**
  rust_xlsxwriter 0.97.0 emits unbalanced `<ext>` elements for that pair, producing a workbook
  Excel reports as damaged. xlsxturbo now raises `ConfigurationError` naming the sheet, the
  column and two workarounds, before writing anything, rather than producing a file you cannot
  open.

  Reproduced against rust_xlsxwriter alone, with no xlsxturbo code in the path, so it cannot be
  fixed here; 0.97.0 is the latest release. Deliberately narrow: only `data_bar` collides, each
  feature alone is unaffected, and every other conditional-format type still works beside
  sparklines. `tests/upstream_defect.rs` asserts the upstream bug is *still present*, so the day
  it is fixed a test fails and the workaround gets removed instead of outliving its reason.

## [0.19.1] - 2026-07-30

Three defects in 0.19.0's new public surface, all found by an independent review of that
release and all verified against the built extension before being fixed.

### Fixed
- **`docs/errors.md`'s central promise is now true.** It states that every failure xlsxturbo
  itself raises is an `XlsxTurboError`. It was not: the option extractors used a bare
  conversion for *nested* keys and values, so PyO3's own `TypeError` escaped the hierarchy
  unclassified. A non-string `column_formats` key, a non-string `formula_columns` value, a
  bad `merged_ranges` tuple element, and the same shape in `comments`, `images`, `cells`,
  `hyperlinks`, `validations`, `rich_text`, `charts`, `sparklines`, `checkboxes`, `textboxes`
  and `column_widths` all escaped. Every one is now a `ConfigurationTypeError`.

  These errors also name the option they came from. A wrong key type inside any nested option
  dict previously reported that a dict key was bad without saying which option's — nearly
  useless on a call passing a dozen options.

  Argument conversion done by the binding *before* xlsxturbo sees a value still raises a plain
  `TypeError`, unchanged and documented. That now includes `row_heights` and `defined_names`,
  which are typed in the signature rather than read by an extractor.
- **`xlsxturbo.types` declares `__all__`.** `from xlsxturbo.types import *` previously also
  bound `PathLike`, `Literal`, `TypedDict` and `Union`. It now binds exactly the 20 documented
  shapes.
- **Required option fields are marked required.** Nine shapes documented a field as "required
  at runtime but TypedDict doesn't enforce this" — `CommentOptions.text`, `ImageOptions.path`,
  `ChartOptions.type`, `SparklineOptions.range`, `CellValueOptions.value`,
  `ValidationOptions.type`, `ConditionalFormat.type`, `CheckboxOptions.checked` and
  `TextboxOptions.text`. A type checker accepted `images={"D1": {}}`, which raises at runtime.
  It can be enforced on Python 3.9, so it now is, and each requirement is tested against the
  error the runtime actually raises. `ChartSeriesOptions` keeps a documented one-of
  requirement across `values_range`/`values`/`data_range` that a `TypedDict` cannot express.

  **This can newly fail type checking on code that was always broken at runtime.** No runtime
  behaviour changed.

## [0.19.0] - 2026-07-30

### Added
- **A typed exception hierarchy, rooted at `xlsxturbo.XlsxTurboError`.** `except XlsxTurboError` now catches everything this library raises and nothing else. Five subclasses say what kind of failure it was: `ConfigurationError` (an option or argument *value*), `ConfigurationTypeError` (wrong *type*), `InputDataError` (not a supported DataFrame), `FileError` (a filesystem read or write), and `WorkbookValidationError` (well-formed configuration that Excel forbids). All six are exported from the package and covered by the type stubs.

  **This changes nothing about which builtin exception any given failure raises.** Every class also inherits the builtin its failures raised in 0.18 and earlier, so existing `except ValueError` / `except TypeError` handlers keep working untouched — verified by the 93 pre-existing assertions on builtin exception types across the suite, all of which pass unedited. `FileError` additionally inherits `OSError`, which is what makes `except OSError` work around a save for the first time; it keeps its `ValueError` base and its `Failed to save workbook to '<path>': ` message prefix, so message-matching code written against 0.18 is unaffected.

  Two mappings follow history rather than taste, and are documented as such: `InputDataError` is a `ValueError` (not a `TypeError`) because that is what an unsupported DataFrame has always raised, and a dtype problem found deep in the write pipeline arrives as `ConfigurationError` rather than `InputDataError`. `errno`, `strerror` and `filename` on a `FileError` are always `None`; the path is in the message.
- **`xlsxturbo.types` — the option shapes as a real runtime module.** The 20 option `TypedDict`s and `Literal` aliases (`HeaderFormat`, `ChartOptions`, `ValidationType`, `SheetOptions`, ...) moved out of the type stub into `python/xlsxturbo/types.py`, so annotating an option dict no longer needs a `TYPE_CHECKING` guard and an import from the compiled submodule:

  ```python
  from xlsxturbo.types import HeaderFormat

  header: HeaderFormat = {"bold": True, "bg_color": "#DDDDDD"}
  ```

  `xlsxturbo.pyi` imports the shapes rather than declaring its own copies, so there is one home per fact; it keeps the four function signatures, the exception classes and `__version__`, and drops from 650 lines to 377. The old `from xlsxturbo.xlsxturbo import HeaderFormat` still type-checks. `types.py` imports nothing beyond the standard library, so it is safe to import before the extension is built, and `tests/test_types_module.py` fails if the stub's re-export list and the runtime module drift apart.

  One caveat, verified on a real 3.9 interpreter: field annotations are strings (the module uses `from __future__ import annotations`, which is what lets a field be written `bool | str` and still import on 3.9), so `typing.get_type_hints()` on these classes fails on 3.9 and works from 3.10. Static type checking is unaffected on every version.
- **An unsupported DataFrame is now rejected before any file is created.** `df_to_xlsx` and `dfs_to_xlsx` check the frame type at the boundary rather than partway through the write, so a bad input no longer leaves a partially considered output path. Same message and same predicate as before, and DataFrame subclasses are still accepted.
- **`docs/capability-matrix.md`** — which option applies in which mode (`df_to_xlsx`, `dfs_to_xlsx`, `csv_to_xlsx`, per-sheet overrides, `constant_memory`). Generated from the Rust sources by `scripts/gen_capability_matrix.py`, so it cannot drift from the implementation; `tests/test_capability_matrix.py` fails if the committed page is stale. It makes explicit something the README never stated: `csv_to_xlsx` accepts three options and none of the formatting or feature ones — it is a straight-through fast path, not a reduced-feature DataFrame path.
- `CONTRIBUTING.md`, `SECURITY.md`, `CODE_OF_CONDUCT.md`, three issue forms and a pull-request template. `SECURITY.md` documents a scope that follows from the library only ever *writing* xlsx: the vulnerability classes affecting spreadsheet readers largely do not apply.
- `docs/roadmap-1.0.md` — the planned work between here and a 1.0 release.
- GitHub Releases now exist for every tag. The release workflow creates them going forward, with wheels and SBOMs attached; the 37 pre-existing tags were backfilled from their changelog sections.

### Changed
- `rust_xlsxwriter` 0.96 → 0.97.
- CI gained `cargo audit`, `pip-audit`, CodeQL (Python **and** Rust), dependency review, and a check that each SHA-pinned action's version comment still names that SHA. All third-party actions are pinned to commit SHAs.
- The release workflow attests build provenance for the published wheels and publishes CycloneDX SBOMs.
- Dependabot now tracks Python dev/build dependencies in addition to Cargo and Actions.
- `python-lint` installs into a project-local `.venv` and runs ruff, bandit and pyright from it, matching the documented local commands. Previously it installed into the runner's system interpreter while pyright's config pointed at `.venv`, so the gate analysed a different environment in CI than locally — and could pass one while failing the other.
- `scripts/` is covered by the ruff and pyright gates; it was previously unchecked.

### Documentation
- **The documentation is now a site.** `README.md` goes from 1289 lines to a landing page; the reference content moved into 16 pages under `docs/`, published to GitHub Pages by a new `docs` workflow. The split was done mechanically and each moved section verified byte-identical in exactly one destination, so no example or caveat was lost or reworded in transit. New pages: `api-reference.md` and `errors.md`.
- `errors.md` documents the exception hierarchy, which builtin each class keeps for backwards compatibility, and the two places the classification is deliberately coarse. Writing this page is what surfaced the I/O-as-`ValueError` wart in the first place; the hierarchy above is the fix.
- **Corrected a false claim on the front page: the command-line tool is not in the PyPI wheel.** The README stated "Available as both Python library and CLI tool" and documented `xlsxturbo in.csv out.xlsx` as if `pip install xlsxturbo` provided it. It never has — maturin packages only the extension module, confirmed by inspecting the published 0.18.0 artifact. The CLI is a Cargo `[[bin]]` target built by `cargo build --release`; the docs now say so, and `csv_to_xlsx` is the supported route from Python.
- `CONTRIBUTING.md` gained sections on working on the docs site and on building a distributable wheel, the latter absorbing the README's former "Building from Source".

## [0.18.0] - 2026-07-25

### Added
- Subclasses of `pandas.DataFrame`/`polars.DataFrame` (e.g. geopandas' `GeoDataFrame`, or a locally defined `class MyFrame(pd.DataFrame)`) are accepted. Detection is an `isinstance` check against the real classes rather than a match on the type's `__module__` prefix, which rejected every subclass — one defined in a script reports `__main__`. Unrelated duck-typed objects are still refused, since identification remains by type rather than by probing for attributes.

### Fixed
- **Saving is now atomic: a failed write can no longer destroy the file already at the output path.** `Workbook::save` truncates the destination *before* it serializes and validates, so any failure partway through — a chart range naming a sheet that does not exist, a full disk, a dropped network share — left a 0-byte file where the previous export had been, destroying it as a side effect of an error that was otherwise reported cleanly. All four save paths (`df_to_xlsx`, `dfs_to_xlsx`, and both CSV conversions) now build the workbook in a temporary file in the destination's own directory and rename it into place only on success, so the destination is always either the old file or the complete new one. When an existing file is replaced its permissions are preserved. Because the staging file is created next to the destination, that directory must exist and be writable.
- A save to a nonexistent directory reports `directory '<dir>' does not exist` instead of a raw OS error.

### Changed
These two tighten validation and can raise where a previous version silently produced output. Both reject values that never had any effect on the resulting file.

- Chart `style` is validated against Excel's documented 1-48 range. Values a `u8` silently accepted (`0`, `200`) reached rust_xlsxwriter, which discarded them and reported it only on stderr where Python cannot see it, so the chart came out with the default style and no error; values above 255 raised a "range 0-255" message that had nothing to do with Excel's limit. Matches the guard sparkline `style` has had since 0.16.1.
- `rich_text` segment formats reject cell-level keys (`border*`, `align_horizontal`, `align_vertical`, `wrap_text`) instead of accepting and silently ignoring them. A segment is an inline run inside one cell, so only font-level properties reach the XML — the accepted-but-inert keys contradicted both the `RichTextFormat` type stub and the parser's own docstring. Format the cell itself via `column_formats` or `cells` instead.

### Documentation
- README documents that writes are atomic and what that implies for the output directory; that `formula_columns` combined with `table_style` places the formula columns outside the Excel table (no banded fill, no autofilter, not covered by `column_widths`/`autofit`); and that duration columns (`pandas.Timedelta`/`numpy.timedelta64`) are written as text, with the recommended conversion.
- The strict-unknown-key note now lists `rich_text` and spells out its font-only key set.
- `AGENTS.md` gives the lint/type/security gate commands for both Windows and macOS/Linux venv layouts; the previous list was Windows-only.

### Internal
- New `TestAtomicSave` test class covering the save-failure contract in both the single- and multi-sheet paths: an existing file survives a failed save byte-for-byte, no file is created where none existed, a successful save still replaces, no staging files are left behind, and permissions are preserved.
- `OptionMap::u8` removed — chart `style` was its only caller and now range-checks via `i64`.
- The format-dict parser's `include_column_options` bool became a three-way `FormatScope` (`Font`/`Cell`/`Column`), making the rich-text key set a scope rather than a special case.

## [0.17.2] - 2026-07-23

### Fixed
- Pure-bool-dtype DataFrame columns (a pandas column whose dtype is entirely `bool`, or a polars `Boolean` column) now write real Excel booleans instead of the numbers 1/0. The `np.bool_`/`np.bool` scalar these columns yield satisfies `__index__` and was previously falling through to the numeric fallback before the boolean check.
- `autofit=True` combined with a `column_widths` dict that names specific columns but has no `'_all'` key now still autofits the remaining columns, instead of silently leaving them at Excel's default width.
- The `dfs_to_xlsx` duplicate-table-name pre-check no longer false-positives when two empty DataFrames share a `table_name`/`table_style`, since neither actually creates a table (matching the existing `row_count > 0` gate on table creation).
- Save failures (`df_to_xlsx`, `dfs_to_xlsx`, and CSV conversion) now include the output path in the error message.
- `dfs_to_xlsx` write-phase errors and `constant_memory` disabled-feature warnings now name the failing/affected sheet.

### Changed
- A per-sheet `column_widths={}` no longer suppresses `autofit` for that sheet: an explicitly empty dict now disables only the widths option, matching the "empty dict/list disables this option" convention already used elsewhere. `column_widths` combined with `autofit=True` and no `'_all'` key now autofits every column not explicitly listed, rather than dropping autofit entirely once any `column_widths` key was present.
- Wrong-typed per-sheet scalar options (e.g. `{"header": "yes"}`) now raise a context-rich `TypeError` naming the option and the offending type, instead of a generic pyo3 conversion error.
- Unknown-key error phrasing is unified through a single shared helper across `apply/*` and `parse/formats.rs` (previously "unknown font option", "Unknown format option", and similar messages varied by feature).
- Format-dict errors (header format, column formats, rich text, merged-range/border formats) now carry the owning feature/cell-ref context, e.g. `column_formats['price_*']: ...` instead of a bare `format option '...'`.
- `dfs_to_xlsx` rejects an empty `sheets` list instead of silently writing a blank workbook.
- A textbox font flag explicitly set to `None` (e.g. `font={"bold": None}`) is now treated as absent, matching the None-means-absent convention used by every other optional field, instead of raising a type error.

### Internal
- Consolidated per-feature option-dict extraction (charts, sparklines, validations, images/checkboxes/textboxes, conditional formats, format dicts) behind a single `OptionMap` view in `types.rs`, removing roughly 400 lines of near-duplicate `<feature>_string_field`/`<feature>_bool_field` wrapper functions.
- The cell-ref-keyed feature maps (`comments`, `rich_text`, `images`, `checkboxes`, `textboxes`, `charts`, `sparklines`) now use `IndexMap` instead of `HashMap`, so their iteration order follows Python dict insertion order and generated workbook XML is reproducible byte-for-byte across runs with the same input.
- New `tests/test_option_coverage.py`: a completeness-guarded test that writes a minimal workbook per per-sheet option and asserts an observable effect, so an option that is accepted/extracted but never applied in `apply_worksheet_features` fails a test instead of shipping silently.
- CI clippy now runs with `--all-targets`; `actions/setup-python` bumped v6 -> v7 across CI and release workflows.
- Integration tests (`tests/test_integration.py`) now read back comments, validations, rich text, and images via openpyxl/zipfile instead of only asserting the output file exists.
- README documents that CSV/DataFrame string values are always written as literal text, never interpreted as formulas (formula injection note).

## [0.17.1] - 2026-07-13

### Fixed
- Multi-sheet exports reject duplicate effective Excel table names before writing the conflicting sheet, including collisions introduced by sanitization or case differences.
- Column formats, conditional formats, and validations reject patterns that match no columns instead of silently omitting requested behavior; column-format dictionaries are validated before target resolution.
- Sheet, merged-range, hyperlink, and rich-text tuples reject surplus elements instead of silently discarding them.
- The internal Rust library target has a distinct name, so Windows builds no longer produce colliding library/CLI PDB paths; the Cargo package, Python module, and CLI remain `xlsxturbo`.

### Changed
- Local uv development is pinned to Python 3.14.6, and BUILD.md consistently uses uv commands.
- CLI documentation includes parallel mode; historical Windows benchmark numbers are explicitly labeled as non-comparable because dispersion was not captured.

## [0.17.0] - 2026-07-02

### Added
- CLI: new `--parallel`/`-p` flag enabling multi-core CSV parsing, mirroring the Python `parallel=True` option.
- CI: new `python-lint` job runs the documented ruff, bandit, and pyright gates; the release workflow gained a `smoke-test` job that installs each built wheel on Linux/Windows/macOS and runs the full test suite before publishing.

### Changed
- An explicitly empty per-sheet dict/list (e.g. `{"comments": {}}`) now disables the corresponding global option for that sheet instead of silently inheriting it. Empty options no longer appear in the `constant_memory` disabled-features warning. Note: per-sheet `column_widths={}` selects the explicit-widths branch and therefore also suppresses `autofit` for that sheet (consistent with non-empty dicts).
- Chart `values`/`values_range`/`data_range` and `categories`/`categories_range` must be sheet-qualified (e.g. `"Sheet1!A2:A10"`). Bare ranges now raise a clear error instead of producing a misleading message (values) or silently rendering default 1..N axis labels (categories) - the same guard sparklines received in 0.16.1.
- Unknown keys in `conditional_formats` configs (per type), `comments` dicts, `checkboxes` dicts, and `cells` dicts are now rejected with an error listing the valid keys, matching the strict validation charts, sparklines, images, textboxes, and validations already had. Previously typos were silently ignored, yielding default-styled output.
- CSV string cells preserve leading/trailing whitespace instead of being silently trimmed. Type detection still ignores surrounding whitespace (`" 123 "` stays numeric) and whitespace-only cells remain empty; the CSV and DataFrame paths now agree on string content.
- `column_widths` keys are validated: negative, non-integer, or beyond-Excel-limit (> 16383) keys raise a clear error, and explicit keys beyond the data's column count are now applied instead of silently ignored.
- `csv_to_xlsx` releases the GIL for the duration of the conversion, so other Python threads stay responsive during large sequential or parallel conversions.
- `Cargo.lock` is now tracked for reproducible builds; the CI cargo cache keys (which hash the lockfile) are effective as a result.

### Fixed
- Dates from 1899-12-31 through 1900-02-28 are now written as text instead of date serials that rendered one day late in Excel (the 1900 leap-year bug; the first correctly representable date is 1900-03-01). Applies to the CSV, Python `date`/`datetime`, and numpy `datetime64` paths.
- Hex colors containing sign characters (e.g. `"#+12345"`) are rejected instead of parsing to an unintended color.
- Subclasses of `datetime.datetime`/`datetime.date` (e.g. pendulum or freezegun types) are written as real datetimes/dates instead of falling back to their string representation.
- Out-of-range `whole_number` validation bounds report the supported i32 range instead of a misleading "must be an integer, got int" type error.
- `date_order` error messages and the CLI help now list the accepted `european` alias; runtime docstrings list the `cell` conditional-format type (supported since 0.12.0); the path-argument error message clarifies that bytes paths are unsupported.
- Benchmarks: warmup now actually runs in `--json`/`--quiet` modes, matching the stated "median of N runs after warmup" methodology.
- Documentation accuracy: README CI-matrix wording and hyperlink example prose corrected; BUILD.md job lists match the workflows; dead CHANGELOG links for never-released tags removed.

### Internal
- Dependencies: rust_xlsxwriter 0.95 -> 0.96 (table-style variant list verified unchanged; all chart/sparkline/table XML assertions pass), zlib-rs 0.6.4 -> 0.6.5 via `cargo update`; CI `actions/cache` v5 -> v6. Supersedes Dependabot PRs #18 and #17.
- The 7-touchpoint feature-wiring checklist is now committed in `AGENTS.md`.
- New signature-parity test guards `df_to_xlsx`/`dfs_to_xlsx` kwarg drift; conditional-format cell-rule tests assert operators and formulas read back via openpyxl instead of file existence; textbox tests moved to their own class; shared `tmp_xlsx` fixture and parametrized constant-memory warning tests replace copy-pasted scaffolding.

## [0.16.2] - 2026-06-25

### Fixed
- `__init__.pyi` no longer advertises the option `TypedDict`/`Literal` helpers (`SparklineOptions`, `ChartOptions`, `ValidationType`, ...) as importable from the top-level package. They are stub-only types with no runtime object, so `from xlsxturbo import SparklineOptions` raised `ImportError` at runtime despite type-checking as valid. The stub now mirrors the real runtime surface; annotate option dicts by importing these from `xlsxturbo.xlsxturbo` under `TYPE_CHECKING`.
- Sparkline `style` values outside the `u8` range (e.g. `300`) or negative now report the documented "must be in the range 1-36" message instead of a generic integer error.
- `parse_cell_range` rejects reversed ranges (e.g. `"D10:A1"`) with a clear "first cell must precede the last cell" message instead of deferring to an opaque backend error (affects `merged_ranges` and grouped sparkline locations).
- Validation docstrings now note that type aliases (e.g. `integer`/`number`/`length`) are accepted, matching the README and type stub.

### Changed
- Unified the per-feature option-extraction error messages across charts, sparklines, images, textboxes, validations, conditional formats, and column formats via a single shared `extract_field` helper, so the same kind of error reads consistently regardless of which feature surfaced it.
- Centralized the integer-overflow-to-string policy in `write.rs` behind one predicate shared by every integer write path.

### Internal
- Added a guard test ensuring every `define_options!` feature option is also a recognized per-sheet option key, preventing a silent multi-sheet feature gap.
- Added a regression test pinning `formula_columns` behavior on an empty DataFrame (the formula column is skipped when there are no data rows).

## [0.16.1] - 2026-06-25

### Fixed
- Sparkline `range` and `date_range` now raise a clear error when not sheet-qualified (e.g. `"A2:C10"` instead of `"Sheet1!A2:C10"`). Previously a bare range failed deep in the writer with an opaque "Sparkline data range not set" message. Corrected the README/CHANGELOG/docstring examples, which used bare ranges.
- Sparkline `style` is validated to the documented 1-36 range instead of being silently ignored by Excel for out-of-range values.
- A grouped sparkline location must be a single row or column; a 2D block is now rejected rather than producing unexpected placement.

## [0.16.0] - 2026-06-25

### Added
- **Sparklines** via the new `sparklines` parameter on `df_to_xlsx` and `dfs_to_xlsx`. Sparklines are mini in-cell charts. A single-cell location key (e.g. `"D2"`) places one sparkline; a range key (e.g. `"D2:D10"`) places a grouped sparkline, one per row of the data range. The `range` key (data to plot, sheet-qualified like a chart range) is required. Supported options: `type` (`line`/`column`/`win_loss`), `style` (1-36), `markers`, `high_point`, `low_point`, `first_point`, `last_point`, `negative_points`, `show_axis`, `show_hidden_data`, `group_max`, `group_min`, `right_to_left`, `column_order`, `color` and the per-point/marker colors, `line_weight`, `custom_max`, `custom_min`, and `date_range`. Like charts, sparklines are skipped under `constant_memory=True`.
  - Example: `df_to_xlsx(df, "out.xlsx", sparklines={"D2:D10": {"range": "Sheet1!A2:C10", "type": "line", "markers": True}})`

### Changed
- Refreshed `uv.lock` to the latest compatible dependency versions (numpy 2.5.0, polars 1.42.0, pyarrow 24.0.0, maturin 1.14.1, plus dev tools).

## [0.15.5] - 2026-06-20

### Changed
- Updated `pyo3` to 0.29, clearing RUSTSEC-2026-0176 and RUSTSEC-2026-0177 (neither vulnerable API was reachable from this crate; the bump is dependency hygiene). `cargo audit` is clean.

### Fixed
- List-validation length checks and autofit width estimates now count characters instead of UTF-8 bytes, so multibyte values are no longer over-counted.

### Documentation
- Replaced the stale hard-coded performance multiplier in the module docstring with a pointer to the README's machine-labeled benchmark tables.
- Documented the `cells` alignment/wrap options (`align_horizontal`, `align_vertical`, `wrap_text`) in the `df_to_xlsx`/`dfs_to_xlsx` docstrings.
- Added contextual row/column/column-name information to previously bare cell-write and column-extraction error messages.
- Restored the changelog version link references (0.13.0 through current).

### Tested
- Added CLI integration tests (`tests/cli.rs`): exit codes, the `OK rows cols` stdout contract, and the invalid-`date_order` error path.
- Added a `version()` regression test asserting it matches the installed package metadata.
- Upgraded `rich_text`, `images`, `textboxes`, `validations`, conditional-format, and `freeze_panes` happy-path tests from existence/count smoke checks to content/semantic assertions.

## [0.15.4] - 2026-06-09

### Fixed
- Prevented non-nanosecond NumPy `datetime64` values from overflowing through an unsafe nanosecond cast and writing wrapped dates.
- Preserved oversized Python integers and `i64::MIN` as strings instead of rounded floats.
- Matched CSV behavior for pre-1900 DataFrame dates by writing them as strings instead of unsupported Excel serials.
- Rejected unknown per-sheet option keys in `dfs_to_xlsx` with a valid-key list.
- Accepted pandas DataFrames with non-string column labels by stringifying labels.
- Accepted `os.PathLike` values for path arguments.

### Documentation
- Updated constant-memory documentation to describe RuntimeWarning behavior and the supported safe options.

### Refactored
- Moved shared cell-writing primitives into a leaf `write` module and split chart application into `apply/charts.rs`.
- Shared defined-name validation and worksheet creation/write setup between single-sheet and multi-sheet paths.
- Replaced the same-typed `extract_options` positional parameter list with a named raw-options struct.

### Tested
- Added regression coverage for datetime/int boundary conversions, strict per-sheet keys, multibyte table-name truncation, empty defined names, and pathlib paths.

## [0.15.3] - 2026-06-04

### Documentation
- **Timezone-aware datetimes**: Documented that tz-aware datetimes are written as their local wall-clock value with the UTC offset dropped (Excel has no timezone concept), including a normalization workaround.

### Tested
- Added behaviour tests for the datetime paths: object-dtype `Timestamp` fractional seconds, timezone-aware wall-clock (characterization), and polars datetime columns.

### Refactored
- **Single-sourced the write-option structs** - A `define_options!` macro generates `ExtractedOptions`, `EffectiveOpts`, `as_effective`, and `merge_with` from one field list, removing ~70 lines of hand-maintained boilerplate where a transposed field name was an invisible bug.
- **`constant_memory` skip warning is now derived, not hand-listed** - The disabled-feature list comes from the generated option set minus an explicit safe-options list, and a guard test forces a deliberate safe-vs-skipped decision whenever a feature option is added.
- **Removed the last inward dependency arrow** - `pydict_to_hashmap` moved from `extract` to `types` so the `apply/` modules no longer depend back up on `extract`.

## [0.15.2] - 2026-06-04

### Fixed
- **`table_name` no longer panics on multibyte characters** - A long `table_name` containing non-ASCII letters (e.g. `"é"`) could split a UTF-8 codepoint at the 255-character cap and panic across the Python boundary. The name is now truncated on a character boundary and the call succeeds.
- **Empty `defined_names` keys raise `ValueError` instead of panicking** - A defined name that is empty (`""`) or has an empty local part (e.g. `"Sheet1!"`) now produces a clear `ValueError` instead of an uncatchable panic from the underlying writer.
- **Chart `series` items reject unknown keys** - A typo in a series-item option (e.g. `categorie_range` instead of `categories_range`) now raises a clear error listing the valid keys, matching the strict-validation behaviour of top-level chart options instead of silently dropping the value.

### Changed
- **Type stub `ChartType` lists all accepted aliases** - `col`, `donut`, and the `stacked_*` / `percent_stacked_*` spellings the parser already accepts are now part of the `ChartType` Literal so type-checkers accept them.
- Updated the package classifier from Beta to Production/Stable to match the documented and tested API surface.
- Added changelog and roadmap project URLs to package metadata.

### Refactored
- **Shared optional-field extraction** - The ~20 near-identical per-feature `*_field` extractor helpers across `apply/` and `parse/formats.rs` now delegate to a single `extract_opt` helper, removing duplicated get/None-check/extract/error logic while preserving every error message.
- **`constant_memory` skip-warning co-located with the skip** - The warning that lists features disabled by `constant_memory` now lives next to the code that actually skips them, so the two can no longer drift out of sync.

### Documentation
- Added README trust signals with CI, PyPI, Python version, and license badges.
- Added a project status section that summarizes tested platforms, versioning expectations, and API scope.
- Updated the roadmap so completed chart, checkbox, and textbox work no longer appears in planned sections.
- Clarified benchmark artifact output and the append-mode limitation in the README.

## [0.15.1] - 2026-05-25

### Documentation
- **Added README benchmarks for macOS** - Added a second 100,000 row x 50 column performance table from a MacBook run while preserving the existing Windows/AMD Ryzen reference table.
- **Updated datetime precision notes** - Documented that stored datetime serials preserve sub-second precision while the default display format shows whole seconds.

### Fixed
- **Preserved pandas `datetime64[ns]` columns** - Normal pandas datetime columns now write as Excel datetime cells, and `NaT` values remain empty, instead of falling back to strings from NumPy scalars.
- **Preserved fractional seconds in datetime serials** - CSV, Python, pandas, and polars datetimes now include sub-second precision in the stored Excel serial value.

### Dependencies
- **Completed benchmark dev dependencies** - Added `xlsxwriter` and `pyarrow` to the `dev` extra so the documented pandas+xlsxwriter and polars benchmark paths run after `uv sync --extra dev`.
- **Added maturin to dev dependencies** - `uv run maturin develop --release` now works after syncing the dev extra.

## [0.15.0] - 2026-05-16

### Added
- **Native Excel charts** - Embedded editable Excel charts via the new `charts` parameter. Supports common chart types (`bar`, `column`, `line`, `area`, `pie`, `doughnut`, `radar`, `scatter`, `stock` and stacked variants), single-series `data_range`/`values_range`, multi-series `series`, categories, title, axis names, size, offsets, style, data tables, and legend controls. Works in both `df_to_xlsx` and `dfs_to_xlsx` (including per-sheet options).

## [0.14.1] - 2026-05-14

### Fixed
- **`cargo test` works outside maturin builds** - `pyo3/extension-module` is now enabled by maturin instead of the default Cargo dependency path, fixing normal Rust test linking on macOS.
- **Validation configs now fail loudly on typos and wrong range types** - `validations` rejects unknown keys and present-but-invalid `min`/`max` values instead of silently defaulting to unbounded ranges.
- **Nested format containers now reject wrong types** - `column_formats`, `merged_ranges` formats, and `rich_text` tuple formats now raise clear errors when a format value is not a dict.
- **Per-sheet option extraction is strict** - `dfs_to_xlsx` per-sheet options now reject wrong container types instead of silently ignoring them.
- **`cells.wrap_text` validates types** - Wrong-type values now raise a clear `TypeError`.

### Refactored
- **Split feature application modules** - `src/apply.rs` is now a facade over focused `apply/` modules for annotations, cells, conditional formats, dimensions, formulas, media, rich text, and validations.
- **Split parser utilities** - `src/parse.rs` is now a facade over focused parser modules for cell refs, colors, formats, patterns, tables, and values.
- **Split Python integration tests by feature family** - The monolithic test file is now organized into focused test modules with shared helpers.

### Dependencies
- **Updated `rust_xlsxwriter`** - Bumped from `0.94` to `0.95`.
- **Refreshed development lockfile** - Updated Python dev dependency lock entries.

## [0.14.0] - 2026-04-21

### Added
- **Textboxes** - Floating text shapes via the new `textboxes` parameter. Simple form `{"B2": "text"}` for a bare string, dict form with `text` + `width`/`height` (pixels), `x_offset`/`y_offset` (pixels), `font` (sub-dict with `name`/`size`/`bold`/`italic`/`underline`/`color`), `fill_color`, `line_color`, and `alt_text`. Works in both `df_to_xlsx` and `dfs_to_xlsx` (including per-sheet options). Unknown top-level and font keys produce errors listing the valid options.
- **`parse_color_enum` helper** - Internal helper in `parse.rs` returning a `rust_xlsxwriter::Color` (wraps existing `parse_color`). Used by shapes; will be reused by sparklines and charts in upcoming releases.

## [0.13.0] - 2026-04-21

### Added
- **Checkboxes** - Interactive cell checkboxes via the new `checkboxes` parameter. Accepts `{"A1": True}` for a bare bool or `{"A3": {"checked": True, "format": {"bg_color": "#C6EFCE"}}}` for a checkbox with an attached cell format. Works in both `df_to_xlsx` and `dfs_to_xlsx` (including per-sheet options).

## [0.12.5] - 2026-04-18

### Fixed
- **Format option typos and wrong types now raise errors** - Unknown keys in `header_format`, `column_formats`, and `conditional_formats[...]['format']` dicts (e.g. `"color"` instead of `"font_color"`) now produce a clear error listing the valid options; bool/string/number fields error on wrong types instead of silently being ignored. Previously typos and type mismatches were silent no-ops that produced unformatted output.
- **Image and validation options validate types** - `images[...]` options (`scale_width`, `scale_height`, `alt_text`) and validation `input_message`/`error_message`/`input_title`/`error_title` fields error on wrong types rather than silently dropping them. Unknown image options are rejected with a list of valid keys.

### Improved
- **CSV parallel mode bounds intermediate parsing storage to one chunk** - `csv_to_xlsx(parallel=True)` now streams the CSV in 10,000-row chunks (parse-in-parallel → write → drop → next chunk) instead of buffering the entire file twice in memory. The worksheet retains its populated cells until the save.
- **DataFrame write hot-path avoids per-cell Python type lookup for primitives** - Bool/int/float/string cells skip the `value.get_type().name()` PyO3 round-trip; only date/datetime/numpy-scalar/NA paths still need it. Measurable on wide numeric DataFrames.

### Refactored
- **Split `apply_single_conditional_format` into per-type helpers** - `apply_2_color_scale`, `apply_3_color_scale`, `apply_data_bar`, `apply_icon_set`, `apply_cell_conditional`. The cell-rule dispatch flattens from a 5-level-nested match to three sequential `match`es (blanks / text / range / single-value) via `add_cell_cf!` / `add_viz_cf!` macros. Adding a new criteria is now a 1-2 line change.
- **Rich text uses a dedicated narrow format parser** - `parse_rich_text_format` excludes `num_format` (meaningless for inline text runs) to match the `RichTextFormat` type stub contract.
- **Removed redundant `BufReader` layer** - `csv::ReaderBuilder::buffer_capacity(1MB)` replaces a `BufReader` sitting on top of an already-buffering reader.

### Dependencies
- **Minor bumps** - `csv` 1.3 → 1.4, `clap` 4.5 → 4.6, `rayon` 1.10 → 1.12, `indexmap` 2.7 → 2.14. Transitives: `hashbrown` 0.16 → 0.17 plus 15 other patch/minor updates via `cargo update`.

## [0.12.4] - 2026-04-03

### Fixed
- **Pre-1900 dates no longer produce invalid Excel serial numbers** - Dates before 1900-01-01 (both date and datetime) are now written as strings instead of negative serial numbers that render as `#####` in Excel
- **`constant_memory` warning now uses `RuntimeWarning`** - Previously emitted a generic `UserWarning`; now uses `RuntimeWarning` for proper filtering with `warnings.filterwarnings()`

### Refactored
- **Split `features.rs` into `extract.rs` + `apply.rs`** - Extraction (Python-to-Rust) and application (Rust-to-Excel) logic separated into focused modules (~500 and ~940 LOC respectively), improving maintainability
- **Added `SheetConfig::merge_with()` method** - Replaces 38 lines of repetitive per-sheet option merging in `dfs_to_xlsx` with a single method call; adding new options is now a one-place change
- **Moved unit tests to `parse.rs`** - Tests now live alongside the code they verify, following Rust conventions

### Tests
- **7 new Rust unit tests** - `naive_datetime_to_excel` (3), `parse_icon_type` (3), `naive_date_to_excel_pre_epoch` (1)
- **8 new Python integration tests** - CSV error paths, `constant_memory` warning emission, `defined_names` verification, `formula_columns` with `header=False` regression, pre-epoch date handling
- **Module-level openpyxl guard** - Tests now skip loudly via `pytest.mark.skipif` instead of silently passing without content verification

### Documentation
- **CHANGELOG** - Added missing version link entries for v0.10.5 through v0.12.3

## [0.12.3] - 2026-03-17

### Fixed
- **Linux x86_64 wheels now work on Python 3.9+** - Release workflow switched from `manylinux2014` (Python 3.8 only) to `manylinux_2_28` with `--find-interpreter`, producing proper `abi3` wheels instead of `cp38-cp38` wheels
- **Invalid datetime/date values now raise errors** - Previously, invalid dates from Python objects (e.g., month=13) silently fell through to string conversion; now returns a clear error message
- **Improved test assertion** - `test_parse_float` uses `assert!(matches!(...))` instead of bare `panic!`

### Improved
- **Reduced internal parameter counts** - Introduced `WriteConfig` struct to group scalar sheet configuration, reducing `write_sheet_data` from 11 to 5 parameters and `apply_worksheet_features` from 16 to 10
- **Contextual error messages throughout** - All `.map_err(|e| e.to_string())` calls replaced with descriptive `format!("Context: {}", e)` messages
- **CI cargo caching** - Added `actions/cache@v4` for Rust dependencies across all CI jobs
- **CI pip caching** - Added `cache: 'pip'` to all `setup-python` steps
- **CI platform coverage** - Windows and macOS now test Python 3.9 + 3.12 (was only 3.12)

### Documentation
- **README** - Added documentation for `defined_names` and `cells` parameters with usage examples
- **README** - Updated feature list with v0.11.0+ features (defined names, arbitrary cells, borders, alignment)
- **README/type stubs** - Added `formula_columns` and `cells` to `constant_memory` disabled features list
- **Type stubs** - Fixed `column_widths` and `row_heights` value types from `float` to `int | float`
- **Type stubs** - Documented validation `min`/`max` default behavior

### Tests
- **Per-sheet cells** - Added `TestCellsPerSheet` (4 tests) covering 3-tuple SheetOptions with cells
- **Cells formatting** - Added `TestCellsFormatting` (5 tests) covering alignment and wrap_text options

## [0.12.2] - 2026-03-16

### Fixed
- **`autofit=True` + `column_widths={'_all': N}` now caps instead of overriding** - columns are autofit to content then capped at N (`min(content_width, cap)`), matching the documented behavior (#13)

## [0.12.1] - 2026-03-16

### Fixed
- **Table creation crash when `header=False`** - Excel tables require a header row; table creation is now skipped when `include_header` is false, preventing `Table must have at least one row` errors (#12)

## [0.12.0] - 2026-03-16

### Added
- **Per-side border styles** - Fine-grained border control for `column_formats` and `header_format`
  - `border` now accepts string style names: `'border': 'thick'` (all 4 sides)
  - Per-side keys: `border_left`, `border_right`, `border_top`, `border_bottom`
  - Per-side keys accept `True` (= thin) or a style name string
  - `border_color` for setting border color (`'#RRGGBB'` or named color, applies to all sides)
  - 13 border styles: thin, medium, thick, dashed, dotted, double, hair, medium_dashed, dash_dot, medium_dash_dot, dash_dot_dot, medium_dash_dot_dot, slant_dash_dot
  - Works in both `column_formats` and `header_format`
  - Backward compatible: `'border': True` still works (thin, all sides)
  - Example: `column_formats={'col': {'border_right': 'thick'}}`
- **Text alignment** - `align_horizontal`, `align_vertical`, and `wrap_text` formatting options
  - Available in `header_format`, `column_formats`, `merged_ranges`, and `cells`
  - Horizontal: `'left'`, `'center'`, `'right'`, `'fill'`, `'justify'`, `'center_across'`, `'distributed'`
  - Vertical: `'top'`, `'center'`, `'bottom'`, `'justify'`, `'distributed'`
  - `wrap_text: True` enables text wrapping within cells
  - Example: `column_formats={'description': {'align_horizontal': 'left', 'wrap_text': True}}`
- **Rule-based conditional formatting** - `type: 'cell'` in `conditional_formats` for value-based highlighting
  - Comparison criteria: `equal_to`, `not_equal_to`, `greater_than`, `less_than`, `greater_than_or_equal_to`, `less_than_or_equal_to`
  - Range criteria: `between`, `not_between` (with `min_value`/`max_value`)
  - Text criteria: `containing`, `not_containing`, `begins_with`, `ends_with`
  - Special: `blanks`, `no_blanks`
  - `format` key accepts all column format options (bg_color, font_color, bold, border, etc.)
  - Multiple rules per column: pass a list of config dicts instead of a single dict
  - Example: `conditional_formats={'status': {'type': 'cell', 'criteria': 'equal_to', 'value': 'ERROR', 'format': {'bg_color': '#FF0000'}}}`

## [0.11.0] - 2026-03-15

### Added
- **Defined names** - `defined_names` parameter for workbook-level named ranges
  - Dict mapping name to Excel reference: `defined_names={"MyRange": "=Sheet1!$A$1:$D$100"}`
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()`
- **Arbitrary cell writes** - `cells` parameter for writing values to specific cells
  - Simple values: `cells={"B9": "Label", "B10": 42}`
  - With number format: `cells={"D6": {"value": "000123456789", "num_format": "@"}}`
  - Cells are written after DataFrame data, allowing overwrite of data cells
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides

## [0.10.6] - 2026-03-12

### Fixed
- **Polars DataFrame detection now checks module name** - `is_polars_dataframe` checks `__module__` instead of duck-typing attributes, preventing misidentification of non-DataFrame objects with `.schema` attribute (e.g., Pydantic models)

### Changed
- **CI uses pytest** - Integration tests now run via `pytest tests/ -v` instead of `python tests/test_features.py`, with proper test discovery and failure reporting
- **CI Python dependencies pinned** - `pandas>=2,<3`, `polars>=1,<2`, `openpyxl>=3,<4`, `pytest>=8,<9`, `maturin>=1.4,<2.0` to prevent unexpected breakage from upstream releases
- **`parse_table_style` uses macro** - Replaced 79-line match statement with `table_style_match!` macro; added version sync comment for `rust_xlsxwriter` 0.94
- **Dependencies** - Updated `rust_xlsxwriter` 0.93 -> 0.94, `actions/upload-artifact` v4 -> v7, `actions/download-artifact` v7 -> v8

### Refactored
- **Extracted `apply_worksheet_features` from `write_sheet_data`** - Feature application (table, formulas, conditional formats, freeze panes, widths, heights, merged ranges, hyperlinks, comments, validations, rich text, images) moved to a dedicated function with a single `constant_memory` early-return gate instead of 12 scattered checks
- **Removed redundant `constant_memory` parameter** from `apply_column_widths_with_autofit_cap` (caller already guards)

### Tests
- Added 22 new Rust unit tests: `parse_cell_ref` (basic, case-insensitive, max column, overflow, Excel max, row zero, empty, no row, no column), `parse_cell_range` (basic, invalid), `parse_color` (hex, named, invalid, whitespace), `sanitize_table_name` (valid, special chars, digit prefix, truncation, empty), `parse_table_style` (valid, invalid), `naive_date_to_excel` (epoch, known date), `DateOrder::parse`

## [0.10.5] - 2026-03-02

### Fixed
- **Formula columns overwrite data when `header=False`** - `apply_formula_columns` no longer hardcodes the formula header to row 0; headers are only written when `include_header=True`, preventing data loss when combining `header=False` with `formula_columns`
- **`parse_cell_ref` overflow on adversarial input** - Column letter fold now uses `checked_mul`/`checked_add` instead of wrapping arithmetic, returning a clear error on pathologically long column strings

### Changed
- **Minimum Python version raised to 3.9** - Type stubs use PEP 585 lowercase generics (`list[str]`, `dict[str, ...]`) which require Python 3.9+. Python 3.8 reached EOL in October 2024. Updated `requires-python`, PyO3 ABI tag (`abi3-py39`), and classifiers accordingly
- **`clap` is now an optional dependency** - CLI argument parser is gated behind a `cli` feature flag (enabled by default), reducing compile time for library-only builds (Python extension)
- **CI Python test matrix** - Integration tests now run on Python 3.9, 3.12, and 3.14 (previously only 3.12)
- **Completed Python docstrings** - `df_to_xlsx` and `dfs_to_xlsx` docstrings now document all parameters including `table_name`, `formula_columns`, `merged_ranges`, `hyperlinks`, `comments`, `validations`, `rich_text`, and `images`
- **`_all` width cap documentation** - Clarified that `_all` sets a uniform width rather than capping autofit results, since `rust_xlsxwriter` does not expose autofitted widths for reading

### Refactored
- **`write_py_value_with_format` reduced from 252 to ~90 lines** - Extracted `write_str`, `write_num`, `write_bool`, `write_int`, `write_float` helpers to eliminate 10x duplicated format/no-format dispatch
- **`extract_sheet_info` reduced from 170 to ~60 lines** - Introduced `extract_scalar!`, `extract_dict_field!`, `extract_list_field!` macros to replace 13 copy-pasted extraction blocks
- **`pydict_to_hashmap` helper** - Replaced 6 duplicated `HashMap<String, Py<PyAny>>` extraction blocks with a single reusable function
- **Explicit imports in `features.rs`** - Replaced `use crate::types::*` glob import with explicit type imports
- **Dependencies** - Updated indirect dependencies via `cargo update` (js-sys, wasm-bindgen, tempfile, zlib-rs)

## [0.10.4] - 2026-02-23

### Fixed
- **Boolean column formatting ignored** - Boolean values now correctly receive column formatting via `write_boolean_with_format` instead of being written without format
- **formula_columns not disabled in constant_memory mode** - Formula columns are now correctly skipped when `constant_memory=True`, matching the documented behavior
- **Cell reference column overflow** - `parse_cell_ref` now validates columns against Excel's maximum (XFD = 16384) using u32 intermediate arithmetic instead of silently wrapping u16
- **Unchecked arithmetic in formula/row operations** - Row and column index calculations now use `checked_add` to prevent silent overflow on extremely large datasets
- **Dead code** - Removed unreachable `extract::<bool>()` fallback in `write_py_value_with_format`

### Changed
- **Deduplicated write logic** - Extracted shared `write_sheet_data` function (~200 lines) used by both `convert_dataframe_to_xlsx` and `dfs_to_xlsx`, eliminating ~300 lines of duplicated code
- **Reference-based option merging** - New `EffectiveOpts` struct uses references instead of cloning, avoiding unnecessary allocations when merging per-sheet and global options in `dfs_to_xlsx`
- **`extract_sheet_info` refactored** - Now delegates to existing `extract_*` functions instead of reimplementing parsing inline
- **constant_memory warnings** - When `constant_memory=True` is used with incompatible options, a Python `warnings.warn()` is now emitted listing the disabled features
- **Dependencies** - Updated `pyo3` 0.28.1 → 0.28.2 (fixes RUSTSEC-2026-0013)
- **Metadata** - Added Python 3.13 and 3.14 classifiers to pyproject.toml

## [0.10.3] - 2026-02-16

### Fixed
- **Large integer precision loss** - Integers exceeding 2^53 are now written as strings instead of silently losing precision when cast to f64
- **Numpy int extraction order** - Numpy integer types (e.g. `numpy.int64`) now go through i64 extraction before f64 fallback, preventing precision loss for large values
- **Unchecked column index casts** - CSV sequential path now uses `u16::try_from` with clear error messages instead of unchecked `as u16` casts
- **CLI branding** - Replaced 4 remaining `fast_xlsx` references in `main.rs` with `xlsxturbo`
- **Undocumented `.unwrap()`** - Changed Excel epoch date `.unwrap()` to `.expect()` with explanation

### Changed
- **DataFrame type detection** - Extracted `is_polars_dataframe()` and `extract_columns()` helpers into `types.rs`, replacing 4 duplicated detection blocks across `convert.rs` and `lib.rs`
- **Documentation** - Added `constant_memory` disabled features list to Python docstrings; added "Known Limitations" section to README (datetime precision, large integers)
- **CI** - Bumped `actions/setup-python` from v5 to v6

### Tests
- Added `TestUnicodeAndSpecialData` class with 10 new tests: Unicode/CJK column names and data, emoji, mixed-type columns, None/NaT/pd.NA handling, all-None columns, large integer precision, CSV with BOM, CSV with CRLF, CSV with quoted delimiters, Polars Unicode
- Total: 93 Python integration tests, 12 Rust unit tests

## [0.10.2] - 2026-02-06

### Fixed
- **Wildcard pattern panic** - `matches_pattern("*")` no longer panics on lone `*` pattern
- **Silent datetime defaults** - Datetime/date attribute extraction now propagates errors instead of silently defaulting to 1900
- **Index overflow safety** - Row count and column count use checked casts (`u32::try_from`, `u16::try_from`) instead of `as` casts
- **PyPI URL in release workflow** - Fixed leftover `fast_xlsx` reference to `xlsxturbo`
- **Validation type aliases** - Added `whole`, `integer`, `number`, `textlength`, `length` aliases to type stubs
- **CHANGELOG accuracy** - `constant_memory` entry now lists all 12 disabled features

### Changed
- **Module split** - Split monolithic `lib.rs` into `convert.rs`, `parse.rs`, `features.rs`, `types.rs`
- **Deduplicated option extraction** - New `ExtractedOptions` struct reduces `convert_dataframe_to_xlsx` from 22 to 12 parameters
- **Merged format parsers** - `parse_header_format` and `parse_column_format` share a single `parse_format_dict` implementation
- **Dependencies** - Updated `pyo3` 0.27 -> 0.28, `rust_xlsxwriter` 0.92 -> 0.93
- **CI** - Added Python integration test job (83 tests with pandas, polars, openpyxl)
- **PEP 561** - Added `py.typed` marker file for type checker support

### Tests
- Added `TestConditionalFormatting` (5 tests), `TestConstantMemoryMode` (3 tests), `TestRowHeights` (3 tests)
- Upgraded ~10 shallow tests with openpyxl content verification (column widths, table names, header formats, validations, comments)
- Total: 83 Python integration tests, 12 Rust unit tests

## [0.10.1] - 2026-01-16

### Changed
- **Benchmark suite reorganization** - Moved benchmarks to `benchmarks/` directory
  - New `benchmarks/benchmark.py` - comprehensive comparison vs polars, pandas+openpyxl, pandas+xlsxwriter
  - Moved `benchmark_parallel.py` to `benchmarks/`
  - Removed obsolete `benchmark.py` (referenced old Rust binary)
- **README Performance section** - Updated with reproducible benchmark methodology
  - Changed performance claim from "~25x faster" to "~6x faster" (accurate for typical workloads)
  - Added disclaimer that results vary by system
  - Linked to Benchmarking section for running your own tests

## 0.10.0 - 2026-01-16

### Added
- **Comments/Notes** - Add cell annotations with optional author
  - Simple text: `comments={'A1': 'Note text'}`
  - With author: `comments={'A1': {'text': 'Note', 'author': 'John'}}`
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
- **Data Validation** - Add dropdowns and constraints to columns
  - List (dropdown): `validations={'Status': {'type': 'list', 'values': ['Open', 'Closed']}}`
  - Whole number: `validations={'Score': {'type': 'whole_number', 'min': 0, 'max': 100}}`
  - Decimal: `validations={'Price': {'type': 'decimal', 'min': 0.0, 'max': 999.99}}`
  - Text length: `validations={'Code': {'type': 'text_length', 'min': 3, 'max': 10}}`
  - Supports input/error messages: `input_title`, `input_message`, `error_title`, `error_message`
  - Supports column patterns (like `column_formats`)
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
- **Rich Text** - Multiple formats within a single cell
  - Format segments: `rich_text={'A1': [('Bold', {'bold': True}), ' normal text']}`
  - Supports: `bold`, `italic`, `font_color`, `bg_color`, `font_size`, `underline`
  - Mix formatted and plain text segments
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
- **Images** - Embed PNG, JPEG, GIF, BMP images in cells
  - Simple path: `images={'B5': 'logo.png'}`
  - With options: `images={'B5': {'path': 'logo.png', 'scale_width': 0.5, 'scale_height': 0.5}}`
  - Options: `path`, `scale_width`, `scale_height`, `alt_text`
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides

### Notes
- All new features are disabled in `constant_memory` mode (they require random access)
- Data validation list values are limited to 255 total characters (Excel limitation)

## [0.9.0] - 2026-01-15

### Added
- **Conditional formatting** - Visual formatting based on cell values
  - `2_color_scale`: Gradient from min_color to max_color
  - `3_color_scale`: Three-color gradient with min/mid/max colors
  - `data_bar`: In-cell bar chart with customizable color, direction, solid fill
  - `icon_set`: Traffic lights, arrows, flags (3/4/5 icons), with reverse and icons_only options
  - Supports column name patterns: `'price_*': {'type': 'data_bar', ...}`
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
  - Example: `conditional_formats={'score': {'type': '2_color_scale', 'min_color': '#FF0000', 'max_color': '#00FF00'}}`
- **Formula columns** - Add calculated columns with Excel formulas
  - Use `{row}` placeholder for row numbers (1-based)
  - Columns appear after data columns
  - Order preserved (first formula = first new column)
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
  - Example: `formula_columns={'Total': '=A{row}+B{row}', 'Percentage': '=C{row}/D{row}*100'}`
- **Merged cells** - Merge cell ranges for headers, titles, and grouped labels
  - Uses Excel notation for ranges (e.g., 'A1:D1')
  - Optional formatting with HeaderFormat options (bold, colors, etc.)
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
  - Example: `merged_ranges=[('A1:C1', 'Title'), ('A2:C2', 'Subtitle', {'bold': True})]`
- **Hyperlinks** - Add clickable links to cells
  - Uses Excel notation for cell reference (e.g., 'A1', 'B5')
  - Optional display text (defaults to URL if not provided)
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()` with per-sheet overrides
  - Example: `hyperlinks=[('A2', 'https://example.com'), ('B2', 'https://google.com', 'Google')]`

## [0.8.0] - 2026-01-15

### Added
- **Date order parameter** - `date_order` for `csv_to_xlsx()` to handle ambiguous dates
  - `"auto"` (default): ISO first, then European (DMY), then US (MDY)
  - `"mdy"` or `"us"`: US format where 01-02-2024 = January 2nd
  - `"dmy"` or `"eu"`: European format where 01-02-2024 = February 1st
  - Also available in CLI: `--date-order us`
- **BUILD.md** - Developer guide for building, testing, and releasing

### Fixed
- **Pattern matching order** - `column_formats` patterns now match in definition order (first match wins). Previously, HashMap iteration order was non-deterministic.
- **Empty DataFrame with table_style** - No longer crashes; tables are skipped when DataFrame has no data rows
- **Hex color validation** - Colors like `#FF` now raise descriptive error instead of silently misparsing
- **Invalid table_style validation** - Unknown styles now raise error instead of silently defaulting to Medium9
- **CLI division by zero** - Instant conversions now show "instant rows/sec" instead of "inf"

### Changed
- Uses `indexmap` crate to preserve pattern insertion order
- Updated `pyo3` 0.23 → 0.27, `rust_xlsxwriter` 0.79 → 0.92
- Added Dependabot for automated dependency updates

## [0.7.0] - 2025-12-28

### Added
- **Column formatting with wildcards** - `column_formats` parameter for styling columns by pattern
  - Wildcard patterns: `prefix*`, `*suffix`, `*contains*`, or exact match
  - Format options: `bg_color`, `font_color`, `num_format`, `bold`, `italic`, `underline`, `border`
  - Example: `column_formats={'price_*': {'bg_color': '#D6EAF8', 'num_format': '$#,##0.00', 'border': True}}`
  - Available in both `df_to_xlsx()` and `dfs_to_xlsx()`
  - Per-sheet column formats via options dict in `dfs_to_xlsx()`

## [0.6.0] - 2025-12-08

### Added
- **Global column width cap** - `column_widths={'_all': 50}` to cap all columns at a maximum width
  - Can be combined with specific column widths: `{0: 20, '_all': 50}` (specific overrides '_all')
  - Works with autofit as a cap: `autofit=True, column_widths={'_all': 30}` fits then caps
- **Table name parameter** - `table_name="MyTable"` to set custom Excel table names
  - Invalid characters are automatically sanitized (spaces/special chars become underscores)
  - Names starting with digits get underscore prefix (Excel requirement)
  - Per-sheet table names in `dfs_to_xlsx()` via options dict
- **Header styling** - `header_format={'bold': True, 'bg_color': '#4F81BD', 'font_color': 'white'}`
  - Supported options: `bold`, `italic`, `font_color`, `bg_color`, `font_size`, `underline`
  - Colors accept hex (`#RRGGBB`) or named colors (white, black, red, blue, etc.)
  - Per-sheet header formats in `dfs_to_xlsx()` via options dict
- Per-sheet options now support: `table_name`, `header_format`, `column_widths` with '_all'

### Changed
- `column_widths` parameter now accepts both integer keys (`{0: 20}`) and string keys (`{"_all": 50}`)

## 0.5.0 - 2025-12-08

### Added
- **Per-sheet options for `dfs_to_xlsx()`** - override global settings per sheet
  - Each sheet can now be a 3-tuple: `(df, sheet_name, options_dict)`
  - Options dict supports: `header`, `autofit`, `table_style`, `freeze_panes`, `column_widths`, `row_heights`
  - Old 2-tuple API `(df, sheet_name)` still works (backward compatible)
  - Example: `[(df1, "Data", {"table_style": "Medium2"}), (df2, "Instructions", {"header": False})]`
- `SheetOptions` TypedDict for type hints

### Changed
- `dfs_to_xlsx()` signature now accepts mixed tuple formats internally
- Updated type stubs with new `SheetOptions` class and updated `dfs_to_xlsx` signature

## [0.4.1] - 2025-12-07

### Fixed
- Updated type stubs to include v0.4.0 parameters (`column_widths`, `row_heights`, `constant_memory`)
- Cleaned up ROADMAP.md

## [0.4.0] - 2025-12-07

### Added
- `constant_memory` parameter - minimize RAM usage for very large files
  - Uses rust_xlsxwriter's streaming mode to flush rows to disk
  - Ideal for files with millions of rows
  - Note: Disables `table_style`, `freeze_panes`, `row_heights`, `autofit`, `conditional_formats`, `formula_columns`, `merged_ranges`, `hyperlinks`, `comments`, `validations`, `rich_text`, and `images`
  - Column widths still work in constant memory mode
  - Example: `xlsxturbo.df_to_xlsx(df, "big.xlsx", constant_memory=True)`
- `column_widths` parameter - set custom column widths by index
  - Dict mapping column index (0-based) to width in characters
  - Example: `column_widths={0: 25, 1: 15, 3: 30}`
- `row_heights` parameter - set custom row heights by index
  - Dict mapping row index (0-based) to height in points
  - Example: `row_heights={0: 22, 5: 30}`
- All new parameters available in `df_to_xlsx()` and `dfs_to_xlsx()`

## [0.3.0] - 2025-12-05

### Added
- `autofit` parameter - automatically adjust column widths to fit content
- `table_style` parameter - apply Excel table formatting with 61 built-in styles
  - Light styles: Light1-Light21
  - Medium styles: Medium1-Medium28
  - Dark styles: Dark1-Dark11
  - Tables include autofilter dropdowns and banded rows
- `freeze_panes` parameter - freeze header row for easier scrolling
- All new parameters available in both `df_to_xlsx()` and `dfs_to_xlsx()`

### Changed
- Updated type stubs with new parameters and documentation

## 0.2.0 - 2025-12-05

### Added
- `df_to_xlsx()` function for direct DataFrame export (pandas and polars)
- `dfs_to_xlsx()` function for writing multiple DataFrames to separate sheets
- `parallel=True` option for `csv_to_xlsx()` using multi-core processing
- Type preservation for DataFrame columns:
  - Python int/float → Excel numbers
  - Python bool → Excel booleans
  - datetime.date → Excel dates with formatting
  - datetime.datetime / pandas.Timestamp → Excel datetimes with formatting
  - None/NaN/NaT → Empty cells
- Type stubs for better IDE support
- rayon dependency for parallel processing

### Changed
- Updated documentation to include DataFrame and parallel processing examples

## [0.1.0] - 2025-12-04

### Added
- Initial release
- Python bindings via PyO3
- `csv_to_xlsx()` function for converting CSV files to Excel format
- Automatic type detection from CSV strings:
  - Integers and floats → Excel numbers
  - Booleans (`true`/`false`, case-insensitive) → Excel booleans
  - Dates (YYYY-MM-DD, DD/MM/YYYY, etc.) → Excel dates with formatting
  - Datetimes (ISO 8601) → Excel datetimes with formatting
  - NaN/Inf → Empty cells
  - Empty strings → Empty cells
- CLI tool for command-line usage
- Support for custom sheet names
- Verbose mode for progress reporting

[0.18.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.18.0
[0.17.2]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.17.2
[0.17.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.17.1
[0.17.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.17.0
[0.16.2]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.16.2
[0.16.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.16.1
[0.16.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.16.0
[0.15.5]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.15.5
[0.15.4]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.15.4
[0.15.3]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.15.3
[0.15.2]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.15.2
[0.15.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.15.1
[0.15.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.15.0
[0.14.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.14.1
[0.14.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.14.0
[0.13.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.13.0
[0.12.5]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.12.5
[0.12.4]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.12.4
[0.12.3]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.12.3
[0.12.2]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.12.2
[0.12.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.12.1
[0.12.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.12.0
[0.11.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.11.0
[0.10.6]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.10.6
[0.10.5]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.10.5
[0.10.4]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.10.4
[0.10.3]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.10.3
[0.10.2]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.10.2
[0.10.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.10.1
[0.9.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.9.0
[0.8.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.8.0
[0.7.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.7.0
[0.6.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.6.0
[0.4.1]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.4.1
[0.4.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.4.0
[0.3.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.3.0
[0.1.0]: https://github.com/tstone-1/xlsxturbo/releases/tag/v0.1.0
