"""Type stubs for the xlsxturbo compiled (Rust) extension module.

Declares what the compiled module actually provides: four functions, the version
string, and the exception classes built in ``src/errors.rs``. The option shapes
live in ``xlsxturbo.types`` -- a real runtime module -- and are re-exported here
so that ``from xlsxturbo.xlsxturbo import HeaderFormat`` keeps type-checking for
code written before they moved.
"""

from collections.abc import Mapping, Sequence
from datetime import date, datetime

from xlsxturbo.types import (
    ArrayFormulaOptions as ArrayFormulaOptions,
    BinaryWriter as BinaryWriter,
    CellValueOptions as CellValueOptions,
    ChartAxisOptions as ChartAxisOptions,
    ChartCombineOptions as ChartCombineOptions,
    ChartDataLabelOptions as ChartDataLabelOptions,
    ChartDataTableOptions as ChartDataTableOptions,
    ChartElementFormat as ChartElementFormat,
    ChartErrorBarsOptions as ChartErrorBarsOptions,
    ChartFill as ChartFill,
    ChartFont as ChartFont,
    ChartLine as ChartLine,
    ChartMarkerOptions as ChartMarkerOptions,
    ChartOptions as ChartOptions,
    ChartSeriesOptions as ChartSeriesOptions,
    ChartTrendlineOptions as ChartTrendlineOptions,
    ChartType as ChartType,
    ChartUpDownBars as ChartUpDownBars,
    CheckboxOptions as CheckboxOptions,
    ColumnFormat as ColumnFormat,
    ColumnGroup as ColumnGroup,
    CommentOptions as CommentOptions,
    ConditionalFormat as ConditionalFormat,
    ConditionalIcon as ConditionalIcon,
    DateOrder as DateOrder,
    DocumentProperties as DocumentProperties,
    HeaderFormat as HeaderFormat,
    HyperlinkOptions as HyperlinkOptions,
    IgnoreError as IgnoreError,
    ImageDataOptions as ImageDataOptions,
    ImageOptions as ImageOptions,
    ObjectMovement as ObjectMovement,
    OutputTarget as OutputTarget,
    PageMargins as PageMargins,
    PageOrder as PageOrder,
    PageOrientation as PageOrientation,
    PageSetupOptions as PageSetupOptions,
    PaperName as PaperName,
    PathArg as PathArg,
    PivotFunction as PivotFunction,
    PivotLayout as PivotLayout,
    PivotTableOptions as PivotTableOptions,
    PivotValueField as PivotValueField,
    ProtectionOptions as ProtectionOptions,
    RichTextFormat as RichTextFormat,
    RowGroup as RowGroup,
    SheetOptions as SheetOptions,
    SheetViewMode as SheetViewMode,
    SheetViewOptions as SheetViewOptions,
    SparklineOptions as SparklineOptions,
    SparklineType as SparklineType,
    TableColumnOptions as TableColumnOptions,
    TableOptions as TableOptions,
    TableTotalFunction as TableTotalFunction,
    TextboxFont as TextboxFont,
    TextboxGradientFill as TextboxGradientFill,
    TextboxOptions as TextboxOptions,
    TextboxPatternFill as TextboxPatternFill,
    UnprotectedRange as UnprotectedRange,
    ValidationOptions as ValidationOptions,
    ValidationType as ValidationType,
)

__all__ = [
    "ArrayFormulaOptions",
    "BinaryWriter",
    "CellValueOptions",
    "ChartAxisOptions",
    "ChartCombineOptions",
    "ChartDataLabelOptions",
    "ChartDataTableOptions",
    "ChartElementFormat",
    "ChartErrorBarsOptions",
    "ChartFill",
    "ChartFont",
    "ChartLine",
    "ChartMarkerOptions",
    "ChartOptions",
    "ChartSeriesOptions",
    "ChartTrendlineOptions",
    "ChartType",
    "ChartUpDownBars",
    "CheckboxOptions",
    "ColumnFormat",
    "ColumnGroup",
    "CommentOptions",
    "ConditionalFormat",
    "ConditionalIcon",
    "ConfigurationError",
    "ConfigurationTypeError",
    "DateOrder",
    "DocumentProperties",
    "FileError",
    "FilePermissionError",
    "FrameOverlapError",
    "HeaderFormat",
    "HyperlinkOptions",
    "IgnoreError",
    "ImageDataOptions",
    "ImageOptions",
    "InputDataError",
    "ObjectMovement",
    "OptionError",
    "OutputTarget",
    "PageMargins",
    "PageOrder",
    "PageOrientation",
    "PageSetupOptions",
    "PaperName",
    "PathArg",
    "PivotFunction",
    "PivotLayout",
    "PivotTableOptions",
    "PivotValueField",
    "ProtectionOptions",
    "RichTextFormat",
    "RowGroup",
    "SheetOptions",
    "SheetViewMode",
    "SheetViewOptions",
    "SparklineOptions",
    "SparklineType",
    "TableColumnOptions",
    "TableOptions",
    "TableTotalFunction",
    "TextboxFont",
    "TextboxGradientFill",
    "TextboxOptions",
    "TextboxPatternFill",
    "UnprotectedRange",
    "ValidationOptions",
    "ValidationType",
    "WorkbookValidationError",
    "XlsxTurboError",
    "__version__",
    "csv_to_xlsx",
    "df_to_xlsx",
    "dfs_to_xlsx",
    "version",
]

# --- Exception hierarchy ---------------------------------------------------
#
# Built at module initialisation in `src/errors.rs`, so these are real runtime
# classes rather than stub-only types. Each carries the builtin exception the
# same failure raised before 0.19, which is what keeps `except ValueError` and
# `except TypeError` working; see `docs/errors.md`.

class XlsxTurboError(Exception):
    """Base class for every exception raised by xlsxturbo."""

class OptionError(XlsxTurboError):
    """An option or argument is wrong, in value or in type.

    Never raised itself -- it exists so that `except OptionError` catches every
    problem with what the caller passed, without also catching filesystem
    failures or an unsupported DataFrame.
    """

class ConfigurationError(OptionError, ValueError):
    """An option or argument has an invalid value."""

class ConfigurationTypeError(OptionError, TypeError):
    """An option or argument has the wrong type."""

class InputDataError(XlsxTurboError, ValueError):
    """The object passed as data is not a supported DataFrame."""

class FileError(XlsxTurboError, OSError, ValueError):
    """A filesystem read or write failed."""

class FilePermissionError(FileError, PermissionError):
    """A filesystem read or write was refused for lack of permission.

    Raised in place of a plain `FileError` for `EACCES` and `EPERM`, for example
    when the output workbook is open in Excel on Windows.
    """

class WorkbookValidationError(ConfigurationError):
    """The configuration is well-formed, but Excel does not permit it."""

class FrameOverlapError(WorkbookValidationError, FileError):
    """Two frames on one sheet share a row.

    Also a `FileError` for compatibility only: a sheet name used twice raised
    `FileError` before several frames could share a sheet.
    """

def csv_to_xlsx(
    input_path: PathArg,
    output_path: OutputTarget,
    sheet_name: str = "Sheet1",
    parallel: bool = False,
    date_order: DateOrder = "auto",
    compression_level: int | None = None,
) -> tuple[int, int]:
    """Convert a CSV file to XLSX format with automatic type detection.

    Args:
        input_path: Path to the input CSV file.
        output_path: Path for the output XLSX file, or a binary file-like
            object (``io.BytesIO``, a file opened ``"wb"``) to write it into.
            The object is left open at its new position.
        sheet_name: Name of the worksheet (default: "Sheet1").
        parallel: Use multi-core parallel processing (default: False).
            Faster for large files (100K+ rows) but uses more memory.
        date_order: Date parsing order for ambiguous dates like "01-02-2024".
            "auto" - ISO first, then European (DMY), then US (MDY).
            "mdy" or "us" - US format: 01-02-2024 = January 2nd.
            "dmy" or "eu" - European format: 01-02-2024 = February 1st.
        compression_level: Zip compression level of the file, from 1 to 9 (default: None,
            which is level 6). Level 1 is the fastest and gives the largest file; see the
            performance page.

    Note:
        String cells preserve surrounding whitespace (e.g. " padded " is
        written back exactly as given); type detection trims a private copy
        of the value to classify it, so a whitespace-padded number like
        " 123 " is still detected and written as a number.
        Dates before 1900-03-01 cannot be represented as a correct Excel
        serial number (Excel's 1900 leap-year bug assumes a phantom
        1900-02-29) and are written as plain text instead; 1900-03-01 is the
        first date written as a real Excel date.

    Returns:
        Tuple of (rows, columns) written to the Excel file.

    Raises:
        XlsxTurboError: If the conversion fails. The subclass says what kind of
            failure it was; every one is also the builtin its failures raised
            before 0.19.0, so ``except ValueError`` still works, and
            ``ConfigurationTypeError`` is a ``TypeError``.
            Full contract: https://tstone-1.github.io/xlsxturbo/errors/
    """

def df_to_xlsx(
    df: object,
    output_path: OutputTarget,
    sheet_name: str = "Sheet1",
    header: bool = True,
    autofit: bool = False,
    table_style: str | None = None,
    freeze_panes: bool | tuple[int, int] | None = None,
    column_widths: Mapping[int, float] | Mapping[str, float] | Mapping[int | str, float] | None = None,
    table_name: str | None = None,
    header_format: HeaderFormat | None = None,
    row_heights: Mapping[int, int | float] | None = None,
    constant_memory: bool = False,
    column_formats: Mapping[str, ColumnFormat] | None = None,
    conditional_formats: Mapping[str, ConditionalFormat | Sequence[ConditionalFormat]] | None = None,
    formula_columns: Mapping[str, str] | None = None,
    merged_ranges: Sequence[tuple[str, str] | tuple[str, str, HeaderFormat]] | None = None,
    hyperlinks: Sequence[tuple[str, str] | tuple[str, str, str] | HyperlinkOptions] | None = None,
    comments: Mapping[str, str | CommentOptions] | None = None,
    validations: Mapping[str, ValidationOptions] | None = None,
    rich_text: Mapping[str, Sequence[tuple[str, RichTextFormat] | str]] | None = None,
    images: Mapping[str, str | ImageOptions | ImageDataOptions] | None = None,
    checkboxes: Mapping[str, bool | CheckboxOptions] | None = None,
    textboxes: Mapping[str, str | TextboxOptions] | None = None,
    charts: Mapping[str, ChartOptions] | None = None,
    defined_names: Mapping[str, str] | None = None,
    cells: Mapping[str, str | int | float | bool | date | datetime | CellValueOptions | None] | None = None,
    sparklines: Mapping[str, SparklineOptions] | None = None,
    pivot_tables: Mapping[str, PivotTableOptions] | None = None,
    startrow: int | None = None,
    autofilter: bool = False,
    tab_color: str | None = None,
    compression_level: int | None = None,
    page_setup: PageSetupOptions | None = None,
    sheet_view: SheetViewOptions | None = None,
    properties: DocumentProperties | None = None,
    protection: ProtectionOptions | bool | None = None,
    table_options: TableOptions | None = None,
    row_groups: Sequence[str | RowGroup] | None = None,
    column_groups: Sequence[str | ColumnGroup] | None = None,
    read_only_recommended: bool = False,
    ignore_errors: Mapping[str, IgnoreError] | None = None,
    array_formulas: Mapping[str, str | ArrayFormulaOptions] | None = None,
    header_formats: Mapping[str, HeaderFormat] | None = None,
) -> tuple[int, int]:
    """Convert a pandas or polars DataFrame to XLSX format.

    Args:
        df: pandas DataFrame or polars DataFrame to export.
        output_path: Path for the output XLSX file, or a binary file-like
            object (``io.BytesIO``, a file opened ``"wb"``) to write it into.
            The object is left open at its new position.
        sheet_name: Name of the worksheet (default: "Sheet1").
        header: Include column names as header row (default: True).
        autofit: Automatically adjust column widths to fit content (default: False).
            Combined with column_widths: explicit widths win for the columns
            they name; every other column is still autofitted (rather than
            left at Excel's default width). Add an '_all' entry in
            column_widths to cap the autofit width instead of overriding it.
        table_style: Apply Excel table formatting (default: None).
            Styles: "Light1"-"Light21", "Medium1"-"Medium28", "Dark1"-"Dark11", "None".
        freeze_panes: ``True`` freezes the header row (default: None, which freezes
            nothing, as ``False`` does). A ``(row, col)`` tuple freezes at that zero-based
            cell instead, as XlsxWriter's ``freeze_panes(row, col)`` does: it is the top-left cell of the scrolling
            area, so ``(4, 1)`` keeps four rows and one column in view. ``True``
            follows ``startrow`` and does nothing with header=False; a tuple is
            taken as given.
        column_widths: Dict mapping column index to width. Use '_all' to cap all columns.
            An integer key must be a non-negative index within Excel's column range
            (0..=16383); a negative key, a key beyond 16383, or a non-integer/non-'_all'
            key raises. A key beyond the DataFrame's column count is applied to that
            column anyway (it is no longer silently ignored). With autofit=True and
            no '_all' key: listed columns get the explicit width, unlisted columns
            are autofitted. With autofit=True and an '_all' key: '_all' caps the
            autofit width for unlisted columns instead of overriding it.
        table_name: Custom name for the Excel table (requires table_style).
            Effective table names must be unique across the workbook after sanitization.
        header_format: Dict of header cell formatting options.
        header_formats: Dict mapping column name patterns to header format options.
            Matched as column_formats is, and against the formula_columns names too;
            the first match wins. Its keys go on top of header_format; None keeps the
            base value. Example: {'in_*': {'bg_color': '#DDEBF7'}}
        row_heights: Dict mapping row index to height in points.
        constant_memory: Use streaming mode for minimal RAM usage (default: False).
            When enabled, emits RuntimeWarning and disables: table_style,
            row_heights, autofit, column_widths with autofit cap, conditional_formats,
            formula_columns, merged_ranges, hyperlinks, comments, validations, rich_text,
            images, checkboxes, textboxes, charts, sparklines, array_formulas, cells and table_options.
            Plain column_widths,
            header_format, header_formats, column_formats, pivot_tables, page_setup, sheet_view,
            protection, properties, read_only_recommended, freeze_panes, autofilter and tab_color remain
            supported.
        column_formats: Dict mapping column name patterns to format options.
            Patterns: 'prefix*', '*suffix', '*contains*', or exact match.
            First matching pattern wins (order preserved).
            Every pattern must match at least one column or ValueError is raised.
        conditional_formats: Dict mapping column names to conditional format configs.
            Supported types: '2_color_scale', '3_color_scale', 'data_bar', 'icon_set', 'cell',
            'top', 'bottom', 'average', 'duplicate', 'unique', 'time_period', 'formula'.
            'across_columns': True makes one rule over all matched columns (scales, bars,
            icons, 'top', 'bottom', 'average', 'duplicate', 'unique').
            Every name or pattern must match at least one column.
            Example: {'score': {'type': '2_color_scale', 'min_color': '#FF0000', 'max_color': '#00FF00'}}
        formula_columns: Dict mapping new column names to Excel formula templates.
            Use {row} placeholder for the current row number (1-based Excel row).
            Example: {'Total': '=A{row}+B{row}', 'Percentage': '=C{row}/D{row}*100'}
        merged_ranges: List of (range, text) or (range, text, format) tuples to merge cells.
            Range uses Excel notation (e.g., 'A1:D1'). Format uses HeaderFormat options.
            Example: [('A1:B1', 'Title'), ('C1:D1', 'Subtitle', {'bold': True})]
        hyperlinks: List of (cell, url) or (cell, url, display_text) tuples, or HyperlinkOptions dicts.
            Cell uses Excel notation (e.g., 'A1'). Display text is optional.
            Example: [('A2', 'https://example.com'), ('B2', 'https://google.com', 'Google')]
        comments: Dict mapping cell refs to comment text or CommentOptions.
            Example: {'A1': 'Simple note'} or {'A1': {'text': 'Note', 'author': 'John'}}
        validations: Dict mapping column name/pattern to data validation config.
            Every name or pattern must match at least one column.
            Types: 'list' (dropdown), 'whole_number', 'decimal', 'text_length', 'date', 'time',
            'custom', 'any'.
            With only 'min' or only 'max' the rule is one-sided; 'decimal', 'date' and
            'time' need at least one of the two. A 'list' value may not contain a comma.
            Example: {'Status': {'type': 'list', 'values': ['Open', 'Closed']}}
            'whole_number' min/max are bounded to the i32 range (-2147483648..=2147483647);
            a value outside that range raises ValueError naming the field and range,
            instead of a misleading generic type error.
        rich_text: Dict mapping cell refs to list of (text, format) tuples or plain strings.
            Example: {'A1': [('Bold', {'bold': True}), ' normal text']}
        images: Dict mapping cell refs to image path, ImageOptions or ImageDataOptions.
            fit_to_cell accepts stretch, keep_aspect_ratio or centered.
            Example: {'B5': 'logo.png'} or {'B5': {'path': 'logo.png', 'scale_width': 0.5}}
        checkboxes: Dict mapping cell refs to interactive checkboxes.
            Simple form: {'A1': True, 'A2': False}
            Dict form: {'A3': {'checked': True, 'format': {'bg_color': '#C6EFCE'}}}
        textboxes: Dict mapping cell refs to floating text shapes.
            Simple form: {'B2': 'Some text'}
            Dict form: {'B2': {'text': 'Note', 'width': 200, 'height': 100,
                        'x_offset': 10, 'y_offset': 5,
                        'font': {'name': 'Arial', 'size': 14, 'bold': True, 'color': '#FF0000'},
                        'fill_color': '#F0F0F0', 'line_color': '#000000',
                        'alt_text': 'Descriptive alt text'}}
        charts: Dict mapping cell refs to native Excel chart configs. 'values_range'/'values'/
            'data_range' and 'categories_range'/'categories' (including a chart-level
            'categories_range'/'categories' used as a fallback for series without their own)
            must include a sheet name (e.g. 'Sheet1!$B$2:$B$10'); a bare range raises ValueError.
            Example: {'D2': {'type': 'bar', 'data_range': 'Sheet1!$B$2:$B$10',
                      'categories_range': 'Sheet1!$A$2:$A$10', 'title': 'Monthly Activity'}}
        sparklines: Dict mapping a location ref to a sparkline (mini in-cell chart) config.
            A single-cell key (e.g. 'D2') places one sparkline; a range key (e.g. 'D2:D10')
            places a grouped sparkline, one per row of the data range. 'range' is required and
            must be sheet-qualified (e.g. 'Sheet1!A2:C10'), like a chart range.
            Example: {'D2:D10': {'range': 'Sheet1!A2:C10', 'type': 'line', 'markers': True}}
        pivot_tables: Dict mapping a location to a native Excel pivot table over this
            frame. The source is the frame's written range, header row included, so every
            field is one of its column names. 'A3' places the pivot table on the frame's
            own sheet; 'Summary!A3' places it on sheet 'Summary', which is created empty
            when the workbook has no sheet of that name. A location inside any frame is
            refused, and so is a cells, hyperlinks, merged_ranges, rich_text or
            checkboxes write into the frame's header row, whose texts are the field
            names. Excel builds the table when the file is opened, so its size
            is not known when it is written: anything to the right of or below the
            location can make Excel show #SPILL!. Needs header=True and at least one
            data row, and the column names must be unique and not empty.
            Example: {'Summary!A3': {'rows': ['Region'], 'columns': ['Month'],
                      'values': [{'field': 'Volume', 'function': 'sum'}]}}
        startrow: Zero-based sheet row of the header, as in pandas' ``to_excel``; the
            data starts on the row below it (default: None, which is row 0). The rows
            above stay free for ``cells``, ``merged_ranges`` and ``rich_text``. Cell
            references in every option stay absolute sheet positions, and so do ``row_heights`` keys. The
            table, freeze panes, formula columns, conditional formats and validations
            move with the frame. The returned row count does not include the offset.
            Example: startrow=2 with cells={'A1': 'Q3 report'}
        autofilter: Put filter buttons on the header row of the written range, without
            making it an Excel table (default: False). The range is the header row and
            the data rows, formula columns included, and it follows ``startrow``. Only
            the buttons are added; no rows are hidden. Raises ConfigurationError
            together with ``table_style`` (a table has its own filter) and with
            header=False.
        tab_color: Colour of the sheet tab: '#RRGGBB' or a named colour such as 'red'
            (default: None). In ``dfs_to_xlsx`` the keyword colours every sheet; set it
            per sheet in the options dict, where None removes the workbook-wide colour.
        compression_level: Zip compression level of the file, from 1 to 9 (default: None,
            which is level 6). Level 1 is the fastest and gives the largest file; see the
            performance page.
        defined_names: Dict mapping name to Excel reference for workbook-level defined names.
            Example: {'MyRange': '=Sheet1!$A$1:$D$100'}
        cells: Dict mapping cell refs to values for arbitrary cell writes.
            Values can be simple (None, str, int, float, bool, date, datetime) or dicts with
            'value' and an optional 'format' dict (the keys column_formats accepts), plus the
            shorthand keys 'num_format', 'font_name', 'quote_prefix', 'align_horizontal',
            'align_vertical' and 'wrap_text', which override the same key in 'format'.
            Cells are written after DataFrame data, so they can overwrite existing values.
            A dict without 'value' keeps the cell's content and puts its format keys on top of
            the format the cell has, e.g. {'B2': {'format': {'bg_color': '#FFFF00'}}}.
            Example: {'B9': 'Label', 'D6': {'value': '000123456789', 'num_format': '@'}}
        page_setup: Dict of print settings for the sheet; every key is optional and
            one left out keeps Excel's default. Keys: orientation ('portrait',
            'landscape'), paper_size (index 0-47 or 50-118, or 'letter', 'tabloid', 'legal',
            'a3', 'a4', 'a5', lowercase), margins (dict of left, right, top, bottom,
            header, footer, each 0 to 50 inches), print_area ('B2', 'A1:D20' or 'A:D'),
            repeat_rows and repeat_columns (a zero-based index or a (first, last)
            pair, also 'A:B' for columns), fit_to_pages ((width,
            height), 0 meaning as many as needed), scale (10-400), print_gridlines,
            print_headings, black_and_white, draft, center_horizontally,
            center_vertically, page_order ('down_then_over', 'over_then_down'),
            row_breaks and column_breaks (zero-based indexes of the rows or columns
            that start a new page), header and footer (Excel's &L/&C/&R codes, at
            most 255 characters), first_page_number (1-65535), header_images and footer_images
            (left, center or right mapped to a file path or bytes; use &G in the matching
            section when also specifying text), header_footer_scale_with_doc,
            header_footer_align_with_margins. scale and fit_to_pages cannot be
            combined, nor fit_to_pages with page breaks.
            Example: {'orientation': 'landscape', 'fit_to_pages': (1, 0), 'repeat_rows': 0}
        sheet_view: Dict of how the sheet looks when the workbook is opened; every key is
            optional. Keys: zoom (10-400 percent), show_gridlines (default True),
            right_to_left, view ('normal', 'page_layout', 'page_break_preview'),
            show_zeros (default True), selection ('B2' or 'B2:D5'; the first cell is
            the active cell), top_left_cell ('C10', the first cell shown),
            freeze_panes_top_left_cell (the first cell shown in the scrolling area;
            needs freeze_panes), hidden (True, False or 'very_hidden'), active,
            selected, first_tab, summary_rows_below and summary_columns_right
            (default True: where the button of an outline group sits),
            hidden_rows (['2:5']), hidden_columns (['B', 'D:F']),
            default_row_height (0.75-409.5 points), hide_unused_rows (bool). Cells are
            plain references: no '$', sheet name,
            whole column or row, leading zero or space. One sheet is active, the
            first unless another sets active=True, and it cannot be hidden,
            selected=False or active=False; a hidden sheet cannot be selected or the
            first tab; first_tab=False on the first sheet needs first_tab=True on
            another. With frozen panes, top_left_cell is refused (use
            freeze_panes_top_left_cell), and freeze_panes_top_left_cell
            must be neither above nor left of the freeze cell;
            freeze_panes_top_left_cell scrolls a frozen axis only (column A when no
            column is frozen, row 1 when no row is). 'page_layout' cannot be
            combined with freeze_panes. df_to_xlsx writes one sheet,
            so 'hidden' is refused there.
            Example: {'zoom': 150, 'show_gridlines': False, 'selection': 'B2'}
        read_only_recommended: Ask Excel to suggest opening the workbook read-only
            (default: False). This does not prevent editing.
        properties: Dict of document properties of the workbook, shown in Excel under
            File > Info; every key is optional. Keys: title, subject, author,
            manager, company, category, keywords, comments, status, hyperlink_base
            (str, at most 32768 UTF-16 units, no control characters but tab and line
            feed), created (a timezone-aware datetime, stored in UTC to the second;
            fixes the creation time, so two exports of the same data are
            byte-identical), custom (dict of name to str, int, float, bool or
            timezone-aware datetime, numpy scalars included; int within
            -2147483648 to 2147483647; finite floats are written with up to
            15 significant digits). A workbook-level option, not set per sheet.
            Example: {'title': 'Q3 report', 'author': 'Finance', 'custom': {'Revision': 3}}
        protection: Worksheet protection (default: None). True protects the sheet with
            Excel's defaults; False or {} protects nothing; a dict protects it when it
            sets any key. Keys: password (printable ASCII, 1-255 characters), one
            bool per permission users keep on the protected sheet: objects,
            scenarios, format_cells, format_columns, format_rows, insert_columns,
            insert_rows, insert_hyperlinks, delete_columns, delete_rows,
            select_locked_cells (default True), select_unlocked_cells (default True;
            False needs select_locked_cells=False), sort, autofilter, pivot_tables
            (all others default False), and unprotected_ranges (a list of 'B2:D10'
            strings or {'range', 'name', 'password'} dicts; names are unique, by
            default Range1, Range2, ... by position). Only cells whose format sets
            locked=False stay editable outside those ranges. The password is Excel's
            legacy 16-bit hash, not security: anyone with the file can remove it.
            No error message quotes a password.
            Example: {'password': 'x', 'autofilter': True, 'unprotected_ranges': ['B2:B9']}
        table_options: Settings of the Excel table table_style writes (default: None).
            Needs table_style and the header row. A frame with no data rows
            still validates the options and writes no table. Keys: total_row (a total row below the data), columns (dict
            of column name or pattern, matched as column_formats matches, to
            {'total_function': ...} or {'total_label': ...}; needs total_row),
            banded_rows (default True), banded_columns, first_column, last_column,
            autofilter (filter buttons, default True), alt_text and alt_text_title
            (at most 255 characters, an emoji counting as two; an empty string is
            refused, as for total_label). total_function is 'average', 'count',
            'count_nums', 'max', 'min', 'std_dev', 'sum', 'var' or a formula
            starting with '='. A total is written as a formula whose cached result
            is 0 until Excel recalculates it on opening; readers of cached values
            (pandas, openpyxl with data_only=True) see 0. A sum, average, max or
            min takes the format of the column's values (a date format, or the
            column_formats format); a count, std_dev, var, own formula or label
            stays unformatted. Frame-bound: each frame on a sheet has its own
            table. constant_memory skips it with the table.
            Example: {'total_row': True, 'columns': {'name': {'total_label': 'Total'}, 'q*': {'total_function': 'sum'}}}
        row_groups: Outline groups of rows (default: None): a list of Excel row ranges
            such as '5:20' or '5', which open expanded, or {'rows': '5:20',
            'collapsed': True} dicts. Rows are Excel's row numbers on the sheet,
            counted from 1 whatever startrow is. A group inside another is nested,
            at most seven deep; groups may not partly overlap, repeat, or touch a
            group of the same depth, which Excel would show as one group. A
            collapsed group hides its rows. The button of a group is on the row
            below it, or above it with sheet_view summary_rows_below=False.
            Describes the whole sheet; works with constant_memory.
            Example: ['3:6', {'rows': '8:12', 'collapsed': True}]
        array_formulas: Map output cells or ranges to formulas beginning with '=' or
            ArrayFormulaOptions. Set dynamic=True for spill formulas. Skipped in
            constant_memory mode. Example: {'D2:D4': '=A2:A4*B2:B4'}.
        ignore_errors: Map non-overlapping cell references or ranges to IgnoreError
            values, e.g. {"A2:A20": "number_stored_as_text"}. Applies once per sheet,
            including in constant_memory mode.
        column_groups: Outline groups of columns (default: None), as row_groups:
            ranges such as 'C:E' or 'C', or {'columns': 'C:E', 'collapsed': True}
            dicts. The button is on the column right of a group, or left of it with
            sheet_view summary_columns_right=False. A collapsed group may not end
            on Excel's last column.

    Note:
        date/datetime values before 1900-03-01 cannot be represented as a
        correct Excel serial number (Excel's 1900 leap-year bug assumes a
        phantom 1900-02-29) and are written as plain text instead;
        1900-03-01 is the first date written as a real Excel date.
        Subclasses of datetime.datetime/datetime.date (e.g. pandas Timestamp,
        or a user-defined subclass) in an object-dtype column are written as
        real Excel datetimes/dates, not as their str() representation.

    Returns:
        Tuple of (rows, columns): the header row and the data rows, without
        ``startrow`` and without a table's total row, and the frame's columns
        with any formula columns.
    """

def dfs_to_xlsx(
    sheets: Sequence[tuple[object, str] | tuple[object, str, SheetOptions]],
    output_path: OutputTarget,
    header: bool = True,
    autofit: bool = False,
    table_style: str | None = None,
    freeze_panes: bool | tuple[int, int] | None = None,
    column_widths: Mapping[int, float] | Mapping[str, float] | Mapping[int | str, float] | None = None,
    table_name: str | None = None,
    header_format: HeaderFormat | None = None,
    row_heights: Mapping[int, int | float] | None = None,
    constant_memory: bool = False,
    column_formats: Mapping[str, ColumnFormat] | None = None,
    conditional_formats: Mapping[str, ConditionalFormat | Sequence[ConditionalFormat]] | None = None,
    formula_columns: Mapping[str, str] | None = None,
    merged_ranges: Sequence[tuple[str, str] | tuple[str, str, HeaderFormat]] | None = None,
    hyperlinks: Sequence[tuple[str, str] | tuple[str, str, str] | HyperlinkOptions] | None = None,
    comments: Mapping[str, str | CommentOptions] | None = None,
    validations: Mapping[str, ValidationOptions] | None = None,
    rich_text: Mapping[str, Sequence[tuple[str, RichTextFormat] | str]] | None = None,
    images: Mapping[str, str | ImageOptions | ImageDataOptions] | None = None,
    checkboxes: Mapping[str, bool | CheckboxOptions] | None = None,
    textboxes: Mapping[str, str | TextboxOptions] | None = None,
    charts: Mapping[str, ChartOptions] | None = None,
    defined_names: Mapping[str, str] | None = None,
    cells: Mapping[str, str | int | float | bool | date | datetime | CellValueOptions | None] | None = None,
    sparklines: Mapping[str, SparklineOptions] | None = None,
    pivot_tables: Mapping[str, PivotTableOptions] | None = None,
    startrow: int | None = None,
    autofilter: bool = False,
    tab_color: str | None = None,
    compression_level: int | None = None,
    page_setup: PageSetupOptions | None = None,
    sheet_view: SheetViewOptions | None = None,
    properties: DocumentProperties | None = None,
    protection: ProtectionOptions | bool | None = None,
    table_options: TableOptions | None = None,
    row_groups: Sequence[str | RowGroup] | None = None,
    column_groups: Sequence[str | ColumnGroup] | None = None,
    read_only_recommended: bool = False,
    ignore_errors: Mapping[str, IgnoreError] | None = None,
    array_formulas: Mapping[str, str | ArrayFormulaOptions] | None = None,
    header_formats: Mapping[str, HeaderFormat] | None = None,
) -> list[tuple[int, int]]:
    """Write multiple DataFrames to separate sheets in a single workbook.

    Args:
        sheets: List of (DataFrame, sheet_name) or (DataFrame, sheet_name, options) tuples.
            Several tuples may name the same sheet: each writes its frame at its own
            ``startrow``. The frames may not overlap, and the first tuple for a sheet
            sets ``autofit``, ``freeze_panes``, ``tab_color``, ``column_widths``,
            ``row_heights``, ``page_setup``, ``sheet_view``, ``protection``,
            ``row_groups``, ``column_groups`` and ``ignore_errors``; each tuple has its own
            ``table_options``.
        output_path: Path for the output XLSX file, or a binary file-like
            object (``io.BytesIO``, a file opened ``"wb"``) to write it into.
            The object is left open at its new position.
        header: Include column names as header row (default: True).
        autofit: Automatically adjust column widths (default: False).
            Combined with column_widths: explicit widths win for the columns
            they name; every other column is still autofitted (rather than
            left at Excel's default width). Add an '_all' entry in
            column_widths to cap the autofit width instead of overriding it.
        table_style: Apply Excel table formatting (default: None).
        freeze_panes: ``True`` freezes the header row (default: None, which freezes
            nothing, as ``False`` does). A ``(row, col)`` tuple freezes at that zero-based
            cell instead, as XlsxWriter's ``freeze_panes(row, col)`` does: it is the top-left cell of the scrolling
            area, so ``(4, 1)`` keeps four rows and one column in view. ``True``
            follows ``startrow`` and does nothing with header=False; a tuple is
            taken as given.
        column_widths: Dict mapping column index to width. Use '_all' to cap all columns.
            An integer key must be a non-negative index within Excel's column range
            (0..=16383); a negative key, a key beyond 16383, or a non-integer/non-'_all'
            key raises. A key beyond the DataFrame's column count is applied to that
            column anyway (it is no longer silently ignored). With autofit=True and
            no '_all' key: listed columns get the explicit width, unlisted columns
            are autofitted. With autofit=True and an '_all' key: '_all' caps the
            autofit width for unlisted columns instead of overriding it.
        table_name: Custom name for Excel tables (requires table_style). Effective
            table names must be unique across the workbook after sanitization.
        header_format: Dict of header cell formatting options.
        header_formats: Dict mapping column name patterns to header format options.
            Matched as column_formats is, and against the formula_columns names too;
            the first match wins. Its keys go on top of header_format; None keeps the
            base value. Example: {'in_*': {'bg_color': '#DDEBF7'}}
        row_heights: Dict mapping row index to height in points.
        constant_memory: Use streaming mode (default: False).
            When enabled, emits RuntimeWarning and disables: table_style,
            row_heights, autofit, column_widths with autofit cap, conditional_formats,
            formula_columns, merged_ranges, hyperlinks, comments, validations, rich_text,
            images, checkboxes, textboxes, charts, sparklines, array_formulas, cells and table_options.
            Plain column_widths,
            header_format, header_formats, column_formats, pivot_tables, page_setup, sheet_view,
            protection, properties, read_only_recommended, freeze_panes, autofilter and tab_color remain
            supported.
        column_formats: Dict mapping column name patterns to format options.
            Patterns: 'prefix*', '*suffix', '*contains*', or exact match.
            Every pattern must match at least one column or ValueError is raised.
        conditional_formats: Dict mapping column names to conditional format configs.
            Supported types: '2_color_scale', '3_color_scale', 'data_bar', 'icon_set', 'cell',
            'top', 'bottom', 'average', 'duplicate', 'unique', 'time_period', 'formula'.
            'across_columns': True makes one rule over all matched columns (scales, bars,
            icons, 'top', 'bottom', 'average', 'duplicate', 'unique').
            Every name or pattern must match at least one column.
        formula_columns: Dict mapping new column names to Excel formula templates.
            Use {row} placeholder for the current row number (1-based Excel row).
        merged_ranges: List of (range, text) or (range, text, format) tuples to merge cells.
            Range uses Excel notation (e.g., 'A1:D1'). Format uses HeaderFormat options.
        hyperlinks: List of (cell, url) or (cell, url, display_text) tuples, or HyperlinkOptions dicts.
            Cell uses Excel notation (e.g., 'A1'). Display text is optional.
        comments: Dict mapping cell refs to comment text or CommentOptions.
        validations: Dict mapping column name/pattern to data validation config.
            Every name or pattern must match at least one column.
            'whole_number' min/max are bounded to the i32 range (-2147483648..=2147483647);
            a value outside that range raises ValueError naming the field and range,
            instead of a misleading generic type error.
        rich_text: Dict mapping cell refs to list of (text, format) tuples or plain strings.
        images: Dict mapping cell refs to image path, ImageOptions or ImageDataOptions.
            fit_to_cell accepts stretch, keep_aspect_ratio or centered.
        checkboxes: Dict mapping cell refs to interactive checkboxes.
            Simple form: {'A1': True}
            Dict form: {'A1': {'checked': True, 'format': {'bg_color': '#C6EFCE'}}}
        textboxes: Dict mapping cell refs to floating text shapes.
            Simple form: {'B2': 'text'}
            Dict form: {'B2': {'text': 'Note', 'width': 200, 'font': {'bold': True}}}
        charts: Dict mapping cell refs to native Excel chart configs. 'values_range'/'values'/
            'data_range' and 'categories_range'/'categories' (including a chart-level
            fallback used by series without their own) must include a sheet name
            (e.g. 'Sheet1!$B$2:$B$10'); a bare range raises ValueError.
        sparklines: Dict mapping a location ref to a sparkline (mini in-cell chart) config.
            Range key (e.g. 'D2:D10') makes a grouped sparkline; single cell makes one.
            'range' must be sheet-qualified, e.g. 'Sheet1!A2:C10'.
            Example: {'D2:D10': {'range': 'Sheet1!A2:C10', 'type': 'line', 'markers': True}}
        pivot_tables: Dict mapping a location to a native Excel pivot table over this
            frame. The source is the frame's written range, header row included, so every
            field is one of its column names. 'A3' places the pivot table on the frame's
            own sheet; 'Summary!A3' places it on sheet 'Summary', which is created empty
            when the workbook has no sheet of that name. A location inside any frame is
            refused, and so is a cells, hyperlinks, merged_ranges, rich_text or
            checkboxes write into the frame's header row, whose texts are the field
            names. Excel builds the table when the file is opened, so its size
            is not known when it is written: anything to the right of or below the
            location can make Excel show #SPILL!. Needs header=True and at least one
            data row, and the column names must be unique and not empty.
            Example: {'Summary!A3': {'rows': ['Region'], 'columns': ['Month'],
                      'values': [{'field': 'Volume', 'function': 'sum'}]}}
        startrow: Zero-based sheet row of the header, as in pandas' ``to_excel``; the
            data starts on the row below it (default: None, which is row 0). The rows
            above stay free for ``cells``, ``merged_ranges`` and ``rich_text``. Cell
            references in every option stay absolute sheet positions, and so do ``row_heights`` keys. The
            table, freeze panes, formula columns, conditional formats and validations
            move with the frame. The returned row count does not include the offset.
            Example: startrow=2 with cells={'A1': 'Q3 report'}
        autofilter: Put filter buttons on the header row of the written range, without
            making it an Excel table (default: False). The range is the header row and
            the data rows, formula columns included, and it follows ``startrow``. Only
            the buttons are added; no rows are hidden. Raises ConfigurationError
            together with ``table_style`` (a table has its own filter) and with
            header=False.
        tab_color: Colour of the sheet tab: '#RRGGBB' or a named colour such as 'red'
            (default: None). In ``dfs_to_xlsx`` the keyword colours every sheet; set it
            per sheet in the options dict, where None removes the workbook-wide colour.
        compression_level: Zip compression level of the file, from 1 to 9 (default: None,
            which is level 6). Level 1 is the fastest and gives the largest file; see the
            performance page.
        defined_names: Dict mapping name to Excel reference for workbook-level defined names.
            Example: {'MyRange': '=Sheet1!$A$1:$D$100'}
        cells: Dict mapping cell refs to values for arbitrary cell writes.
            Values can be simple (None, str, int, float, bool, date, datetime) or dicts with
            'value' and an optional 'format' dict (the keys column_formats accepts), plus the
            shorthand keys 'num_format', 'font_name', 'quote_prefix', 'align_horizontal',
            'align_vertical' and 'wrap_text', which override the same key in 'format'.
            A dict without 'value' keeps the cell's content and puts its format keys on top of
            the format the cell has, e.g. {'B2': {'format': {'bg_color': '#FFFF00'}}}.
            Example: {'B9': 'Label', 'D6': {'value': '000123456789', 'num_format': '@'}}
        page_setup: Dict of print settings for the sheet; every key is optional and
            one left out keeps Excel's default. Keys: orientation ('portrait',
            'landscape'), paper_size (index 0-47 or 50-118, or 'letter', 'tabloid', 'legal',
            'a3', 'a4', 'a5', lowercase), margins (dict of left, right, top, bottom,
            header, footer, each 0 to 50 inches), print_area ('B2', 'A1:D20' or 'A:D'),
            repeat_rows and repeat_columns (a zero-based index or a (first, last)
            pair, also 'A:B' for columns), fit_to_pages ((width,
            height), 0 meaning as many as needed), scale (10-400), print_gridlines,
            print_headings, black_and_white, draft, center_horizontally,
            center_vertically, page_order ('down_then_over', 'over_then_down'),
            row_breaks and column_breaks (zero-based indexes of the rows or columns
            that start a new page), header and footer (Excel's &L/&C/&R codes, at
            most 255 characters), first_page_number (1-65535), header_images and footer_images
            (left, center or right mapped to a file path or bytes; use &G in the matching
            section when also specifying text), header_footer_scale_with_doc,
            header_footer_align_with_margins. scale and fit_to_pages cannot be
            combined, nor fit_to_pages with page breaks.
            Example: {'orientation': 'landscape', 'fit_to_pages': (1, 0), 'repeat_rows': 0}
        sheet_view: Dict of how the sheet looks when the workbook is opened; every key is
            optional. Keys: zoom (10-400 percent), show_gridlines (default True),
            right_to_left, view ('normal', 'page_layout', 'page_break_preview'),
            show_zeros (default True), selection ('B2' or 'B2:D5'; the first cell is
            the active cell), top_left_cell ('C10', the first cell shown),
            freeze_panes_top_left_cell (the first cell shown in the scrolling area;
            needs freeze_panes), hidden (True, False or 'very_hidden'), active,
            selected, first_tab, summary_rows_below and summary_columns_right
            (default True: where the button of an outline group sits),
            hidden_rows (['2:5']), hidden_columns (['B', 'D:F']),
            default_row_height (0.75-409.5 points), hide_unused_rows (bool). Cells are
            plain references: no '$', sheet name,
            whole column or row, leading zero or space. One sheet is active, the
            first unless another sets active=True, and it cannot be hidden,
            selected=False or active=False; a hidden sheet cannot be selected or the
            first tab; first_tab=False on the first sheet needs first_tab=True on
            another. With frozen panes, top_left_cell is refused (use
            freeze_panes_top_left_cell), and freeze_panes_top_left_cell
            must be neither above nor left of the freeze cell;
            freeze_panes_top_left_cell scrolls a frozen axis only (column A when no
            column is frozen, row 1 when no row is). 'page_layout' cannot be
            combined with freeze_panes.
            Example: {'zoom': 150, 'show_gridlines': False, 'selection': 'B2'}
        read_only_recommended: Ask Excel to suggest opening the workbook read-only
            (default: False). This does not prevent editing.
        properties: Dict of document properties of the workbook, shown in Excel under
            File > Info; every key is optional. Keys: title, subject, author,
            manager, company, category, keywords, comments, status, hyperlink_base
            (str, at most 32768 UTF-16 units, no control characters but tab and line
            feed), created (a timezone-aware datetime, stored in UTC to the second;
            fixes the creation time, so two exports of the same data are
            byte-identical), custom (dict of name to str, int, float, bool or
            timezone-aware datetime, numpy scalars included; int within
            -2147483648 to 2147483647; finite floats are written with up to
            15 significant digits). A workbook-level option, not set per sheet.
            Example: {'title': 'Q3 report', 'author': 'Finance', 'custom': {'Revision': 3}}
        protection: Worksheet protection (default: None). True protects the sheet with
            Excel's defaults; False or {} protects nothing; a dict protects it when it
            sets any key. Keys: password (printable ASCII, 1-255 characters), one
            bool per permission users keep on the protected sheet: objects,
            scenarios, format_cells, format_columns, format_rows, insert_columns,
            insert_rows, insert_hyperlinks, delete_columns, delete_rows,
            select_locked_cells (default True), select_unlocked_cells (default True;
            False needs select_locked_cells=False), sort, autofilter, pivot_tables
            (all others default False), and unprotected_ranges (a list of 'B2:D10'
            strings or {'range', 'name', 'password'} dicts; names are unique, by
            default Range1, Range2, ... by position). Only cells whose format sets
            locked=False stay editable outside those ranges. The password is Excel's
            legacy 16-bit hash, not security: anyone with the file can remove it.
            No error message quotes a password.
            Example: {'password': 'x', 'autofilter': True, 'unprotected_ranges': ['B2:B9']}
        table_options: Settings of the Excel table table_style writes (default: None).
            Needs table_style and the header row. A frame with no data rows
            still validates the options and writes no table. Keys: total_row (a total row below the data), columns (dict
            of column name or pattern, matched as column_formats matches, to
            {'total_function': ...} or {'total_label': ...}; needs total_row),
            banded_rows (default True), banded_columns, first_column, last_column,
            autofilter (filter buttons, default True), alt_text and alt_text_title
            (at most 255 characters, an emoji counting as two; an empty string is
            refused, as for total_label). total_function is 'average', 'count',
            'count_nums', 'max', 'min', 'std_dev', 'sum', 'var' or a formula
            starting with '='. A total is written as a formula whose cached result
            is 0 until Excel recalculates it on opening; readers of cached values
            (pandas, openpyxl with data_only=True) see 0. A sum, average, max or
            min takes the format of the column's values (a date format, or the
            column_formats format); a count, std_dev, var, own formula or label
            stays unformatted. Frame-bound: each frame on a sheet has its own
            table. constant_memory skips it with the table.
            Example: {'total_row': True, 'columns': {'name': {'total_label': 'Total'}, 'q*': {'total_function': 'sum'}}}
        row_groups: Outline groups of rows (default: None): a list of Excel row ranges
            such as '5:20' or '5', which open expanded, or {'rows': '5:20',
            'collapsed': True} dicts. Rows are Excel's row numbers on the sheet,
            counted from 1 whatever startrow is. A group inside another is nested,
            at most seven deep; groups may not partly overlap, repeat, or touch a
            group of the same depth, which Excel would show as one group. A
            collapsed group hides its rows. The button of a group is on the row
            below it, or above it with sheet_view summary_rows_below=False.
            Describes the whole sheet; works with constant_memory.
            Example: ['3:6', {'rows': '8:12', 'collapsed': True}]
        array_formulas: Map output cells or ranges to formulas beginning with '=' or
            ArrayFormulaOptions. Set dynamic=True for spill formulas. Skipped in
            constant_memory mode. Example: {'D2:D4': '=A2:A4*B2:B4'}.
        ignore_errors: Map non-overlapping cell references or ranges to IgnoreError
            values, e.g. {"A2:A20": "number_stored_as_text"}. Applies once per sheet,
            including in constant_memory mode.
        column_groups: Outline groups of columns (default: None), as row_groups:
            ranges such as 'C:E' or 'C', or {'columns': 'C:E', 'collapsed': True}
            dicts. The button is on the column right of a group, or left of it with
            sheet_view summary_columns_right=False. A collapsed group may not end
            on Excel's last column.

    Note:
        date/datetime values before 1900-03-01 cannot be represented as a
        correct Excel serial number (Excel's 1900 leap-year bug assumes a
        phantom 1900-02-29) and are written as plain text instead;
        1900-03-01 is the first date written as a real Excel date.
        Subclasses of datetime.datetime/datetime.date in an object-dtype
        column are written as real Excel datetimes/dates, not as their
        str() representation.

    Returns:
        List of (rows, columns) tuples, one per entry of ``sheets``: two entries
        that name one sheet give two tuples. Each is counted as ``df_to_xlsx``
        counts it: the header row and the data rows, without ``startrow`` and
        without a table's total row, and the frame's columns with any formula
        columns.
    """

def version() -> str:
    """Return the version of the xlsxturbo library."""

__version__: str
