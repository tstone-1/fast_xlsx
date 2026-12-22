"""Option shapes for annotating xlsxturbo calls.

Every option that takes a dict has a ``TypedDict`` here, and every option that
takes one of a fixed set of strings has a ``Literal`` alias. Import them
directly -- these are real runtime objects, so no ``TYPE_CHECKING`` guard is
needed::

    from xlsxturbo.types import HeaderFormat

    header: HeaderFormat = {"bold": True, "bg_color": "#DDDDDD"}
    xlsxturbo.df_to_xlsx(df, "out.xlsx", header_format=header)

This module is the authoritative home for these shapes;
``xlsxturbo/xlsxturbo.pyi`` imports them rather than declaring its own copies.
It has no dependencies beyond the standard library, and nothing here imports the
compiled extension, so it is safe to import from anywhere.

.. note::
   Field annotations are strings, because this module uses
   ``from __future__ import annotations``. They resolve on every supported
   version, so ``typing.get_type_hints()`` works on these classes -- which is
   what anything building a schema from them needs (pydantic, FastAPI, attrs).

   Until 1.1.0 the floor was Python 3.9, where ``bool | str`` is a syntax the
   runtime cannot evaluate; the deferred annotations hid that at import time and
   ``get_type_hints()`` raised. Module-level aliases such as ``PathArg`` had to
   be spelled ``Union[...]`` for the same reason. Raising the floor to 3.10
   removed the constraint entirely.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from datetime import (
    date,
    datetime,
    time as _time,  # private, so it stays out of the public namespace
)
from os import PathLike
from typing import Literal, Protocol, TypedDict

# The public surface, authoritative rather than descriptive: `from
# xlsxturbo.types import *` gives exactly these names. Without it the four
# imports above were re-exported too, and `tests/test_types_module.py` had to
# hide them behind a hardcoded exclusion list -- which meant the test validated
# a cleaner namespace than users actually received, and every future typing
# helper would have needed another exclusion. That test now compares against
# this list.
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
    "DateOrder",
    "DocumentProperties",
    "HeaderFormat",
    "HyperlinkOptions",
    "IgnoreError",
    "ImageDataOptions",
    "ImageOptions",
    "ObjectMovement",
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
]

PathArg = str | PathLike[str]


class BinaryWriter(Protocol):
    """Anything the finished workbook can be written into.

    ``io.BytesIO``, a file opened ``"wb"``, and web framework response bodies
    all qualify. ``write`` may return a byte count or ``None``.
    """

    def write(self, data: bytes, /) -> object:
        """Accept a chunk of the ``.xlsx`` archive."""
        ...


OutputTarget = PathArg | BinaryWriter

DateOrder = Literal["auto", "mdy", "us", "dmy", "eu", "european"]
ValidationType = Literal[
    "list",
    "whole_number",
    "whole",
    "integer",
    "decimal",
    "number",
    "text_length",
    "textlength",
    "length",
    "date",
    "time",
    "custom",
    "any",
]


_UnderlineStyle = Literal["single", "double", "single_accounting", "double_accounting"]
_FontScript = Literal["superscript", "subscript"]
_FillPattern = Literal[
    "solid",
    "medium_gray",
    "dark_gray",
    "light_gray",
    "dark_horizontal",
    "dark_vertical",
    "dark_down",
    "dark_up",
    "dark_grid",
    "dark_trellis",
    "light_horizontal",
    "light_vertical",
    "light_down",
    "light_up",
    "light_grid",
    "light_trellis",
    "gray125",
    "gray0625",
]


class _CellFormat(TypedDict, total=False):
    """Formatting keys shared by base-cell and conditional formats."""

    bold: bool
    italic: bool
    font_color: str  # '#RRGGBB' or named color (white, black, red, blue, etc.)
    bg_color: str  # '#RRGGBB' or named color
    underline: bool | _UnderlineStyle  # True = single; conditional formats refuse the accounting styles
    border: bool | str  # True = thin all sides, str = named style all sides
    border_left: bool | str  # True = thin, or a named style (thin, medium, thick, dashed, ...)
    border_right: bool | str  # True = thin, or named style for right side only
    border_top: bool | str  # True = thin, or named style for top side only
    border_bottom: bool | str  # True = thin, or named style for bottom side only
    border_color: str  # Color for all borders. Requires a border to be set for a visible effect
    strikethrough: bool  # Strike the text through
    border_left_color: str  # Left border colour, overrides border_color; needs a left border
    border_right_color: str  # Right border colour, overrides border_color; needs a right border
    border_top_color: str  # Top border colour, overrides border_color; needs a top border
    border_bottom_color: str  # Bottom border colour, overrides border_color; needs a bottom border
    pattern: _FillPattern  # Fill pattern; bg_color is its background, fg_color its lines or dots
    fg_color: str  # Colour of the fill pattern; needs 'pattern'


_DiagonalBorderType = Literal["up", "down", "up_down"]
_ReadingOrder = Literal["context", "left_to_right", "right_to_left"]


class HeaderFormat(_CellFormat, total=False):
    """Header cell formatting options. All fields are optional."""

    font_name: str  # Font family, e.g. 'Arial'
    font_size: float
    align_horizontal: str  # 'left', 'center', 'right', 'fill', 'justify', 'center_across', 'distributed'
    align_vertical: str  # 'top', 'center', 'bottom', 'justify', 'distributed'
    wrap_text: bool  # Enable text wrapping within cell
    quote_prefix: bool  # Excel quote marker; does not change the cell value or type
    font_script: _FontScript  # Superscript or subscript text
    border_diagonal: bool | str  # True = thin, or a border style name; needs border_diagonal_type
    border_diagonal_type: _DiagonalBorderType  # Direction of the diagonal; needs border_diagonal
    border_diagonal_color: str  # Colour of the diagonal border
    rotation: int  # Text angle, -90 to 90, or 270 for vertical text
    indent: int  # Indent level 0-250; needs align_horizontal left, right, distributed or none
    shrink: bool  # Shrink text to fit the cell; not with wrap_text or a filling alignment
    reading_order: _ReadingOrder  # Text direction; 'context' is Excel's default
    locked: bool  # False unlocks the cell; takes effect once the sheet is protected
    hidden: bool  # Hide the formula; takes effect once the sheet is protected


class ColumnFormat(HeaderFormat, total=False):
    """Column cell formatting options. All fields are optional."""

    num_format: str  # Excel number format string, e.g. '0.00', '#,##0', '0.00%'


class _ConditionalCellFormat(_CellFormat, total=False):
    """Conditional styles exclude font names/sizes, alignment and quote markers."""

    num_format: str


class _ConditionalRequired(TypedDict):
    """Required field of :class:`ConditionalFormat`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    # Required: '2_color_scale', '3_color_scale', 'data_bar', 'icon_set', 'cell',
    # 'top', 'bottom', 'average', 'duplicate', 'unique', 'time_period', 'formula'
    type: str


class ConditionalIcon(TypedDict, total=False):
    """One icon of an icon set's ``icons`` list, lowest band first.

    The first icon takes no threshold; every later one needs ``value``.
    """

    criteria: str  # '>=' (default) or '>': how the value is compared with the threshold
    type: str  # Threshold type: 'percent' (default), 'number', 'percentile', 'formula'
    value: int | float | str  # Threshold; a formula string starting with '=' for type 'formula'
    icon_type: str  # Take the icon from this icon set instead, e.g. '3_flags'
    icon_index: int  # Position of the icon in icon_type's set, from 0
    no_icon: bool  # Show no icon in this band


class ConditionalFormat(_ConditionalRequired, total=False):
    """Conditional formatting options for a column. 'type' is required.

    Supported types:
    - '2_color_scale': Gradient from min_color to max_color
    - '3_color_scale': Gradient with min_color, mid_color, max_color
    - 'data_bar': In-cell bar chart
    - 'icon_set': Traffic lights, arrows, or other icons
    - 'cell': Rule-based formatting (highlight cells matching a condition)
    - 'top' / 'bottom': The highest or lowest N values, or N percent
    - 'average': Above or below the average, or N standard deviations from it
    - 'duplicate' / 'unique': Values that occur more than once, or once
    - 'time_period': Dates such as yesterday, last_7_days or this_month
    - 'formula': Cells for which a formula is true

    For 'cell' type, use 'criteria' to specify the condition and 'format' for styling.
    Multiple rules on one column: pass a list of ConditionalFormat dicts instead of a single dict.
    """

    # For color scales:
    min_color: str  # '#RRGGBB' or named color for minimum value
    mid_color: str  # '#RRGGBB' or named color for midpoint (3_color_scale only)
    max_color: str  # '#RRGGBB' or named color for maximum value
    # Rule type of a scale end: 'number' (default when the value is given),
    # 'percent', 'percentile', 'formula'; 'lowest'/'highest' for min/max, and
    # 'automatic' for a data bar's min/max.
    min_type: str
    mid_type: str  # 3_color_scale only; no 'lowest', 'highest' or 'automatic'
    max_type: str
    mid_value: int | float | str  # 3_color_scale midpoint, with mid_type
    # For data bars:
    bar_color: str  # '#RRGGBB' or named color for the bar fill
    border_color: str  # '#RRGGBB' or named color for bar border
    solid: bool  # True for solid fill, False for gradient (default)
    direction: str  # 'left_to_right', 'right_to_left', or 'context' (default)
    negative_bar_color: str  # '#RRGGBB' or named color for bars of negative values
    negative_border_color: str  # '#RRGGBB' or named color for their border
    show_border: bool  # False draws the bars without a border
    axis_position: str  # 'automatic' (default), 'midpoint' or 'none'
    axis_color: str  # '#RRGGBB' or named color for the axis between negative and positive bars
    bar_only: bool  # Show only the bars, hide values
    # For icon sets:
    # '3_arrows', '3_traffic_lights', '3_flags', '4_arrows', '5_arrows', ...
    # Full list: https://tstone-1.github.io/xlsxturbo/conditional-formatting/
    icon_type: str
    reverse: bool  # Reverse icon order
    icons_only: bool  # Show only icons, hide values
    icons: Sequence[ConditionalIcon]  # One entry per icon: custom thresholds and icons
    # For cell rules (type='cell'):
    # 'equal_to', 'not_equal_to', 'greater_than', 'less_than', 'between', 'containing',
    # 'errors', etc.; for 'average' 'above', 'below', '1_std_dev_above', ...; for
    # 'time_period' 'yesterday', 'last_7_days', 'this_month', ...
    criteria: str
    value: str | int | float  # Target value for comparison criteria; N for 'top'/'bottom'
    # Min/max value for 'between'/'not_between' criteria; on colour scales and
    # data bars, a fixed scale end instead of the column's lowest/highest value
    # (a formula string starting with '=' with min_type/max_type 'formula').
    min_value: int | float | str
    max_value: int | float | str
    format: _ConditionalCellFormat  # Format to apply when condition is met (bg_color, font_color, bold, etc.)
    stop_if_true: bool  # Rule types only: when this rule applies, Excel skips the later ones
    percent: bool  # 'top'/'bottom': value is a percentage of the cells
    # One rule over all matched columns instead of one per column (default False).
    # Not for 'cell', 'time_period' and 'formula'.
    across_columns: bool
    formula: str  # 'formula' type: the condition, starting with '='; no array constant such as {1,2}


class _CommentRequired(TypedDict):
    """Required field of :class:`CommentOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    text: str  # The comment text (required)


ObjectMovement = Literal[
    "move_and_size",
    "move_but_dont_size",
    "dont_move_or_size",
    "move_and_size_after",
]


class CommentOptions(_CommentRequired, total=False):
    """Options for cell comments/notes."""

    author: str  # Author name for the comment
    visible: bool  # Show the note permanently instead of only on hover
    width: int  # Note width in pixels, at least 1 (default 128)
    height: int  # Note height in pixels, at least 1 (default 74)
    font_name: str  # Note font (default 'Tahoma')
    font_size: float  # Note font size in points, above 0 (default 8)
    bg_color: str  # Note background ('#RRGGBB' or named; default '#FFFFE1')
    show_author_prefix: bool  # Start the note text with the bold author name (default True)
    alt_text: str  # Alternative text for accessibility


class _HyperlinkRequired(TypedDict):
    """Required fields of :class:`HyperlinkOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    cell: str  # Cell reference, e.g. 'B2' (required)
    url: str  # Link target: 'https://...', 'mailto:...', 'file:///...' or 'internal:Sheet2!A1' (required)


class HyperlinkOptions(_HyperlinkRequired, total=False):
    """One hyperlink in the dict form, an alternative to the ``(cell, url[, text])`` tuple."""

    text: str  # Text shown in the cell (default: the URL)
    tip: str  # Screen tip shown on hover, at most 255 characters
    format: ColumnFormat  # Cell format; replaces the default blue, underlined hyperlink style


class _ValidationRequired(TypedDict):
    """Required field of :class:`ValidationOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    type: ValidationType  # Required: validation type


class ValidationOptions(_ValidationRequired, total=False):
    """Data validation options for a column. 'type' is required.

    Supported types:
    - 'list': Dropdown with specified values
    - 'whole_number': Integer between min and max
    - 'decimal': Decimal number between min and max
    - 'text_length': Text length between min and max
    - 'date': A date between min and max (date or datetime values)
    - 'time': A time of day between min and max (time values)
    - 'custom': Input for which 'formula' is true
    - 'any': No restriction, only an input or error message

    'criteria' with 'value' (or with 'min' and 'max' for 'between' and
    'not_between') gives any comparison instead. A bound or value may be a
    formula string starting with '=', such as '=$H$1'. Excel refuses an array
    constant such as {1,2} in a validation formula, so one raises
    ConfigurationError; braces inside a "..." string or a quoted sheet name
    are text and are allowed.

    With only 'min' or only 'max' the rule is one-sided (at least / at most).
    'decimal' needs at least one of the two. A 'list' needs at least one
    value, and no value may contain a comma: Excel reads a comma as the
    separator between dropdown entries.

    For 'whole_number', 'min'/'max' are bounded to the i32 range
    (-2147483648..=2147483647); a value outside that range raises ValueError
    naming the field and range, instead of a misleading generic type error.
    """

    values: list[str]  # For 'list' type: dropdown options
    source: str  # For 'list' type, instead of values: a range or name, e.g. '=$H$1:$H$9'
    min: int | float | date | _time | str  # Lower bound; alone it gives a one-sided rule
    max: int | float | date | _time | str  # Upper bound; alone it gives a one-sided rule
    criteria: str  # 'between', 'not_between', 'equal_to', 'greater_than', 'less_than_or_equal_to', ...
    value: int | float | date | _time | str  # The operand of a single-value criteria
    formula: str  # For 'custom' type: the condition, starting with '='; no array constant such as {1,2}
    input_title: str  # Title for input prompt
    input_message: str  # Message for input prompt
    error_title: str  # Title for error message
    error_message: str  # Message for error message
    error_style: str  # 'stop' (default) refuses the entry, 'warning' and 'information' only warn
    ignore_blank: bool  # False refuses an empty entry (default True)
    show_input_message: bool  # False hides the input message (default True)
    show_error_message: bool  # False accepts invalid entries silently (default True)
    show_dropdown: bool  # For 'list' type: False hides the in-cell dropdown arrow (default True)


class RichTextFormat(TypedDict, total=False):
    """Format options for a rich text segment.

    Font-level keys only. A segment is an inline run inside one cell, so
    cell-level keys (bg_color, borders, alignment, wrap_text) would never render
    and are rejected at runtime; format the cell itself via column_formats or
    cells.
    """

    bold: bool
    italic: bool
    font_color: str  # '#RRGGBB' or named color
    font_size: float
    font_name: str  # Font family for this run
    underline: bool | _UnderlineStyle  # True = single
    strikethrough: bool  # Strike this run through
    font_script: _FontScript  # Superscript or subscript, e.g. the 2 in H2O


class _ImageRequired(TypedDict):
    """Required field of :class:`ImageOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    path: str  # Path to image file - PNG, JPEG, GIF, BMP (required)


class _ImageOptionalKeys(TypedDict, total=False):
    """The optional keys :class:`ImageOptions` and :class:`ImageDataOptions` share."""

    scale_width: float  # Scale factor for width (1.0 = original)
    scale_height: float  # Scale factor for height (1.0 = original)
    alt_text: str  # Alternative text for accessibility
    x_offset: int  # Horizontal offset within the anchor cell (pixels)
    y_offset: int  # Vertical offset within the anchor cell (pixels)
    width: int  # Displayed width in pixels, at least 1 (not with scale_width)
    height: int  # Displayed height in pixels, at least 1 (not with scale_height)
    keep_aspect_ratio: bool  # With width and height: fit inside that box, keeping the proportions
    fit_to_cell: Literal["stretch", "keep_aspect_ratio", "centered"]  # Scale the image to its cell
    url: str  # Hyperlink opened by clicking the image
    tip: str  # Screen tip of the image's hyperlink (needs url)
    decorative: bool  # Mark the image as decorative for screen readers
    object_movement: ObjectMovement  # How the image follows cells that move or resize


class ImageOptions(_ImageRequired, _ImageOptionalKeys, total=False):
    """Options for embedding images."""


class _ImageDataRequired(TypedDict):
    """Required field of :class:`ImageDataOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    data: bytes  # Image file contents - PNG, JPEG, GIF, BMP (required; not with path)


class ImageDataOptions(_ImageDataRequired, _ImageOptionalKeys, total=False):
    """Options for an image given as bytes in ``data`` instead of a ``path``."""


class _CheckboxRequired(TypedDict):
    """Required field of :class:`CheckboxOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    checked: bool  # Initial state: True (checked) or False (unchecked) - required at runtime


class CheckboxOptions(_CheckboxRequired, total=False):
    """Options for interactive cell checkboxes."""

    format: ColumnFormat  # Optional cell format (bg_color, font_color, border, etc.)


class TextboxFont(TypedDict, total=False):
    """Font options for textbox text."""

    name: str  # Font family name (e.g. 'Arial', 'Calibri')
    size: float  # Font size in points
    bold: bool
    italic: bool
    underline: bool
    color: str  # '#RRGGBB' or named color
    strikethrough: bool  # Strike the text through


class _TextboxPatternFillRequired(TypedDict):
    """Required field of :class:`TextboxPatternFill`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    pattern: Literal[
        "percent_5", "percent_10", "percent_20", "percent_25", "percent_30", "percent_40",
        "percent_50", "percent_60", "percent_70", "percent_75", "percent_80", "percent_90",
        "light_downward_diagonal", "light_upward_diagonal", "dark_downward_diagonal",
        "dark_upward_diagonal", "wide_downward_diagonal", "wide_upward_diagonal",
        "light_vertical", "light_horizontal", "narrow_vertical", "narrow_horizontal",
        "dark_vertical", "dark_horizontal", "dashed_downward_diagonal", "dashed_upward_diagonal",
        "dashed_horizontal", "dashed_vertical", "small_confetti", "large_confetti", "zigzag",
        "wave", "diagonal_brick", "horizontal_brick", "weave", "plaid", "divot", "dotted_grid",
        "dotted_diamond", "shingle", "trellis", "sphere", "small_grid", "large_grid",
        "small_check", "large_check", "outlined_diamond", "solid_diamond",
    ]  # Excel's pattern name (required)


class TextboxPatternFill(_TextboxPatternFillRequired, total=False):
    """A pattern fill for a textbox (``fill_pattern``)."""

    fg_color: str  # Pattern color ('#RRGGBB' or named)
    bg_color: str  # Color behind the pattern (default white when fg_color is set)


class _TextboxGradientFillRequired(TypedDict):
    """Required field of :class:`TextboxGradientFill`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    colors: list[str]  # 2 to 10 colors ('#RRGGBB' or named) (required)


class TextboxGradientFill(_TextboxGradientFillRequired, total=False):
    """A gradient fill for a textbox (``fill_gradient``)."""

    positions: list[int]  # Stop positions 0-100, ascending, one per color (default for 2-4 colors)
    type: Literal["linear", "radial", "rectangular", "path"]  # Gradient shape (default 'linear')
    angle: int  # Direction of a linear gradient in degrees, 0-359


class _TextboxRequired(TypedDict):
    """Required field of :class:`TextboxOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    text: str  # Textbox contents (required)


class TextboxOptions(_TextboxRequired, total=False):
    """Options for floating text shapes (textboxes)."""

    width: int  # Width in pixels (default 192)
    height: int  # Height in pixels (default 120)
    x_offset: int  # Horizontal offset within the anchor cell (pixels)
    y_offset: int  # Vertical offset within the anchor cell (pixels)
    font: TextboxFont  # Font properties
    fill_color: str  # Background fill color ('#RRGGBB' or named)
    line_color: str  # Border line color ('#RRGGBB' or named)
    alt_text: str  # Alternative text for accessibility
    align_horizontal: Literal["left", "center", "right"]  # Text alignment across the box
    align_vertical: Literal[
        "top", "middle", "bottom", "top_centered", "middle_centered", "bottom_centered"
    ]  # Text alignment down the box; *_centered also centres the text block across it
    text_direction: Literal[
        "horizontal", "rotate_90", "rotate_270", "rotate_90_east_asian", "stacked"
    ]  # Text direction
    line_width: float  # Border width in points, 0-1584
    line_dash_type: Literal[
        "solid", "round_dot", "square_dot", "dash", "dash_dot", "long_dash", "long_dash_dot",
        "long_dash_dot_dot",
    ]  # Border dash style
    line_transparency: int  # Border transparency in percent, 0-100 (needs line_color)
    show_line: bool  # False removes the border (not with the other line_* keys)
    fill_transparency: int  # Fill transparency in percent, 0-100 (needs fill_color)
    show_fill: bool  # False leaves the box unfilled (not with a fill_* key)
    fill_pattern: TextboxPatternFill  # Pattern fill (not with fill_color or fill_gradient)
    fill_gradient: TextboxGradientFill  # Gradient fill (not with fill_color or fill_pattern)
    url: str  # Hyperlink opened by clicking the textbox
    tip: str  # Screen tip of the textbox's hyperlink (needs url)
    text_link: str  # Show the value of this cell instead of text, e.g. 'A1' or 'Sheet1!$B$2'
    object_movement: ObjectMovement  # How the textbox follows cells that move or resize

ChartType = Literal[
    "area", "area_stacked", "area_percent_stacked",
    "stacked_area", "percent_stacked_area",  # aliases
    "bar", "bar_stacked", "bar_percent_stacked",
    "stacked_bar", "percent_stacked_bar",  # aliases
    "column", "col", "column_stacked", "column_percent_stacked",
    "stacked_column", "percent_stacked_column",  # aliases
    "doughnut", "donut",
    "line", "line_stacked", "line_percent_stacked",
    "stacked_line", "percent_stacked_line",  # aliases
    "pie", "radar", "radar_with_markers", "radar_filled",
    "scatter", "scatter_straight", "scatter_straight_with_markers",
    "scatter_smooth", "scatter_smooth_with_markers", "stock",
]


class ChartFont(TypedDict, total=False):
    """Font of a chart title, axis, legend, data label or data table."""

    name: str  # Font family name (e.g. 'Arial', 'Calibri')
    size: float  # Font size in points, 1-4000
    bold: bool  # False writes not-bold, which matters for titles (bold by default)
    italic: bool
    underline: bool
    strikethrough: bool
    color: str  # '#RRGGBB' or named color
    rotation: int  # Text angle -90..90, or 270/271 for stacked text


class ChartLine(TypedDict, total=False):
    """A line or border of a chart element."""

    color: str  # '#RRGGBB' or named color
    width: float  # Width in points, 0-1584
    dash_type: Literal[
        "solid", "round_dot", "square_dot", "dash", "dash_dot",
        "long_dash", "long_dash_dot", "long_dash_dot_dot",
    ]
    transparency: int  # 0 (opaque) to 100 (invisible)
    none: bool  # True removes the line; no other key may be given with it


class ChartFill(TypedDict, total=False):
    """A solid fill of a chart element. 'color' is needed unless 'none' is True."""

    color: str  # '#RRGGBB' or named color
    transparency: int  # 0 (opaque) to 100 (invisible)
    none: bool  # True removes the fill; no other key may be given with it


class ChartElementFormat(TypedDict, total=False):
    """Line and fill of a chart element (chart area, plot area, a point, an up/down bar)."""

    fill: ChartFill
    line: ChartLine
    border: ChartLine  # Alias for line; give only one


class _ChartMarkerRequired(TypedDict):
    """Required field of :class:`ChartMarkerOptions`; see there for the full shape."""

    type: Literal[
        "automatic", "none", "square", "diamond", "triangle", "x", "star",
        "short_dash", "long_dash", "circle", "plus",
    ]


class ChartMarkerOptions(_ChartMarkerRequired, total=False):
    """Marker of a line, scatter, radar or stock series. 'type' is required."""

    size: int  # 2-72
    fill: ChartFill
    line: ChartLine
    border: ChartLine  # Alias for line


class ChartDataLabelOptions(TypedDict, total=False):
    """Data labels of a series. An empty dict shows the values."""

    show_value: bool
    show_category: bool  # Category name (the X value on a scatter chart)
    show_series_name: bool
    show_percentage: bool  # Pie and doughnut charts only
    show_leader_lines: bool
    show_legend_key: bool
    position: Literal[
        "center", "right", "left", "above", "below",
        "inside_base", "inside_end", "outside_end", "best_fit",
    ]  # Which positions a chart type allows: see the charts page
    num_format: str  # Excel number format, e.g. '0.0%'
    font: ChartFont
    separator: Literal[",", ";", ".", "\n", " "]
    fill: ChartFill
    line: ChartLine
    border: ChartLine  # Alias for line


class _ChartTrendlineRequired(TypedDict):
    """Required field of :class:`ChartTrendlineOptions`; see there for the full shape."""

    type: Literal["linear", "exponential", "logarithmic", "polynomial", "power", "moving_average"]


class ChartTrendlineOptions(_ChartTrendlineRequired, total=False):
    """Trendline of a series. 'type' is required."""

    order: int  # Polynomial only, 2-6 (required for it)
    period: int  # Moving average only, 2-255 and below the point count (required for it)
    name: str  # Legend name of the trendline
    forward: float  # Extend forward by this many periods (not for moving average)
    backward: float  # Extend backward by this many periods (not for moving average)
    intercept: float  # Linear, exponential (> 0) or polynomial only
    display_equation: bool
    display_r_squared: bool
    label_font: ChartFont  # Font of the equation / R-squared label
    line: ChartLine
    show_in_legend: bool  # False removes the trendline's legend entry


class _ChartErrorBarsRequired(TypedDict):
    """Required field of :class:`ChartErrorBarsOptions`; see there for the full shape."""

    type: Literal["fixed", "percentage", "standard_deviation", "standard_error", "custom"]


class ChartErrorBarsOptions(_ChartErrorBarsRequired, total=False):
    """Error bars of a series. 'type' is required."""

    value: float  # Required for fixed (> 0), percentage and standard_deviation (>= 0)
    plus_values: str  # Custom only: sheet-qualified range of the plus amounts
    minus_values: str  # Custom only: sheet-qualified range of the minus amounts
    direction: Literal["both", "plus", "minus"]
    end_cap: bool  # Default True
    line: ChartLine


class ChartSeriesOptions(TypedDict, total=False):
    """Options for one chart data series.

    Note: 'values_range'/'values'/'data_range' and 'categories_range'/'categories'
    must include a sheet name (e.g. 'Sheet1!$B$2:$B$10'); a bare range like
    '$B$2:$B$10' raises ValueError.

    The styling keys below the ranges are accepted inside a 'series' item only,
    not at chart level, and several apply only to some chart types; a key the
    chart type cannot show is refused.
    """

    data_range: str  # Alias for values_range
    values_range: str  # Excel range for series values, e.g. 'Sheet1!$B$2:$B$10'
    values: str  # Alias for values_range
    categories_range: str  # Excel range for categories/X values
    categories: str  # Alias for categories_range
    name: str  # Series name or formula reference
    series_name: str  # Alias for name
    line: ChartLine  # Series line (line, scatter, radar) or column/bar/area border
    border: ChartLine  # Alias for line
    fill: ChartFill  # Fill of a column, bar, area or pie series
    marker: ChartMarkerOptions  # Line, scatter, radar and stock charts
    smooth: bool  # Smoothed line; line and scatter charts
    data_labels: ChartDataLabelOptions
    trendline: ChartTrendlineOptions  # Not on pie, doughnut, radar, stock or stacked charts
    y_error_bars: ChartErrorBarsOptions  # Area, column, line, scatter and stock charts
    x_error_bars: ChartErrorBarsOptions  # Bar and scatter charts
    gap: int  # Gap between bar/column clusters, 0-500 (percent of a bar width)
    overlap: int  # Overlap of bars/columns in a cluster, -100-100
    secondary_axis: bool  # Plot on the secondary axes
    invert_if_negative: bool  # Bar and column charts
    invert_if_negative_color: str  # Fill for negative bars; implies invert_if_negative
    points: Sequence[ChartElementFormat | None]  # Per-point format, e.g. pie slices; None keeps a point's default
    show_in_legend: bool  # False removes the series' legend entry


class ChartAxisOptions(TypedDict, total=False):
    """One chart axis ('x_axis', 'y_axis', 'x2_axis', 'y2_axis').

    A key the axis cannot show is refused: the scale keys need a value or date
    axis, the label skipping and alignment keys a category axis.
    """

    name: str  # Axis title; not together with the chart's x_axis_name/y_axis_name
    name_font: ChartFont  # Needs name (or the chart's x_axis_name/y_axis_name)
    font: ChartFont  # Font of the tick labels
    num_format: str  # Number format of the tick labels
    min: float  # Value or date axis
    max: float  # Value or date axis
    major_unit: float  # Value or date axis, > 0
    minor_unit: float  # Value or date axis, > 0
    major_unit_type: Literal["days", "months", "years"]  # Date axis
    minor_unit_type: Literal["days", "months", "years"]  # Date axis
    log_base: int  # Value axis, 2-1000
    reverse: bool  # Reverse the axis direction
    hidden: bool  # Hide the axis
    major_gridlines: bool
    minor_gridlines: bool
    major_gridlines_line: ChartLine  # Turns the major gridlines on
    minor_gridlines_line: ChartLine  # Turns the minor gridlines on
    label_position: Literal["next_to", "high", "low", "none"]
    label_alignment: Literal["center", "left", "right"]  # Category axis
    label_interval: int  # Category axis: label every n-th category, 1-31999
    tick_interval: int  # Category axis: tick mark every n-th category, 1-31999
    major_tick_type: Literal["none", "inside", "outside", "cross"]
    minor_tick_type: Literal["none", "inside", "outside", "cross"]
    crossing: Literal["automatic", "min", "max"] | float  # Where the other axis crosses this one
    position_between_ticks: bool  # Category or date axis
    display_units: Literal[
        "hundreds", "thousands", "ten_thousands", "hundred_thousands", "millions",
        "ten_millions", "hundred_millions", "billions", "trillions",
    ]  # Value axis
    display_units_visible: bool  # Show the units label (default True)
    date_axis: bool  # x_axis of an area, column, line or stock chart
    text_axis: bool  # Category or date axis
    line: ChartLine  # The axis line
    fill: ChartFill  # Fill behind the tick labels


class ChartUpDownBars(TypedDict, total=False):
    """Formats of the up and down bars of a line or stock chart."""

    up: ChartElementFormat
    down: ChartElementFormat


class ChartDataTableOptions(TypedDict, total=False):
    """Data table below the chart; giving the dict shows the table."""

    show_horizontal_borders: bool
    show_vertical_borders: bool
    show_outline_borders: bool
    show_legend_keys: bool
    font: ChartFont


class _ChartCombineRequired(TypedDict):
    """Required field of :class:`ChartCombineOptions`; see there for the full shape."""

    type: ChartType


class ChartCombineOptions(_ChartCombineRequired, total=False):
    """A second chart drawn on the same plot ('combine'). 'type' is required.

    It takes its series the same two ways a chart does; everything else (title,
    axes, legend) is set on the primary chart.
    """

    data_range: str  # Alias for values_range
    values_range: str  # Excel range for a single series values
    values: str  # Alias for values_range
    categories_range: str  # Excel range for categories/X values
    categories: str  # Alias for categories_range
    series: list[ChartSeriesOptions]  # Multiple series
    name: str  # Single-series name or formula reference
    series_name: str  # Alias for name


class _ChartRequired(TypedDict):
    """Required field of :class:`ChartOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    type: ChartType


class ChartOptions(_ChartRequired, total=False):
    """Options for native Excel charts.

    Note: 'type' and either 'data_range'/'values_range' or 'series' are required at runtime.
    Note: 'values_range'/'values'/'data_range' and 'categories_range'/'categories'
    must include a sheet name (e.g. 'Sheet1!$B$2:$B$10'); a bare range raises
    ValueError. This also applies to a chart-level 'categories_range'/'categories'
    used as the fallback for series that don't specify their own.
    """

    data_range: str  # Alias for values_range
    values_range: str  # Excel range for a single series values
    values: str  # Alias for values_range
    categories_range: str  # Excel range for categories/X values
    categories: str  # Alias for categories_range
    series: list[ChartSeriesOptions]  # Multiple series
    name: str  # Single-series name or formula reference
    series_name: str  # Alias for name
    title: str  # Chart title
    x_axis_name: str  # X/category axis title
    y_axis_name: str  # Y/value axis title
    width: int  # Width in pixels
    height: int  # Height in pixels
    x_offset: int  # Horizontal offset within the anchor cell (pixels)
    y_offset: int  # Vertical offset within the anchor cell (pixels)
    style: int  # Excel chart style id, 1-48 (validated; out-of-range raises)
    show_data_table: bool  # Show data table under the chart
    show_legend: bool  # Show chart legend (default True)
    legend_position: Literal["right", "left", "top", "bottom", "top_right"]
    x_axis: ChartAxisOptions  # X axis (the value axis of a bar chart)
    y_axis: ChartAxisOptions  # Y axis (the category axis of a bar chart)
    x2_axis: ChartAxisOptions  # Secondary X axis; needs a series with secondary_axis
    y2_axis: ChartAxisOptions  # Secondary Y axis; needs a series with secondary_axis
    title_font: ChartFont  # Needs title
    title_overlay: bool  # Draw the title over the plot area; needs title
    show_title: bool  # False hides the title, including Excel's automatic one
    legend_font: ChartFont
    legend_overlay: bool  # Draw the legend over the plot area
    legend_delete_series: Sequence[int]  # Legend entries to hide, by position
    chart_area: ChartElementFormat  # Border and fill of the whole chart
    plot_area: ChartElementFormat  # Border and fill of the plot area
    show_empty_cells_as: Literal["gaps", "zero", "connected"]
    show_hidden_data: bool  # Plot data in hidden rows and columns
    show_na_as_empty_cell: bool  # Treat #N/A as an empty cell
    up_down_bars: bool | ChartUpDownBars  # Line and stock charts
    high_low_lines: bool | ChartLine  # Line and stock charts
    drop_lines: bool | ChartLine  # Area, line and stock charts
    hole_size: int  # Doughnut hole size, 10-90 (percent)
    rotation: int  # Angle of the first pie/doughnut slice, 0-360
    alt_text: str  # Alternative text, at most 255 characters
    decorative: bool  # Mark the chart as decorative for screen readers
    object_movement: ObjectMovement
    scale_width: float  # Multiply the width, > 0
    scale_height: float  # Multiply the height, > 0
    data_table: ChartDataTableOptions  # Data table with options; implies show_data_table
    combine: ChartCombineOptions  # A second chart type on the same plot


PivotFunction = Literal[
    "sum", "count", "average", "max", "min", "product",
    "count_numbers", "std_dev", "std_dev_p", "var", "var_p",
]
PivotLayout = Literal["compact", "outline", "tabular"]


class _PivotValueFieldRequired(TypedDict):
    """Required field of :class:`PivotValueField`; see there for the full shape."""

    field: str  # A column name of the frame


class PivotValueField(_PivotValueFieldRequired, total=False):
    """One value field of a pivot table: a column and how it is summarised."""

    function: PivotFunction  # How the values are summarised (default 'sum')
    name: str  # Caption in the pivot table (default Excel's, e.g. 'Sum of Volume')
    num_format: str  # Excel number format of the values, e.g. '#,##0.00'


class PivotTableOptions(TypedDict, total=False):
    """Options for a native Excel pivot table over the frame it is given with.

    The source is always the frame's own written range, header row included, so
    every field is a column name of that frame. All keys are optional; a pivot
    table with no fields is valid and shows Excel's empty field list.

    The pivot data is not stored in the file: Excel builds it from the source
    when the workbook is opened. An application that does not refresh pivot
    tables on load shows an empty table, and Excel asks to save on close.
    """

    rows: list[str]  # Row fields, outermost first
    columns: list[str]  # Column fields, outermost first
    filters: list[str]  # Filter (page) fields, shown above the table
    values: list[str | PivotValueField]  # A bare column name sums that column
    style: str | None  # 'Light16' (default) ... 'Medium28', 'Dark1'...; None: no style
    layout: PivotLayout  # Default 'compact'
    row_grand_totals: bool  # Default True
    column_grand_totals: bool  # Default True


SparklineType = Literal["line", "column", "col", "win_loss", "win_lose", "winloss", "winlose"]


class _SparklineRequired(TypedDict):
    """Required field of :class:`SparklineOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    range: str  # Sheet-qualified data range, e.g. 'Sheet1!A2:C2' (1D) or 'Sheet1!A2:C10' (2D, group)


class SparklineOptions(_SparklineRequired, total=False):
    """Options for a native Excel sparkline (mini in-cell chart)."""

    type: SparklineType  # Sparkline style (default 'line')
    style: int  # Built-in sparkline style id, 1-36
    markers: bool  # Show a marker on every data point
    high_point: bool  # Highlight the highest point
    low_point: bool  # Highlight the lowest point
    first_point: bool  # Highlight the first point
    last_point: bool  # Highlight the last point
    negative_points: bool  # Highlight negative points
    show_axis: bool  # Show a horizontal axis line
    show_hidden_data: bool  # Plot data in hidden rows/columns
    group_max: bool  # Use a common max across a grouped sparkline
    group_min: bool  # Use a common min across a grouped sparkline
    right_to_left: bool  # Plot the data right-to-left
    column_order: bool  # Plot data column-by-column instead of row-by-row
    color: str  # Sparkline series color ('#RRGGBB' or named)
    high_point_color: str  # High-point marker color
    low_point_color: str  # Low-point marker color
    first_point_color: str  # First-point marker color
    last_point_color: str  # Last-point marker color
    negative_points_color: str  # Negative-points marker color
    markers_color: str  # Marker color
    line_weight: float  # Line weight in points (line sparklines)
    custom_max: float  # Custom vertical-axis maximum
    custom_min: float  # Custom vertical-axis minimum
    date_range: str  # Sheet-qualified range supplying X-axis date values, e.g. 'Sheet1!A1:C1'
    show_empty_cells_as: Literal["gaps", "zero", "connected"]  # As the chart key; default 'gaps'


class _ArrayFormulaRequired(TypedDict):
    """The expression to evaluate at the top left of an array."""

    formula: str


class ArrayFormulaOptions(_ArrayFormulaRequired, total=False):
    """An Excel array formula beginning with '=' and an optional spill flag."""

    dynamic: bool  # Force dynamic array metadata even for ordinary expressions.


class _CellValueRequired(TypedDict):
    """Required field of :class:`CellValueOptions`; see there for the full shape.

    Split out so the requirement is expressed in the type rather than only
    in prose. A single ``total=False`` TypedDict would let a checker accept
    an empty dict, which the runtime rejects.
    """

    value: str | int | float | bool | date | datetime | None  # The cell value (required); None writes an empty cell


class CellValueOptions(_CellValueRequired, total=False):
    """Options for a cell write with custom formatting."""

    format: ColumnFormat | None  # Reusable full format; non-None shorthand fields override it
    num_format: str  # Excel number format string, e.g. '@' for text, '0.00' for decimal
    font_name: str  # Font family, e.g. 'Arial'
    quote_prefix: bool  # Excel quote marker; does not change the cell value or type
    align_horizontal: str  # 'left', 'center', 'right', 'fill', 'justify', 'center_across', 'distributed'
    align_vertical: str  # 'top', 'center', 'bottom', 'justify', 'distributed'
    wrap_text: bool  # Enable text wrapping within cell


PageOrientation = Literal["portrait", "landscape"]
PageOrder = Literal["down_then_over", "over_then_down"]
# Names from the paper index table of the writer's documentation, lowercase
# only; any other paper is given by its index, 0 (printer default) to 118, excluding 48 and 49.
PaperName = Literal["letter", "tabloid", "legal", "a3", "a4", "a5"]


class PageMargins(TypedDict, total=False):
    """Printed page margins in inches. A margin left out keeps Excel's default."""

    # Each 0 to 50 inches.
    left: float  # Default 0.7
    right: float  # Default 0.7
    top: float  # Default 0.75
    bottom: float  # Default 0.75
    header: float  # Distance of the header from the page edge, default 0.3
    footer: float  # Distance of the footer from the page edge, default 0.3


class PageSetupOptions(TypedDict, total=False):
    """How a sheet prints. All keys are optional; a key left out keeps Excel's default.

    ``scale`` and ``fit_to_pages`` cannot be combined, and neither can
    ``fit_to_pages`` and page breaks: Excel prints either at a scale or fitted
    to pages, and ignores manual breaks on a fitted sheet.
    """

    orientation: PageOrientation  # Default 'portrait'
    first_page_number: int  # 1-65535, omit for automatic numbering
    paper_size: int | PaperName  # Excel's paper index 0-47 or 50-118, 0 is the printer default; or a name
    margins: PageMargins  # Inches
    print_area: str  # Cell, range or whole columns, e.g. 'B2', 'A1:D20' or 'A:D'
    # The pairs below are any two-element sequence, a tuple or a list; never a str or bytes.
    repeat_rows: int | Sequence[int]  # Zero-based row, or (first, last), printed atop every page
    repeat_columns: int | Sequence[int] | str  # Zero-based column, (first, last) or 'A:B'
    fit_to_pages: Sequence[int]  # (width, height) in pages; 0 means as many as needed
    scale: int  # Print scale in percent, 10-400
    print_gridlines: bool  # Print the cell gridlines
    print_headings: bool  # Print the row numbers and column letters
    black_and_white: bool  # Print in black and white
    draft: bool  # Print in draft quality
    center_horizontally: bool  # Centre the data between the left and right margins
    center_vertically: bool  # Centre the data between the top and bottom margins
    page_order: PageOrder  # Default 'down_then_over'
    row_breaks: Sequence[int]  # Zero-based rows that start a new page, each 1 or more
    column_breaks: Sequence[int]  # Zero-based columns that start a new page, each 1 or more
    header: str  # Excel header codes, e.g. '&CPage &P of &N'; at most 255 characters
    footer: str  # As header
    header_images: Mapping[Literal["left", "center", "right"], str | bytes]  # Image paths or bytes
    footer_images: Mapping[Literal["left", "center", "right"], str | bytes]
    header_footer_scale_with_doc: bool  # Scale header and footer with the sheet, default True
    header_footer_align_with_margins: bool  # Align header and footer with the margins, default True


SheetViewMode = Literal["normal", "page_layout", "page_break_preview"]


class SheetViewOptions(TypedDict, total=False):
    """How a sheet looks and behaves when the workbook is opened. All keys are optional.

    Cells are plain Excel references such as ``'B2'``, in upper or lower case:
    no ``$`` signs, sheet name, whole column or row, leading zero or space. The
    four sheet state keys (``hidden``, ``active``, ``selected``, ``first_tab``)
    are checked across every sheet of the call: one sheet is active, the first
    unless another sets ``active``, and the active sheet cannot be hidden or set
    ``selected=False`` or ``active=False``. A hidden sheet cannot be selected or
    the first tab, only one sheet can be the first tab, and ``first_tab=False``
    on the first sheet needs ``first_tab=True`` on another.

    With frozen panes, ``top_left_cell`` is refused (``freeze_panes_top_left_cell``
    is the scroll position there), and
    ``freeze_panes_top_left_cell`` must be neither above nor left of the freeze
    cell. ``freeze_panes_top_left_cell`` scrolls a frozen axis only: column A
    when no column is frozen, row 1 when no row is. ``view='page_layout'``
    cannot be combined with ``freeze_panes``.
    """

    zoom: int  # Percent, 10-400; default 100
    show_gridlines: bool  # Show the cell gridlines on screen, default True
    right_to_left: bool  # Column A on the right, for right-to-left languages
    view: SheetViewMode  # Default 'normal'
    show_zeros: bool  # Show zero values, default True; False shows those cells empty
    selection: str  # 'B2' or 'B2:D5'; the first cell is the active cell
    top_left_cell: str  # First cell shown at the top left, e.g. 'C10'; not with frozen panes
    freeze_panes_top_left_cell: str  # First cell shown in the scrolling area; needs freeze_panes
    hidden: bool | Literal["very_hidden"]  # 'very_hidden' is not listed in Excel's Unhide dialog
    active: bool  # The sheet shown when the workbook opens; default the first sheet
    selected: bool  # Tab selected (grouped) together with the active sheet's
    first_tab: bool  # Leftmost tab shown in the tab bar; default the first sheet
    summary_rows_below: bool  # Outline button of a row group below it, default True; False puts it above
    summary_columns_right: bool  # Outline button of a column group right of it, default True; False: left
    hidden_rows: Sequence[str]  # Excel rows, e.g. ["2", "5:10"]
    hidden_columns: Sequence[str]  # Excel columns, e.g. ["B", "D:F"]
    default_row_height: float  # Points, 0.75 to 409.5
    hide_unused_rows: bool  # Hide unused rows without listing them individually


class _RowGroupRequired(TypedDict):
    """Required fields of :class:`RowGroup`."""

    rows: str  # Excel row numbers: '5:20', or '5' for one row


class RowGroup(_RowGroupRequired, total=False):
    """One outline group of ``row_groups``; a plain ``'5:20'`` string is an open group."""

    collapsed: bool  # Hide the rows when the workbook opens; default False


IgnoreError = Literal[
    "number_stored_as_text",
    "formula_error",
    "formula_differs",
    "formula_refers_to_empty_cells",
    "formula_omits_cells",
    "data_validation_error",
    "two_digit_text_year",
    "unlocked_cells_with_formula",
    "inconsistent_column_formula",
]


class _ColumnGroupRequired(TypedDict):
    """Required fields of :class:`ColumnGroup`."""

    columns: str  # Excel column letters: 'C:E', or 'C' for one column


class ColumnGroup(_ColumnGroupRequired, total=False):
    """One outline group of ``column_groups``; a plain ``'C:E'`` string is an open group."""

    collapsed: bool  # Hide the columns when the workbook opens; default False


class _UnprotectedRangeRequired(TypedDict):
    """Required fields of :class:`UnprotectedRange`."""

    range: str  # 'B2' or 'B2:D10'


class UnprotectedRange(_UnprotectedRangeRequired, total=False):
    """A range users may edit on a protected sheet, with a title and its own password."""

    name: str  # Title in Excel's Allow Edit Ranges dialog; default 'Range1', 'Range2', ... by position
    password: str  # Printable ASCII, 1-255 characters; asked for before the range can be edited


class ProtectionOptions(TypedDict, total=False):
    """Worksheet protection. All keys are optional; any key that is set protects the sheet.

    ``protection=True`` protects the sheet with Excel's defaults; ``{}`` and ``False``
    protect nothing (per sheet they switch a workbook-wide ``protection`` off).
    Each permission key says whether users may still do that on the protected
    sheet; a key left out keeps Excel's default, shown after it. Cells stay
    editable only where the cell format sets ``locked: False``.

    The password is stored as Excel's legacy 16-bit hash, which is not security:
    anyone with the file can remove the protection. It must be printable ASCII.
    No error message quotes it, and the repr of ``ExportOptions`` shows it as ``'***'``.
    """

    password: str  # Printable ASCII, 1-255 characters
    objects: bool  # Edit objects such as charts and images; default False
    scenarios: bool  # Edit scenarios; default False
    format_cells: bool  # Default False
    format_columns: bool  # Default False
    format_rows: bool  # Default False
    insert_columns: bool  # Default False
    insert_rows: bool  # Default False
    insert_hyperlinks: bool  # Default False
    delete_columns: bool  # Default False
    delete_rows: bool  # Default False
    select_locked_cells: bool  # Default True
    select_unlocked_cells: bool  # Default True; False needs select_locked_cells=False too
    sort: bool  # Default False
    autofilter: bool  # Use existing filter buttons; default False
    pivot_tables: bool  # Use pivot tables; default False
    unprotected_ranges: Sequence[str | UnprotectedRange]  # Ranges users may edit, e.g. 'B2:D10'


class DocumentProperties(TypedDict, total=False):
    """The document properties of the workbook, shown in Excel under File > Info.

    All keys are optional. Text values hold at most 32768 UTF-16 units and no control
    characters except a tab and a line feed, no U+FFFE or U+FFFF and no lone
    surrogate. Datetimes must carry a time zone: they are stored in UTC, to the
    second (microseconds are dropped), within the years 1900 to 9999; ``pd.NaT``
    is refused. A finite custom float is written with up to 15 significant
    digits. numpy scalars are taken as custom values.
    """

    title: str
    subject: str
    author: str  # Also written as the last author
    manager: str
    company: str
    category: str
    keywords: str
    comments: str
    status: str  # Such as 'Draft' or 'Final'
    hyperlink_base: str  # Base address for relative hyperlinks
    created: datetime  # Timezone-aware; fixes the creation and modification time
    # Name -> value; int within -2147483648 to 2147483647; finite float; str not empty; datetime timezone-aware
    custom: Mapping[str, str | int | float | bool | datetime]


TableTotalFunction = Literal["average", "count", "count_nums", "max", "min", "std_dev", "sum", "var"]
"""Excel's total-row functions, written as ``SUBTOTAL`` formulas that skip filtered-out rows."""


class TableColumnOptions(TypedDict, total=False):
    """What the total row of a table shows under one column: a function or a label, not both."""

    # A function name, or a formula of your own starting with '=' (at most 8192 characters,
    # an emoji counting as two). A sum, average, max or min takes the format of the column's
    # values; the other functions and a formula of your own stay unformatted.
    total_function: TableTotalFunction | str
    # Text, 1 to 255 characters (an emoji counts as two), no control characters
    total_label: str


class TableOptions(TypedDict, total=False):
    """Settings of the Excel table ``table_style`` writes for a frame. All keys are optional.

    Needs ``table_style`` and the header row. A frame with no data rows still validates the options and writes no table.
    A key left out keeps Excel's default, shown after it. ``{}`` changes nothing (per
    sheet it switches a workbook-wide ``table_options`` off).
    """

    total_row: bool  # A total row below the data; default False
    columns: Mapping[str, TableColumnOptions]  # Column name or pattern -> its total; needs total_row
    banded_rows: bool  # Default True
    banded_columns: bool  # Default False
    first_column: bool  # Highlight the first column; default False
    last_column: bool  # Highlight the last column; default False
    autofilter: bool  # Filter buttons in the header row; default True
    alt_text: str  # Alternative text for accessibility, 1 to 255 characters (an emoji counts as two)
    alt_text_title: str  # Title of the alternative text, 1 to 255 characters (an emoji counts as two)


class SheetOptions(TypedDict, total=False):
    """Per-sheet options for dfs_to_xlsx. All fields are optional.

    For the dict/list-valued options below (column_widths, header_format, header_formats,
    column_formats, conditional_formats, formula_columns, array_formulas, merged_ranges,
    hyperlinks, comments, validations, rich_text, images, checkboxes,
    textboxes, charts, sparklines, pivot_tables, cells, page_setup,
    sheet_view, protection, table_options, row_groups, column_groups, ignore_errors): passing an explicitly
    empty dict/list for a sheet
    disables that global default for that sheet rather than falling back to
    it; ``protection=False`` does the same. Omitting the key entirely (or passing None) still falls back to the
    global default as before.

    A per-sheet `column_widths` dict combined with `autofit=True` (global or
    per-sheet) no longer suppresses autofit: explicit widths win for the
    columns they name, and every other column is still autofitted. An
    `'_all'` entry caps the autofit width for those other columns instead of
    overriding it. An explicitly empty `column_widths: {}` for a sheet has no
    explicit widths to apply, so the sheet is autofitted exactly as if
    `column_widths` had been omitted.
    """

    header: bool | None
    autofit: bool | None
    table_style: str | None
    freeze_panes: bool | tuple[int, int] | None  # True: below the header; (row, col): at that cell
    autofilter: bool | None  # Filter buttons on the header row, without a table
    tab_color: str | None  # '#RRGGBB' or a named colour; None removes a workbook-wide colour
    startrow: int | None  # Zero-based sheet row of the header; rows above stay free
    # Keys: int index or '_all'. Three mappings, because a mapping is invariant in its key
    # type: `Mapping[int | str, float]` alone refuses a `dict[int, float]`.
    column_widths: Mapping[int, float] | Mapping[str, float] | Mapping[int | str, float] | None
    row_heights: Mapping[int, int | float] | None
    table_name: str | None
    header_format: HeaderFormat | None
    header_formats: Mapping[str, HeaderFormat] | None  # Pattern -> header format, on top of header_format
    column_formats: Mapping[str, ColumnFormat] | None  # Pattern -> format ('prefix*', '*suffix', '*contains*', exact)
    conditional_formats: Mapping[str, ConditionalFormat | Sequence[ConditionalFormat]] | None  # Column -> config
    array_formulas: Mapping[str, str | ArrayFormulaOptions] | None
    formula_columns: Mapping[str, str] | None  # Column name -> Excel formula template with {row} placeholder
    merged_ranges: Sequence[tuple[str, str] | tuple[str, str, HeaderFormat]] | None  # (range, text[, format])
    hyperlinks: Sequence[tuple[str, str] | tuple[str, str, str] | HyperlinkOptions] | None  # Tuples or dicts
    comments: Mapping[str, str | CommentOptions] | None  # Cell ref -> comment text or options
    validations: Mapping[str, ValidationOptions] | None  # Column name/pattern -> validation options
    rich_text: Mapping[str, Sequence[tuple[str, RichTextFormat] | str]] | None  # Cell ref -> segments
    images: Mapping[str, str | ImageOptions | ImageDataOptions] | None  # Cell ref -> image path or options
    checkboxes: Mapping[str, bool | CheckboxOptions] | None  # Cell ref -> checked state or options
    textboxes: Mapping[str, str | TextboxOptions] | None  # Cell ref -> text or textbox options
    charts: Mapping[str, ChartOptions] | None  # Cell ref -> native Excel chart options
    sparklines: Mapping[str, SparklineOptions] | None  # Location ref -> sparkline options
    pivot_tables: Mapping[str, PivotTableOptions] | None  # 'A3' or 'Sheet!A3' -> pivot table over this frame
    # Cell ref -> value or options
    cells: Mapping[str, str | int | float | bool | date | datetime | CellValueOptions | None] | None
    page_setup: PageSetupOptions | None  # Print settings; only the first entry for a sheet may set it
    sheet_view: SheetViewOptions | None  # Zoom, gridlines, sheet state; only the first entry for a sheet may set it
    protection: ProtectionOptions | bool | None  # Sheet protection; only the first entry for a sheet may set it
    table_options: TableOptions | None  # Total row, banding and filter of this frame's table
    row_groups: Sequence[str | RowGroup] | None  # Outline groups; only the first entry for a sheet may set it
    ignore_errors: Mapping[str, IgnoreError] | None  # One warning per cell or range, set on the first entry
    column_groups: Sequence[str | ColumnGroup] | None  # Outline groups; only the first entry for a sheet may set it
