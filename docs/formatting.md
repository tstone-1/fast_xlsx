# Formatting

Cell appearance is controlled by three groups of options: the header row
(`header_format`, and `header_formats` per column), the data columns (`column_formats`, matched by name or pattern), and
the sheet geometry (widths, heights, merged ranges). Format dictionaries reject unknown
keys rather than ignoring them, so a typo is an error and not a silently missing
style.

## Header Styling

Apply custom formatting to header cells:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Name': ['Alice', 'Bob'], 'Score': [95, 87]})

# Bold headers
xlsxturbo.df_to_xlsx(df, "bold.xlsx", header_format={'bold': True})

# Full styling with colors
xlsxturbo.df_to_xlsx(df, "styled.xlsx", header_format={
    'bold': True,
    'bg_color': '#4F81BD',   # Blue background
    'font_color': 'white'    # White text
})

# Available options:
# - bold (bool): Bold text
# - italic (bool): Italic text
# - font_color (str): '#RRGGBB' or named color (white, black, red, blue, etc.)
# - bg_color (str): Background color
# - font_size (float): Font size in points
# - font_name (str): Font family, e.g. 'Arial'
# - quote_prefix (bool): Excel quote marker; leaves the value and type unchanged
# - underline (bool): Underlined text
# - border (bool|str): True = thin all sides, or a style name
# - border_left/right/top/bottom (bool|str): Per-side border, same values
# - border_color (str): Color for all borders
# - align_horizontal (str): 'left', 'center', 'right', 'fill', 'justify',
#     'center_across', 'distributed'
# - align_vertical (str): 'top', 'center', 'bottom', 'justify', 'distributed'
# - wrap_text (bool): Enable text wrapping within cell
```

`header_format` also applies to the header row of an Excel table (`table_style`). The
format is drawn over the table style, so a background colour in `header_format` replaces
the style's header colour.

### Header Format per Column

`header_formats` formats the headers of single columns, for example to show which columns
belong together. Its keys are column names or patterns, matched as in
[`column_formats`](#column-formatting), and the first match wins:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'in_qty': [2], 'in_price': [5.0], 'check': ['ok']})

xlsxturbo.df_to_xlsx(
    df,
    "groups.xlsx",
    header_format={'bold': True},
    header_formats={
        'in_*': {'bg_color': '#DDEBF7'},
        'out_*': {'bg_color': '#E2EFDA'},
        'check': {'bg_color': '#EDEDED', 'bold': False},
    },
    formula_columns={'out_total': '=A{row}*B{row}'},
)
```

- The matched format goes on top of `header_format`, as if both were written in one
  dictionary: `in_qty` is bold and blue, and `check` is not bold. A key set to `None` keeps
  the value of `header_format`.
- The names in `formula_columns` can be matched too.
- A pattern that matches no column raises `ConfigurationError`. With `header=False` the
  option has no effect, but it is still checked.
- An entry in `cells` with a `value` for a header cell replaces its value and its format;
  [without a `value`](cells.md#format-a-cell-without-changing-its-value) it adds to the format.

> **Note:** Unknown keys (e.g. `'color'` instead of `'font_color'`) and wrong value types raise an error listing the valid options. Applies to `header_format`, `header_formats`, `column_formats`, `conditional_formats[...]['format']`, `images`, `validations`, `textboxes`, `charts`, `sparklines`, and `rich_text` segment formats.
>
> `rich_text` segments accept **font-level keys only** (`bold`, `italic`, `underline`, `font_color`, `font_size`, `font_name`, `strikethrough`, `font_script`). A segment is an inline run inside one cell, so cell-level keys - `bg_color`, borders, `align_horizontal`/`align_vertical`, `wrap_text`, `quote_prefix` - would never render and are rejected rather than silently ignored. Format the cell itself via `column_formats` or `cells` instead.
>
> Column patterns in `header_formats`, `column_formats`, `conditional_formats`, and `validations` must match at least one DataFrame column. A zero-match exact name or wildcard raises `ValueError` instead of silently omitting the requested behavior.

## Column Formatting

`font_name` and `quote_prefix` also work in merged-range formats. Conditional-format
rules reject `font_name`, `font_size`, `align_horizontal`, `align_vertical`,
`wrap_text` and `quote_prefix`, because these properties are not written into the
rule's differential format. Set them through `column_formats` instead. An explicit
`None` for any of these keys is treated as absent.
`quote_prefix` changes Excel's quote marker, not the stored value or type. Pass
identifiers as strings and use `num_format='@'` when text formatting is needed.

Apply formatting to data columns using pattern matching. Unknown keys raise errors (see [Header Styling](#header-styling)).

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'product_id': [1, 2, 3],
    'product_name': ['Widget A', 'Widget B', 'Widget C'],
    'price_usd': [19.99, 29.99, 39.99],
    'price_eur': [17.99, 26.99, 35.99],
    'quantity': [100, 75, 50]
})

# Format columns by pattern
xlsxturbo.df_to_xlsx(df, "report.xlsx", column_formats={
    'price_*': {'num_format': '$#,##0.00', 'bg_color': '#E8F5E9'},  # All price columns
    'quantity': {'bold': True}  # Exact match
})

# Wildcard patterns:
# - 'prefix*' matches columns starting with 'prefix'
# - '*suffix' matches columns ending with 'suffix'
# - '*contains*' matches columns containing 'contains'
# - 'exact' matches column name exactly

# Available format options:
# - bg_color (str): Background color ('#RRGGBB' or named)
# - font_color (str): Text color
# - font_name (str): Font family, e.g. 'Arial'
# - quote_prefix (bool): Excel quote marker; leaves the value and type unchanged
# - num_format (str): Excel number format ('0.00', '#,##0', '0.00%', etc.)
#   Date and datetime values keep 'yyyy-mm-dd' / 'yyyy-mm-dd hh:mm:ss' unless this is set.
# - bold (bool): Bold text
# - italic (bool): Italic text
# - underline (bool): Underlined text
# - border (bool|str): True = thin all sides, or a style name for all sides
# - border_left (bool|str): True = thin, or a style name, left side only
# - border_right (bool|str): True = thin, or a style name, right side only
# - border_top (bool|str): True = thin, or a style name, top side only
# - border_bottom (bool|str): True = thin, or a style name, bottom side only
# - border_color (str): Color for all borders ('#RRGGBB' or named)
#
# Every border key takes either a bool or a style name. True means thin;
# False means no border, which is the same as omitting the key.
# Border styles: thin, medium, thick, dashed, dotted, double, hair,
#   medium_dashed, dash_dot, medium_dash_dot, dash_dot_dot,
#   medium_dash_dot_dot, slant_dash_dot
# - align_horizontal (str): 'left', 'center', 'right', 'fill', 'justify',
#     'center_across', 'distributed'
# - align_vertical (str): 'top', 'center', 'bottom', 'justify', 'distributed'
# - wrap_text (bool): Enable text wrapping within cell

# First matching pattern wins (order preserved)
xlsxturbo.df_to_xlsx(df, "report.xlsx", column_formats={
    'price_usd': {'bg_color': '#FFEB3B'},  # Specific: yellow for USD
    'price_*': {'bg_color': '#E3F2FD'}     # General: blue for other prices
})

# Per-side borders with style control
xlsxturbo.df_to_xlsx(df, "report.xlsx", column_formats={
    'price_usd': {'border_right': 'thick'},              # Thick right border only
    'quantity': {'border': 'thin'},                       # Thin border all sides
    'product_name': {'border_left': 'medium', 'border_right': 'medium'},  # Left+right
})
```

## More Format Keys

These keys work in `header_format`, `header_formats`, `column_formats`, `merged_ranges`, `cells` and
`checkboxes` formats. The last column says whether a conditional format rule's `format`
takes the key too, and the second whether a `rich_text` segment does.

| Key | Rich text | Value | Written as | Conditional |
|-----|-----------|-------|------------|-------------|
| `underline` | yes | `True`, or `'single'`, `'double'`, `'single_accounting'`, `'double_accounting'` | `True` is the single underline it always was | `'single'` and `'double'` only |
| `strikethrough` | yes | bool | text struck through | yes |
| `font_script` | yes | `'superscript'` or `'subscript'` | raised or lowered small text | no |
| `border_left_color`, `border_right_color`, `border_top_color`, `border_bottom_color` | no | colour | one side's border colour, over `border_color` | yes |
| `pattern` | no | fill pattern name, see below | patterned fill; `bg_color` is the background | yes |
| `fg_color` | no | colour | colour of the pattern's lines or dots | yes |
| `border_diagonal` | no | `True` (thin) or a border style name | diagonal line through the cell | no |
| `border_diagonal_type` | no | `'up'`, `'down'` or `'up_down'` | direction of the diagonal | no |
| `border_diagonal_color` | no | colour | colour of the diagonal | no |
| `rotation` | no | integer -90 to 90, or 270 | text angle; 270 stacks the letters vertically | no |
| `indent` | no | integer 0 to 250 | indent level. Large indents can leave no room for a number, so Excel displays `###` | no |
| `shrink` | no | bool | shrinks the text to fit the cell width | no |
| `reading_order` | no | `'context'`, `'left_to_right'` or `'right_to_left'` | text direction; `'context'` is Excel's default | no |
| `locked` | no | bool | `False` leaves the cell editable on a protected sheet | no |
| `hidden` | no | bool | hides the formula on a protected sheet | no |

Fill patterns: `solid`, `medium_gray`, `dark_gray`, `light_gray`, `dark_horizontal`,
`dark_vertical`, `dark_down`, `dark_up`, `dark_grid`, `dark_trellis`, `light_horizontal`,
`light_vertical`, `light_down`, `light_up`, `light_grid`, `light_trellis`, `gray125`,
`gray0625`.

Some combinations would be written but never shown, so they are refused rather than
accepted:

- a side colour with no border on that side (set `border` or the side's own key);
- `border_diagonal` without `border_diagonal_type`, or the other way round, and
  `border_diagonal_color` without both;
- `fg_color` without `pattern`, or with the `solid` pattern (for a plain fill use `bg_color`);
- `shrink` together with `wrap_text`, or with `align_horizontal` `'fill'`, `'justify'` or
  `'distributed'`;
- `indent` together with `align_horizontal` `'center'`, `'fill'`, `'justify'` or
  `'center_across'`. Without `align_horizontal`, an indent aligns the text left.

`locked` and `hidden` have no effect until the sheet is protected with `protection` (see
[Sheet protection](protection.md)): Excel locks every cell by default, so `locked=False` is
the setting that matters, for the cells a user may still edit.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Region': ['North', 'South'], 'Q1': [120, 95], 'Q2': [130, 90]})

# Font effects and a rotated, patterned header
xlsxturbo.df_to_xlsx(df, "styled.xlsx",
    header_format={
        'bold': True,
        'underline': 'double',
        'rotation': 45,
        'pattern': 'light_up',
        'fg_color': '#4F81BD',
        'bg_color': 'white',
    },
    column_formats={
        'Region': {'indent': 1},
        'Q*': {'border': 'thin', 'border_bottom_color': 'red', 'locked': False},
    },
)

# A struck-through value and a crossed-out cell
xlsxturbo.df_to_xlsx(df, "crossed.xlsx",
    cells={
        'E1': {'value': 'old price', 'format': {'strikethrough': True}},
        'E2': {'value': '', 'format': {
            'border_diagonal': True, 'border_diagonal_type': 'up_down',
            'border_diagonal_color': 'gray',
        }},
    },
)

# Superscript and subscript in a rich text cell
xlsxturbo.df_to_xlsx(df, "chem.xlsx",
    rich_text={'E1': ['H', ('2', {'font_script': 'subscript'}), 'O, 10',
                      ('3', {'font_script': 'superscript'})]},
)

# The new font and fill keys in a conditional format rule
xlsxturbo.df_to_xlsx(df, "flagged.xlsx",
    conditional_formats={'Q2': {
        'type': 'cell', 'criteria': 'less_than', 'value': 100,
        'format': {'strikethrough': True, 'pattern': 'light_grid', 'fg_color': 'red'},
    }},
)
```

## Custom Column Widths and Row Heights

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Name': ['Alice', 'Bob', 'Charlie'],
    'Department': ['Engineering', 'Marketing', 'Sales'],
    'Salary': [75000, 65000, 55000]
})

# Set specific column widths (column index -> width in characters)
xlsxturbo.df_to_xlsx(df, "report.xlsx", 
    column_widths={0: 20, 1: 25, 2: 15}
)

# Set specific row heights (row index -> height in points)
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    row_heights={0: 25}  # Make header row taller
)

# Combine with other options
xlsxturbo.df_to_xlsx(df, "styled.xlsx",
    table_style="Medium9",
    freeze_panes=True,
    column_widths={0: 20, 1: 30, 2: 15},
    row_heights={0: 22}
)
```

### Excel's own limits

Excel caps a column at 255 characters and a row at 409.5 points. A larger value
is accepted rather than rejected, and nothing is lost by asking for one: widths
above the cap are already clamped as the file is written (255, 300 and
1,000,000 all produce the same stored width), and Excel clamps an over-limit
row height when it loads the workbook. Measured on Excel for Mac 16: a workbook
written with `row_heights={0: 500}` or `{0: 1e6}` opens with no repair prompt
and shows a height of 409.5, and one written with `column_widths={0: 1e6}`
shows the same width as `{0: 255}`. So the values below the cap are the ones
worth writing, but an over-limit one costs only its own precision.

## Global Column Width Cap

Use `column_widths={'_all': value}` to cap all columns at a maximum width:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Name': ['Alice', 'Bob'],
    'VeryLongDescription': ['A' * 100, 'B' * 100],
    'Score': [95, 87]
})

# Cap all columns at 30 characters
xlsxturbo.df_to_xlsx(df, "capped.xlsx", column_widths={'_all': 30})

# Mix specific widths with global cap (specific overrides '_all')
xlsxturbo.df_to_xlsx(df, "mixed.xlsx", column_widths={0: 15, '_all': 30})

# Autofit with cap: fit content, but never exceed 25 characters
xlsxturbo.df_to_xlsx(df, "fitted.xlsx", autofit=True, column_widths={'_all': 25})
```

When `autofit=True` is combined with `column_widths` that names specific columns and has no `'_all'` key, the named columns get their explicit widths and every other column is autofitted to its content. Add `'_all'` back in to cap the autofitted columns instead of leaving them uncapped.

A header that carries a filter button, from a `table_style` or from `autofilter=True`, is
fitted with room for the button beside its text. The cap still applies.

With `autofit=True` and `'_all'`, a short column is not made narrower than Excel's default
width of 8.43, unless the cap itself is lower. `autofit=True` alone has no such minimum.

`'_all'` also covers the columns added by `formula_columns`. With `autofit=True` they are
fitted to their header, because the results of the formulas are not known until Excel
calculates them.

## Merged Cells

Merge cell ranges to create headers, titles, or grouped labels:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'product': ['Widget A', 'Widget B'],
    'sales': [1500, 2300],
    'revenue': [7500, 11500]
})

# Merge cells for a title above the data
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    header=True,
    startrow=2,
    merged_ranges=[
        # Simple merge with text (auto-centered)
        ('A1:C1', 'Q4 Sales Report'),
        # Merge with custom formatting
        ('A2:C2', 'Regional Data', {
            'bold': True,
            'bg_color': '#4F81BD',
            'font_color': 'white'
        })
    ]
)
```

**Merged range format:**
- Tuple of `(range, text)` or `(range, text, format_dict)`
- Range uses Excel notation: `'A1:D1'`, `'B3:B10'`, etc.
- Format options are the same set `header_format` takes -- the font keys (bold, italic,
  underline, font_color, font_size, font_name) **and** the cell keys (bg_color, border and
  the four per-side border keys, border_color, align_horizontal, align_vertical, wrap_text,
  quote_prefix), and every key in [More Format Keys](#more-format-keys). Only
  `num_format` is out of scope; that one is accepted by `column_formats` and the nested
  `format` keys.

**Notes:**
- Merged cells are applied after data is written, so plan row positions accordingly
- With `header=True`, the header goes at Excel row `startrow + 1` and the first record goes at `startrow + 2`
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)

## Rich Text

Multiple formats within a single cell:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'A': [1, 2, 3]})

xlsxturbo.df_to_xlsx(df, "rich.xlsx",
    rich_text={
        'D1': [
            ('Important: ', {'bold': True, 'font_color': 'red'}),
            'Please review ',
            ('all', {'italic': True}),
            ' values'
        ],
        'D2': [
            ('Status: ', {'bold': True}),
            ('OK', {'font_color': 'green', 'bold': True})
        ]
    }
)
```

**Segment format:**
- Formatted: `('text', {'bold': True, 'font_color': 'blue'})`
- Plain: `'plain text'` (no formatting)

**Available format options:**
- `bold` (bool)
- `italic` (bool)
- `underline` (bool, or `'single'`, `'double'`, `'single_accounting'`, `'double_accounting'`)
- `font_color` (str): '#RRGGBB' or named color
- `font_size` (float)
- `font_name` (str)
- `strikethrough` (bool)
- `font_script` (str): `'superscript'` or `'subscript'`

Any other key, such as `bg_color`, raises a `ConfigurationError` that lists the valid ones.

**Notes:**
- Rich text writes to the specified cell position (overwrites existing content)
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode
