# Individual cells

These options address specific cells by reference (`"B7"`) rather than by column, and
they are applied after the DataFrame is written -- so a `cells` entry can deliberately
overwrite a value that came from the data.

## Arbitrary Cell Writes

Write values to specific cells, optionally overwriting DataFrame data:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'product': ['Widget A', 'Widget B'],
    'price': [19.99, 29.99]
})

# Write simple values to specific cells
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    cells={
        'D1': 'Notes',          # String
        'D2': 'Reviewed',       # String
        'D3': 42,               # Number
        'E1': True              # Boolean
    }
)

# Write with number formatting (e.g., force text format for long numbers)
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    cells={
        'C5': 'Total',
        'C6': {'value': '000123456789', 'num_format': '@'},  # Text format
        'C7': {'value': 0.15, 'num_format': '0.00%'}         # Percentage
    }
)

# Overwrite DataFrame cells (cells are written after data)
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    cells={
        'A2': 'OVERRIDE',  # Replaces 'Widget A' in the output
    }
)
```

**Cell value format:**
- Simple: `{'A1': 'text'}`, `{'B2': 42}`, `{'C3': True}`
- With formatting: `{'A1': {'value': '...', 'num_format': '@'}}`
- Additional format options: `align_horizontal`, `align_vertical`, `wrap_text`
- `font_name` selects a font family, for example `'Arial'`.
- `quote_prefix=True` sets Excel's quote marker without inserting an apostrophe into
  the stored value. To keep leading zeros, pass a string value; use `num_format='@'`
  for text formatting. The marker itself does not convert numbers to strings.

**Notes:**
- Cells are written after all DataFrame data, so they can overwrite existing values.
  A text override in a [table header](tables.md) also renames that table column.
- `None`, an empty string, and missing or non-finite values clear an existing cell,
  with or without a format dictionary
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode

For full styling, pass a `format` dictionary using the same keys as
[`column_formats`](formatting.md): fonts, fills, borders, alignment and number formats.
For example:

```python
xlsxturbo.df_to_xlsx(df, "report.xlsx", cells={
    "D1": {"value": "Summary", "format": {
        "bold": True, "font_size": 14, "font_color": "#FFFFFF",
        "bg_color": "#336699", "border_bottom": "thick",
    }},
    "D2": {"value": "000123", "format": {
        "font_name": "Arial", "num_format": "@", "quote_prefix": True,
    }},
})
```

Existing shorthand fields (`num_format`, `font_name`, `quote_prefix`,
`align_horizontal`, `align_vertical`, `wrap_text`) override the corresponding
`format` fields when supplied with a non-`None` value, including explicit `False`.
An omitted or `None` format leaves the existing shorthand behavior unchanged.
The format dictionary is never modified, so it can be shared between cells.

### Format a cell without changing its value

Leave out `value` to keep what the cell holds, for example to mark the cells that a check
has flagged:

```python
import datetime
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'due': [datetime.date(2026, 1, 31), datetime.date(2026, 2, 28)],
    'amount': [1234.5, 99.0],
})
mark = {'format': {'bg_color': '#FFFF00'}}

xlsxturbo.df_to_xlsx(df, "checked.xlsx",
    column_formats={'amount': {'num_format': '#,##0.00'}},
    formula_columns={'double': '=B{row}*2'},
    cells={'A2': mark, 'B2': mark, 'C2': mark, 'B1': {'format': {'italic': True}}},
)
```

- The given keys go on top of the format the cell already has, from `column_formats`,
  `header_format`, `header_formats`, the date default or an earlier `cells` entry: `B2`
  keeps `#,##0.00`, and `A2` stays a readable date. `False` switches an inherited key off,
  and `None` keeps it.
- It works on data cells, header cells and formula columns, also those of another DataFrame
  on the same sheet. An empty cell stays empty and gets the format.
- `'value': None` is different: it clears the cell.
- At least one format key that is not `None` is needed, or `ConfigurationError` is raised.
- A cell that `hyperlinks`, `rich_text`, `checkboxes`, `merged_ranges` or `array_formulas`
  writes is refused, and so is the total row of a table. Give the format in that option.

## Hyperlinks

Add clickable links to cells:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'company': ['Anthropic', 'Google', 'Microsoft'],
    'product': ['Claude', 'Gemini', 'Copilot'],
})

# Add hyperlinks to a new column (C) after the data columns (A, B with header)
xlsxturbo.df_to_xlsx(df, "companies.xlsx",
    autofit=True,
    hyperlinks=[
        # Header for the links column
        ('C1', 'https://example.com', 'Website'),
        # Links with company names as display text
        ('C2', 'https://anthropic.com', 'anthropic.com'),
        ('C3', 'https://google.com', 'google.com'),
        ('C4', 'https://microsoft.com', 'microsoft.com'),
    ]
)
```

**Hyperlink format:**
- Tuple of `(cell, url)` or `(cell, url, display_text)`
- Or a dict, for the options a tuple cannot carry: `{'cell': 'C2', 'url': '...', 'text': '...', 'tip': '...', 'format': {...}}`. Tuples and dicts can be mixed in one list
- Cell uses Excel notation: `'A1'`, `'B5'`, etc.
- Display text is optional; if omitted, the URL is shown (a `mailto:` or `internal:` link shows the part after the prefix)

**URL kinds:** `https://...` and `http://...`, `ftp://...`, `mailto:name@example.com`, `file:///C:/path/report.xlsx` (or a relative `file://` path), and `internal:Sheet2!A1` for a place in the same workbook.

**Dict keys:**
- `cell` (str, required) and `url` (str, required). A dict without either raises `TypeError` (`ConfigurationTypeError`), like an entry of the wrong type; an unknown key or a bad value in a complete dict raises `ValueError` (`ConfigurationError`)
- `text` (str): Text shown in the cell
- `tip` (str): Screen tip shown on hover, at most 255 characters
- `format` (dict): The cell's format, with the keys of [Column Formatting](formatting.md#column-formatting). It replaces the default blue, underlined hyperlink style, so give `font_color` and `underline` if the link should still look like one

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'item': ['Report', 'Contact']})

xlsxturbo.df_to_xlsx(df, "links.xlsx",
    hyperlinks=[
        ('B2', 'https://example.com/report', 'Open report'),
        {'cell': 'B3', 'url': 'mailto:team@example.com', 'tip': 'Write to the team'},
        {'cell': 'B4', 'url': 'internal:Sheet1!A1', 'text': 'Back to top',
         'format': {'bold': True, 'font_color': '#0563C1', 'underline': True}},
    ]
)
```

**Notes:**
- Hyperlinks write to the specified cell position (overwrites existing content)
- To add a "links column", target cells beyond your DataFrame columns (as shown above)
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode

## Comments/Notes

Add cell annotations (hover to view):

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'product': ['Widget A', 'Widget B'],
    'price': [19.99, 29.99]
})

xlsxturbo.df_to_xlsx(df, "report.xlsx",
    comments={
        # Simple text comment
        'A1': 'This column contains product names',
        # Comment with author
        'B1': {'text': 'Prices in USD', 'author': 'Finance Team'}
    }
)
```

**Comment format:**
- Simple: `{'A1': 'Note text'}`
- With author: `{'A1': {'text': 'Note text', 'author': 'Name'}}`

**Dict keys:**
- `text` (str, required): The note text
- `author` (str): Author name
- `show_author_prefix` (bool): With an author, the note text starts with the author's name in bold; `False` leaves it out (default `True`)
- `visible` (bool): Show the note all the time instead of only on hover
- `width`, `height` (int pixels, 1 to 100,000): Note size (default 128 x 74)
- `font_name` (str): Note font (default Tahoma)
- `font_size` (float): Note font size in points (default 8)
- `bg_color` (str): Note background, hex `#RRGGBB` or named (default `#FFFFE1`)
- `alt_text` (str, at most 255 characters): Alternative text for accessibility

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'product': ['Widget A'], 'price': [19.99]})

xlsxturbo.df_to_xlsx(df, "review.xlsx",
    comments={
        'B2': {
            'text': 'Check against the new price list',
            'author': 'Finance Team',
            'show_author_prefix': False,
            'visible': True,
            'width': 220,
            'height': 60,
            'font_name': 'Calibri',
            'font_size': 10,
            'bg_color': '#FFF2CC',
        },
    }
)
```

**Notes:**
- Comments appear as small red triangles in the cell corner
- Hover over the cell to see the comment
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode

## Checkboxes

Add interactive checkboxes to cells (Excel for Microsoft 365, Sept 2024+). Renders as `TRUE` or `FALSE` that can be toggled in Excel:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Task': ['Write docs', 'Run tests', 'Ship release']})

xlsxturbo.df_to_xlsx(df, "checklist.xlsx",
    checkboxes={
        # Bare bool - simplest form
        'B2': True,
        'B3': False,
        'B4': False,
        # Dict form with cell format
        'C2': {'checked': True, 'format': {'bg_color': '#C6EFCE', 'bold': True}},
    }
)
```

**Checkbox format:**
- Simple: `{'A1': True}` or `{'A1': False}`
- With format: `{'A1': {'checked': True, 'format': {...}}}`

**Available options (dict form):**
- `checked` (bool, required): Initial state
- `format` (dict): Optional cell format. Accepts the same keys as [Column Formatting](formatting.md#column-formatting) (bg_color, font_color, border, bold, etc.)

**Notes:**
- Checkboxes are written AFTER DataFrame data — use cell refs that don't collide with data rows
- Requires Excel for Microsoft 365 (Sept 2024 or later); older versions will display the underlying boolean value instead
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode
