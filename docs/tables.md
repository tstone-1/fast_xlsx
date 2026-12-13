# Excel tables

An Excel table gives the written range a name, an autofilter, banded rows, and one of
61 built-in styles. It is the cheapest way to make an export look deliberate.

If you want the filter buttons and nothing else, `autofilter=True` adds them to a plain
range: see [Filter buttons without a table](dataframe-export.md#filter-buttons-without-a-table).

## Excel Tables with Styling

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Product': ['Widget A', 'Widget B', 'Widget C'],
    'Price': [19.99, 29.99, 39.99],
    'Quantity': [100, 75, 50],
})

# Create a styled Excel table with autofilter, banded rows, and auto-fit columns
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    table_style="Medium9",   # Excel's default table style
    autofit=True,            # Fit column widths to content
    freeze_panes=True        # Freeze header row for scrolling
)

# Available styles: Light1-Light21, Medium1-Medium28, Dark1-Dark11
xlsxturbo.df_to_xlsx(df, "dark_table.xlsx", table_style="Dark1", autofit=True)
```

A text write to a table header changes both the visible cell and the table column
name, including when a later frame on the same sheet supplies it. The final header
must be nonempty text and unique within the table. A blank, numeric or checkbox
header, or a merge across the header, raises `ConfigurationError`. Body cells
can still hold values of any supported type.

## Named Excel Tables

Set custom names for Excel tables:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Product': ['A', 'B'], 'Price': [10, 20]})

# Name the Excel table
xlsxturbo.df_to_xlsx(df, "report.xlsx", 
    table_style="Medium2", 
    table_name="ProductPrices"
)

# Invalid characters are auto-sanitized, digits get underscore prefix
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    table_style="Medium2",
    table_name="2024 Sales Data!"  # Becomes "_2024_Sales_Data_"
)

# A name that would collide with a cell address gets the same prefix
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    table_style="Medium2",
    table_name="Q1"  # Becomes "_Q1"
)
```

### Name sanitization rules

The name you pass is adjusted to something Excel accepts. In order:

| Input | Result | Rule |
|-------|--------|------|
| `"Verka\u0308ufe"` | `"Verkäufe"` | The name is normalised to NFC first |
| `"Sales Q1!"` | `"Sales_Q1_"` | Anything that is not a letter, digit or `_` becomes `_` |
| `"2024Sales"` | `"_2024Sales"` | A leading digit gains a `_` prefix |
| `"Q1"`, `"A1"`, `"XFD1048576"` | `"_Q1"`, `"_A1"`, `"_XFD1048576"` | Excel reserves names that address a cell |
| `"R"`, `"C"`, `"R1C1"` | `"_R"`, `"_C"`, `"_R1C1"` | Excel reserves the R1C1 forms and the selection shortcuts `R`/`C` |
| `"R2D2"`, `"C3PO"`, `"R1_total"` | `"_R2D2"`, `"_C3PO"`, `"_R1_total"` | Excel ignores whatever follows a complete R1C1 reference |
| `"TRUE"`, `"false"` | `"_TRUE"`, `"_false"` | Excel reserves its logical constants, in any case |
| a name over 255 UTF-16 units | longest prefix fitting 255 units | a character outside the basic multilingual plane uses two units |

The truncated name is checked again for a cell reference and gains a leading
underscore if needed, within the same 255-unit limit.

The cell-reference rule is bounded by the actual grid, which ends at
`XFD1048576`. `"AAAA1"` and `"A1048577"` address no cell, so Excel takes them as
ordinary names and they pass through unchanged. A zero-padded row counts by the
row it parses to: `"A01"` is treated as a reference (Excel offers to repair a
workbook with a table of that name, exactly as for `"Q1"`), while `"A0"` — row
zero — addresses nothing and passes through.

Excel stops reading an R1C1 form once it has the index and ignores the rest, so
`"R2D2"` is the reference `R2` with `D2` trailing and gets the prefix. Only the
leading index has to exist, which is why `"R1C16385"` is prefixed even though
that column is past the grid. A name that never reaches an index is not a
reference at all: `"RCx"` and `"Rate1"` pass through unchanged.

Normalisation happens before the character rule, and it matters because a
combining mark is not a letter. Without it, `"Verkäufe"` typed as `"Verka"` plus
`U+0308 COMBINING DIAERESIS` — which is what a lot of text on macOS looks like —
would arrive as `"Verka_ufe"`. Composing first repairs every mark that has a
precomposed form. It is NFC and not NFKC, so compatibility characters stay
distinct: `"Ａ1"` (fullwidth A) is not folded to `"A1"` and does not become
`"_A1"`.

Marks with **no** composed form are still replaced, and Excel would have
accepted them: `"ไม่"` becomes `"ไม_"` (Thai tone mark `U+0E48`) and `"हिन्दी"`
becomes `"हिन_दी"` (Hindi virama `U+094D`). If you need those names exactly,
pass a spelling that survives the character rule.

Workbook-level `defined_names` are **not** sanitized — a reference-shaped key
there raises `ConfigurationError` instead, because silently renaming a defined
name would leave the formulas that use it pointing at a name the workbook no
longer defines.

### A table name may not equal a defined name

Excel requires the two kinds of name to be unique against each other, not only
within their own kind, and repairs a workbook that carries both. The name is
compared after sanitization and ignoring case, and a sheet-scoped defined name
collides just as a global one does:

```python
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    table_style="Medium2",
    table_name="Sales",
    defined_names={"Sheet1!Sales": "=Sheet1!$A$1:$A$4"},
)
# WorkbookValidationError: defined_names['Sheet1!Sales'] collides with the
# table name 'Sales' on sheet 'Sheet1'.
```

The check runs before anything is written, so the output file is left alone.
A sheet that creates no table — no `table_style`, or an empty DataFrame —
claims no name and cannot collide.

A sheet that asks for a `table_style` without a `table_name` still claims one:
the writer names such tables `Table1`, `Table2`, ... numbered over the
workbook's tables in sheet order, and those names take part in both checks.
So `defined_names={"Table1": ...}` collides with the first auto-named table,
and an explicit `table_name="Table2"` on one sheet collides with an auto-named
table on the second. The message says which name was generated and where, so a
name you never typed is not a mystery.

### Column names a table cannot carry

A table takes its column names from the header row, and Excel allows at most 255
characters in a table column name. A longer column name is refused with `table_style`:

```python
df = pd.DataFrame({"x" * 256: [1, 2]})
xlsxturbo.df_to_xlsx(df, "report.xlsx", table_style="Medium2")
# ConfigurationError: sheet 'Sheet1': column "xxx...xxx" cannot be the header of a
# table: it is 256 characters long and Excel allows 255. Rename the column, or leave
# out table_style for this sheet.
```

Tabs, carriage returns, other control characters and text of the form `_x000D_` are
written into the table as Excel writes them. Up to 1.13.2 they were refused here too.

The same column name is written as it is on a sheet without a table.

## Total row, banding and filter buttons

`table_options` sets up the table that `table_style` writes: a total row below the data,
the banding, the highlighted first and last column, the filter buttons and the alt text.
Every key is optional, and a key left out keeps Excel's default.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Product': ['Widget A', 'Widget B', 'Widget C'],
    'Q1': [100, 75, 50],
    'Q2': [120, 80, 40],
})

xlsxturbo.df_to_xlsx(df, "report.xlsx",
    table_style="Medium9",
    table_options={
        "total_row": True,
        "columns": {
            "Product": {"total_label": "Total"},
            "Q*": {"total_function": "sum"},   # a pattern, as in column_formats
        },
        "banded_columns": True,
    },
)
```

| Key | Type | Default | Effect |
|-----|------|---------|--------|
| `total_row` | bool | `False` | A total row below the data, inside the table |
| `columns` | dict | not set | Column name or pattern mapped to `{"total_function": ...}` or `{"total_label": ...}`; needs `total_row` |
| `banded_rows` | bool | `True` | Alternate row shading |
| `banded_columns` | bool | `False` | Alternate column shading |
| `first_column` | bool | `False` | Highlight the first column |
| `last_column` | bool | `False` | Highlight the last column |
| `autofilter` | bool | `True` | Filter buttons in the header row |
| `alt_text` | str | not set | Alternative text for screen readers, at most 255 characters |
| `alt_text_title` | str | not set | Title of the alternative text, at most 255 characters |

A text (`alt_text`, `alt_text_title`, `total_label`) holds at most 255 characters; a
character outside the Basic Multilingual Plane, such as an emoji, counts as two, as Excel
counts it. An empty string writes nothing and is refused: leave the key out instead.

The keys of `columns` are matched against the frame's column names as `column_formats`
matches them: an exact name, or `'prefix*'`, `'*suffix'` and `'*contains*'`. The first
key that matches a column decides it, and a key that matches no column is refused.
Formula columns from `formula_columns` sit beside the table, not in it, so they take no
total.

`total_function` is one of `'average'`, `'count'`, `'count_nums'`, `'max'`, `'min'`,
`'std_dev'`, `'sum'` and `'var'`, which Excel writes as `SUBTOTAL` formulas that skip
rows hidden by the filter, or a formula of your own starting with `=`. `total_label`
puts text in the total row instead; one column takes one of the two. In a formula of your
own, an `@` is refused outside a string and a quoted sheet name (`'my@sheet'!A1` is
taken); for an `@` in a column name write `'@`, as below.

```python
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    table_style="Medium9",
    table_options={
        "total_row": True,
        "columns": {"Q1": {"total_function": "=SUM([Q1])/COUNT([Q1])"}},
    },
)
```

A total is a formula, and the file carries 0 as its cached result. Excel calculates it
when it opens the workbook; a program that reads the cached values instead, such as
`pandas.read_excel` or openpyxl with `data_only=True`, sees 0.

A `'sum'`, `'average'`, `'max'` or `'min'` total is in the unit of its column, so its cell
takes the format the column's values carry: the date or datetime format the library gives
a date column, or the format from `column_formats`, so a sum of a currency column shows as
currency and the latest of a date column as a date. A `'count'`, `'count_nums'`,
`'std_dev'` or `'var'` total, a formula of your own and a label stay unformatted: a count
of dates is not a date. A column whose values mix numbers, dates and datetimes has no one
format, and its total stays unformatted too.

A named total such as `"sum"` works with a column name containing `@`.
In a **custom** formula, escape the `@` with an apostrophe to distinguish it
from the current-row operator:

```python
at = pd.DataFrame({"cost@site": [5, 7]})
xlsxturbo.df_to_xlsx(at, "report.xlsx",
    table_style="Medium9",
    table_options={
        "total_row": True,
        "columns": {"cost@site": {"total_function": "=SUBTOTAL(109,[cost'@site])"}},
    },
)
```

The total row is one more row of the sheet. The next frame on the same sheet has to start
below it, a cell write into it (`cells`, `merged_ranges`, `hyperlinks`, ...) is refused
because the table writes that row itself, and a pivot table built from the frame takes
the data rows above it. The `(rows, columns)` a call returns counts the header row and the
data rows, without `startrow` and without the total row, and the frame's columns with any
formula columns.

`table_options` needs a table. Without `table_style`, or with `header=False`, no table is
written and the option is refused rather than ignored:

```python
xlsxturbo.df_to_xlsx(df, "report.xlsx", table_options={"total_row": True})
# ConfigurationError: table_options sets up the Excel table of the frame, and table_style is not set
```

A frame with no data rows writes no table either; there `table_options` is still
validated, a `columns` key that matches no column included, and nothing is written, as
`table_style` writes nothing. With `constant_memory=True` both are skipped and
named in the `RuntimeWarning`. Each frame has its own table, so in `dfs_to_xlsx` every
entry takes its own `table_options`, and `'table_options': {}` in an entry's options
switches the workbook-wide one off for that entry, for example on a sheet without
`table_style`.

`autofilter=False` removes the filter buttons. The sheet-level `autofilter=True` still
cannot be combined with `table_style`, since a table has its own buttons. Without them,
an autofit capped by `column_widths={'_all': ...}` leaves out the room it otherwise adds
beside each header for the button.

A table without a header row is not offered: with `header=False` no table is written at
all, so a table option for it would be a second way to say the same thing.
