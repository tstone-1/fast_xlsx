# Formulas and defined names

xlsxturbo writes formulas and Excel calculates them when the file opens. You can
reference a cell that will be written later, including a cell on another sheet.

## Formula Columns

Add calculated columns to your Excel output. Formulas are written after data columns and use `{row}` as a placeholder for the row number:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'price': [100, 200, 150],
    'quantity': [5, 3, 8],
    'tax_rate': [0.1, 0.1, 0.2]
})

xlsxturbo.df_to_xlsx(df, "sales.xlsx",
    autofit=True,
    formula_columns={
        'Subtotal': '=A{row}*B{row}',      # price * quantity
        'Tax': '=D{row}*C{row}',            # subtotal * tax_rate
        'Total': '=D{row}+E{row}'           # subtotal + tax
    }
)
```

Formula columns appear after data columns (A=price, B=quantity, C=tax_rate, D=Subtotal, E=Tax, F=Total).

**Notes:**
- `{row}` is replaced with the Excel row number (1-based, starting at 2 for data rows when header=True)
- Each formula carries 0 as its cached result, and the workbook asks Excel to recalculate
  everything when it opens, so Excel shows the real values. A program that reads cached
  values instead of calculating, such as pandas or openpyxl with `data_only=True`, reads 0
  for every formula cell, including formulas that give text, `TRUE`/`FALSE` or an error.
- Formula columns inherit header formatting if specified
- Column order is preserved (first formula = first new column)
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Combined with `table_style`, formula columns sit **outside** the Excel table: the table
  covers the DataFrame columns only, so formula columns get no banded fill and no autofilter
  dropdown. `column_widths` and `autofit` still size them like any other column. Add the
  calculated column to the DataFrame instead if you need it inside the table.

## Array formulas

Use `array_formulas` when one formula calculates a block of results. Give the
output range for a fixed array. For a dynamic array, give the top-left cell and
set `dynamic=True` so Excel can expand the result into neighbouring cells.

```python
import pandas as pd
import xlsxturbo

df = pd.DataFrame({'Price': [10, 15, 10], 'Quantity': [2, 4, 3]})
xlsxturbo.df_to_xlsx(df, "arrays.xlsx", array_formulas={
    'D2:D4': '=A2:A4*B2:B4',
    'F2': {'formula': '=UNIQUE(A2:A4)', 'dynamic': True},
})
```

D2:D4 calculates 20, 60 and 30. In Excel versions with dynamic arrays, F2
and F3 show the distinct prices 10 and 15. Leave room for the result to grow.
Only the declared cells are checked for conflicts. Excel can show `#SPILL!`
if other data blocks the result.

- Start with `=` and omit the outer braces Excel displays around fixed array
  formulas. Array constants such as `{1,2}` inside a formula are allowed.
  Use English function names and commas. Use actual row numbers throughout.
- A plain string uses the writer's automatic detection of dynamic functions.
  Set `dynamic=True` to force dynamic calculation for ordinary expressions too.
  You can supply an initial output range for a dynamic formula.
- Addresses are worksheet coordinates, independent of `startrow`. Keep output
  cells clear of DataFrames, calculated columns, table totals, pivot anchors,
  other array formulas and cell writes. Adjacent ranges are allowed.
- xlsxturbo limits declared array outputs to 1,048,576 cells per sheet. Each
  declared cell takes space in memory and stores a zero until Excel calculates
  the workbook. A single spill anchor counts as one cell.
- Both DataFrame exporters accept this option. With `constant_memory=True`,
  the exporter skips it and emits a `RuntimeWarning`.

## Defined Names

Create workbook-level named ranges that can be referenced in formulas:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'product': ['Widget A', 'Widget B', 'Widget C'],
    'price': [19.99, 29.99, 39.99],
    'quantity': [100, 75, 50]
})

# Define named ranges for use in formulas or external references
xlsxturbo.df_to_xlsx(df, "report.xlsx",
    defined_names={
        "PriceRange": "=Sheet1!$B$2:$B$4",
        "AllData": "=Sheet1!$A$1:$C$4"
    }
)

# Works with multi-sheet workbooks too
df1 = pd.DataFrame({'x': [1, 2, 3]})
df2 = pd.DataFrame({'y': [4, 5, 6]})
xlsxturbo.dfs_to_xlsx([
    (df1, "Data"),
    (df2, "Summary")
], "multi.xlsx",
    defined_names={
        "DataRange": "=Data!$A$1:$A$4",
        "SummaryRange": "=Summary!$A$1:$A$4"
    }
)
```

**Notes:**
- Defined names are workbook-level (not per-sheet)
- References must use Excel notation with sheet name: `=Sheet1!$A$1:$D$100`
- Works with both `df_to_xlsx` and `dfs_to_xlsx`
