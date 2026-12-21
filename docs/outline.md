# Grouping rows and columns

`row_groups` and `column_groups` make Excel outline groups: the brackets left of the row
numbers and above the column letters, with a button that hides and shows the rows or
columns of a group. It is what Excel's Data > Group makes. A group is written as an
Excel range, and a group inside another is nested one level deeper.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Item': ['North total', 'Apples', 'Pears', 'South total', 'Apples', 'Pears'],
    'Volume': [30, 10, 20, 50, 20, 30],
})

xlsxturbo.df_to_xlsx(df, "regions.xlsx",
    row_groups=['3:4', {'rows': '6:7', 'collapsed': True}],
    sheet_view={'summary_rows_below': False},  # the buttons sit on the total rows above
)
```

Here rows 3:4 and 6:7 are the items of the two regions. The second group opens
collapsed: its rows are hidden, and its button shows `+`.

## Groups

Each item of the list is one group:

| Item | Meaning |
|---|---|
| `'5:20'` | Rows 5 to 20, open |
| `'5'` | Row 5 alone |
| `{'rows': '5:20', 'collapsed': True}` | Rows 5 to 20, hidden when the workbook opens |
| `'C:E'`, `'C'`, `{'columns': 'C:E', 'collapsed': True}` | The same for `column_groups` |

Rows are Excel's row numbers on the sheet, counted from 1, and columns are its letters.
They do not move with `startrow`: with `startrow=2` the header is on row 3, and a group
`'4:9'` still covers rows 4 to 9. A group may cover rows past the end of the data.

The groups follow Excel's rules, and a list that breaks one raises `ConfigurationError`
before anything is written:

- A group lies wholly inside another (it is nested one level deeper) or wholly apart from
  it. Groups that partly overlap, or a group listed twice, are refused.
- Groups can be nested at most seven deep.
- Two groups of the same depth may not touch, as `'3:6'` and `'7:9'` would: Excel would
  show them as one group. Leave room for a summary row or column between them.
- A collapsed column group cannot end on Excel's last column, XFD: Excel's outline
  buttons would not show that column again. A collapsed row group may end on the last
  row. With the button below, no row is left to hold it, so the level buttons `1` and
  `2` beside the column letters open the group.

```python
xlsxturbo.df_to_xlsx(df, "bad.xlsx", row_groups=['2:4', '5:7'])
# ConfigurationError: row_groups[0] ('2:4') and row_groups[1] ('5:7') touch at the same level, so Excel would show them as one group; leave a row between them
```

## Where the buttons go

By default the button of a row group is on the row below the group and the button of a
column group on the column to its right, as when a total row follows its items. Two
`sheet_view` keys move them, for the whole sheet:

| Key | Effect |
|---|---|
| `summary_rows_below` | `False` puts the button of every row group on the row above it |
| `summary_columns_right` | `False` puts the button of every column group on the column left of it |

These are Excel's Data > Outline settings, "Summary rows below detail" and "Summary
columns to right of detail".

## Several sheets and frames

`dfs_to_xlsx` takes both options as keyword arguments, which apply to every sheet, and in
the options dict of a sheet. The groups describe the whole sheet, so when several entries
write to one sheet only the first may set them. An empty list switches a workbook-wide
value off for a sheet.

## Constant memory mode

Both options work with `constant_memory=True`. xlsxturbo groups the rows before it writes
any data, because a row cannot change after constant memory mode has written it to disk.

## Not covered

- Excel's automatic outline (Data > Group > Auto Outline), which groups rows by the
  formulas in them. Here the groups are given explicitly.
- Subtotals (Data > Subtotal), which insert total rows and group them in one step. Write the
  total rows as data, with `formula_columns` or `cells`, and group the rows between them.
- Hiding a row or column outside a group, and Excel's default row height.
