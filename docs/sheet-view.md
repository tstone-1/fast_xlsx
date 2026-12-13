# Sheet view

`sheet_view` decides how a sheet looks when the workbook is opened: the zoom, the
gridlines, the reading direction, the view mode, the selected cells and the scroll
position. It also decides which sheets are hidden, which one opens first and which tabs
are selected. It is a dict, and every key is optional; a key left out keeps Excel's
default.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Region': ['East', 'West', 'East', 'West'] * 25,
    'Volume': [0, 12, 7, 0] * 25,
})

xlsxturbo.df_to_xlsx(df, "report.xlsx", sheet_name="Data",
    sheet_view={
        'zoom': 120,
        'show_gridlines': False,
        'show_zeros': False,      # cells holding 0 show empty
        'selection': 'B2',
        'hidden_rows': ['3', '5:7'],
        'hidden_columns': ['A'],
        'default_row_height': 18,
        'hide_unused_rows': True,
    },
)
```

## Keys

| Key | Value |
|---|---|
| `zoom` | Zoom in percent, 10 to 400; Excel's default is 100 |
| `show_gridlines` | `False` hides the cell gridlines on screen (the default is `True`) |
| `right_to_left` | `True` puts column A on the right, for right-to-left languages |
| `view` | `'normal'` (Excel's default), `'page_layout'` or `'page_break_preview'` |
| `show_zeros` | `False` shows cells that hold 0 as empty (the default is `True`) |
| `selection` | The selected cells, `'B2'` or `'B2:D5'`; the first cell of a range is the active cell |
| `top_left_cell` | The first cell shown at the top left of the window, such as `'C10'` |
| `freeze_panes_top_left_cell` | The first cell shown in the scrolling area of frozen panes; needs `freeze_panes` (below) |
| `hidden` | `True` hides the sheet; `'very_hidden'` hides it so that Excel's Unhide dialog does not list it either |
| `active` | `True` makes this the sheet shown when the workbook opens |
| `selected` | `True` selects the sheet's tab together with the active sheet's |
| `first_tab` | `True` makes this the leftmost tab shown in the tab bar |
| `summary_rows_below` | `False` puts the button of a row group on the row above it (see [Grouping rows and columns](outline.md#where-the-buttons-go)) |
| `summary_columns_right` | `False` puts the button of a column group on the column left of it |
| `hidden_rows` | Row numbers or ranges as strings, such as `['2', '5:10']` |
| `hidden_columns` | Column letters or ranges, such as `['B', 'D:F']` |
| `default_row_height` | Height in points from 0.75 to 409.5, rounded to the nearest pixel (0.75 points) |
| `hide_unused_rows` | `True` hides unused rows across the sheet |

Cells are plain Excel references such as `'B2'` or `'B2:D5'`, in upper or lower case.
`selection`, `top_left_cell` and `freeze_panes_top_left_cell` are stricter than `cells` and
`merged_ranges`: they refuse `$` signs (`'$B$2'`), a sheet name (`'Sheet1!B2'`), a whole
column or row (`'B:B'`, `'2:2'`), a row number with a leading zero (`'A01'`) and spaces
(`' B2 '`, `'B2 : D5'`). Enum strings are lowercase as written here. `show_gridlines` only changes the screen; printed gridlines are
`page_setup`'s `print_gridlines` (see [Printing](printing.md)). `zoom` does not scale the
printed page either: that is `page_setup`'s `scale`.

## Row height and visibility

The ranges use Excel labels, so `'1'` means the first worksheet row, including a header
if present. Ranges include both ends. Hiding keeps the data in the file and adds no
outline buttons. For buttons, use [outline groups](outline.md).

All four settings work with `constant_memory=True`. For a large blank area, prefer
`hide_unused_rows=True`. It uses one sheet setting, while `hidden_rows` stores a record
for each row. In normal mode, [`row_heights`](formatting.md) overrides the default
for individual rows and takes zero-based indexes.

## Excel warning indicators

If an identifier such as `"001"` is meant to stay text, pass `ignore_errors` directly
to the export function to suppress Excel's green triangle for that check. The cell
value and type stay the same. Formula errors still display their error values.

```python
import pandas as pd
import xlsxturbo

df = pd.DataFrame({'ID': ['001', '002'], 'Quantity': [12, 7]})
xlsxturbo.df_to_xlsx(df, "orders.xlsx", ignore_errors={'A2:A3': 'number_stored_as_text'})
```

Map each cell or rectangular range to one of the following checks. Use worksheet
addresses, including any header rows and offsets. A cell can have only one rule.
Overlapping ranges raise `ConfigurationError`, even if the rules match.

| Rule | Warning to suppress |
|---|---|
| `number_stored_as_text` | A number stored as text |
| `formula_error` | A formula evaluates to an error |
| `formula_differs` | A formula differs from its neighbours |
| `formula_refers_to_empty_cells` | A formula refers to empty cells |
| `formula_omits_cells` | A formula leaves cells out of a range |
| `data_validation_error` | A table cell fails data validation |
| `two_digit_text_year` | A text date uses a two-digit year |
| `unlocked_cells_with_formula` | An unlocked cell contains a formula |
| `inconsistent_column_formula` | A formula differs from its table column's formula |

The mapping applies once per worksheet and works with `constant_memory=True`.
For `dfs_to_xlsx`, set it on the first entry for a sheet. An empty mapping on
that entry disables the workbook-wide default for that sheet.

## Frozen panes

`freeze_panes` is still its own keyword argument. `freeze_panes_top_left_cell` scrolls the
area below and right of the frozen panes, so the sheet opens with the header frozen and,
here, row 50 at the top of the scrolling area:

```python
xlsxturbo.df_to_xlsx(df, "scrolled.xlsx", freeze_panes=True,
    sheet_view={'freeze_panes_top_left_cell': 'A50'})
```

The cell must lie in the scrolling area: not above the first unfrozen row and not left of
the first unfrozen column. It may only scroll an axis that is frozen: with only rows frozen
(as `freeze_panes=True` does) its column must be A, and with only columns frozen its row
must be 1. Without frozen panes it is refused, because the writer would drop it; that
includes `freeze_panes=True` with `header=False` and `freeze_panes=(0, 0)`, which freeze
nothing.

```python
xlsxturbo.df_to_xlsx(df, "bad.xlsx", freeze_panes=True,
    sheet_view={'freeze_panes_top_left_cell': 'C50'})
# ConfigurationError: sheet 'Sheet1': sheet_view: 'freeze_panes_top_left_cell' 'C50' scrolls the columns, but freeze_panes freezes no column on this sheet
```

`top_left_cell` is the first cell of the whole window instead, for a sheet without frozen
panes; beside panes that are really frozen it is refused, and `freeze_panes_top_left_cell`
is the key to use. A `selection` beside frozen panes must lie in the scrolling area too,
since the writer puts the selection into the scrolling pane only: the selected cells may be
neither above the first unfrozen row nor left of the first unfrozen column.

```python
xlsxturbo.df_to_xlsx(df, "bad.xlsx", freeze_panes=True, sheet_view={'selection': 'A1'})
# ConfigurationError: sheet 'Sheet1': sheet_view: 'selection' 'A1' reaches into the frozen panes
```

Excel shows no frozen panes in page layout view, so `view: 'page_layout'` on a sheet whose
`freeze_panes` freezes panes is refused:

```python
xlsxturbo.df_to_xlsx(df, "bad.xlsx", freeze_panes=True, sheet_view={'view': 'page_layout'})
# ConfigurationError: sheet 'Sheet1': sheet_view: 'view' is 'page_layout' and freeze_panes freezes panes
```

Frozen panes in page break preview are fine.

## Hidden, active and selected sheets

The four sheet state keys concern the whole workbook, so they are checked across every
sheet of the call before anything is written. The rules:

- One sheet is active: the sheet with `active: True`, or the first sheet when none sets it.
  Two sheets with `active: True` are refused, and so are two with `first_tab: True`.
- The active sheet cannot be hidden. To hide the first sheet, make another sheet active.
  This also keeps at least one sheet visible.
- A hidden sheet cannot be `active`, `selected` or the `first_tab`.
- `False` is the default for `hidden`, `active`, `selected` and `first_tab` and asks for
  nothing, but it is refused where it cannot be true: `active: False` on the sheet that is
  active anyway, `selected: False` on the active sheet (Excel always selects it), and
  `first_tab: False` on the first sheet when no other sheet sets `first_tab`.

A breach raises `WorkbookValidationError`, except a hidden sheet that is also active,
selected or the first tab in its own dict, which raises `ConfigurationError` as any other
contradiction within one option does.

```python
lookup = pd.DataFrame({'Code': ['E', 'W'], 'Region': ['East', 'West']})

xlsxturbo.dfs_to_xlsx(
    [
        (lookup, "Lookup", {"sheet_view": {"hidden": True}}),
        (df, "Data", {"sheet_view": {"active": True}}),
    ],
    "hidden_lookup.xlsx",
)
```

Without `active` on `Data`, the hidden `Lookup` would be the active sheet:

```python
xlsxturbo.dfs_to_xlsx([(lookup, "Lookup", {"sheet_view": {"hidden": True}}), (df, "Data")], "bad.xlsx")
# WorkbookValidationError: sheet_view: sheet 'Lookup' is hidden, and with no sheet set active=True
```

`df_to_xlsx` writes one sheet, which is always the active one, so `hidden` is refused
there.

## Several sheets

On `dfs_to_xlsx`, the keyword is the default for every sheet of the call, and a per-sheet
dict replaces it for that sheet. `{}` turns it off for one sheet; `None` keeps the default.
A sheet that `pivot_tables` creates for a pivot table does not get it.

```python
xlsxturbo.dfs_to_xlsx(
    [
        (df, "Data", {"sheet_view": {"zoom": 150, "active": True}}),
        (lookup, "Lookup"),                       # takes the keyword
        (lookup, "Notes", {"sheet_view": {}}),    # no sheet view at all
    ],
    "workbook.xlsx",
    sheet_view={"show_gridlines": False},
)
```

The keyword reaches every sheet, so a sheet state key in it applies to all of them:
`sheet_view={'active': True}` with two sheets makes both active and is refused, and
`sheet_view={'hidden': True}` hides the first sheet too. Set those keys per sheet.

`sheet_view` describes the whole sheet, so on a sheet that holds
[several frames](multi-sheet-workbooks.md#several-frames-on-one-sheet) the first entry for
the sheet sets it, and a later entry that sets one is refused.

It also works with [`constant_memory=True`](constant-memory.md): the writer stores the
settings and writes them after the rows.

## Not covered

`sheet_view` has no zoom-to-fit key: the writer's `set_zoom_to_fit()` only affects chart
sheets, and xlsxturbo writes none. The default row height and hiding the unused rows
belong to the rows and columns options; `tab_color`, `freeze_panes` and `autofilter` stay
the keyword arguments they are.
