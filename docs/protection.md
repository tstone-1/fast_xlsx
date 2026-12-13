# Sheet protection

`protection` protects a sheet against changes, as Excel's **Review > Protect Sheet** does.
A protected sheet still opens and reads normally; what it stops is editing the locked
cells and the actions you do not allow.

!!! warning "Protection is not security"

    The password is stored as Excel's legacy 16-bit hash. Many passwords give the same hash,
    and tools that remove sheet protection are freely available, so anyone who has the file
    can unprotect the sheet. Use protection to prevent accidental edits and to show which
    cells are meant to be filled in, never to keep data secret or to stop a determined
    user. The data itself is stored unencrypted in the file.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Item': ['Pens', 'Paper', 'Ink'], 'Price': [1.2, 4.5, 12.0], 'Order': [0, 0, 0]})

xlsxturbo.df_to_xlsx(df, "order-form.xlsx",
    autofilter=True,
    column_formats={'Order': {'locked': False, 'bg_color': '#FFF2CC'}},
    protection={
        'password': 'change-me',
        'autofilter': True,   # the filter buttons keep working
    },
)
```

Here every cell is read-only except the `Order` column, whose format unlocks it, and users
may still filter. Sorting is left off: Excel does not sort locked cells, and `Item` and
`Price` stay locked (see [Tables, filters and pivot tables](#tables-filters-and-pivot-tables)).

## Switching it on

| Value | Meaning |
|---|---|
| `True` | Protect the sheet with Excel's defaults |
| a dict that sets at least one key | Protect the sheet with those settings |
| `False` or `{}` | Do not protect the sheet |
| `None`, or leaving it out | Not set: in a per-sheet dict, the workbook-wide value applies |

`{}` protects nothing because an empty dict sets nothing, as it does for `page_setup` and
`sheet_view`: in a per-sheet dict of `dfs_to_xlsx` it is the way to switch a workbook-wide
setting off for one sheet. `True` is therefore the way to protect a sheet with every
default. A key set to its default value still counts as set, so `{'sort': False}`
protects the sheet too.

## Keys

| Key | Value |
|---|---|
| `password` | The password Excel asks for to unprotect the sheet: 1 to 255 printable ASCII characters |
| `objects` | `True` lets users edit objects such as images and charts (default `False`) |
| `scenarios` | `True` lets users edit scenarios (default `False`) |
| `format_cells` | `True` lets users format cells (default `False`) |
| `format_columns` | `True` lets users format columns, widths included (default `False`) |
| `format_rows` | `True` lets users format rows, heights included (default `False`) |
| `insert_columns` | `True` lets users insert columns (default `False`) |
| `insert_rows` | `True` lets users insert rows (default `False`) |
| `insert_hyperlinks` | `True` lets users insert hyperlinks (default `False`) |
| `delete_columns` | `True` lets users delete columns (default `False`) |
| `delete_rows` | `True` lets users delete rows (default `False`) |
| `select_locked_cells` | `False` stops users from selecting locked cells (default `True`) |
| `select_unlocked_cells` | `False` stops users from selecting unlocked cells (default `True`) |
| `sort` | `True` lets users sort (default `False`) |
| `autofilter` | `True` lets users use the filter buttons already on the sheet (default `False`) |
| `pivot_tables` | `True` lets users use pivot tables (default `False`) |
| `unprotected_ranges` | Ranges users may edit even though they are locked; see below |

The permission keys follow the check boxes of Excel's Protect Sheet dialog and the option
names of XlsxWriter's `protect()`. `select_unlocked_cells=False` needs
`select_locked_cells=False` as well, since Excel cannot let users select locked cells but
not unlocked ones.

Use printable ASCII for passwords (letters, digits, spaces and punctuation).
The writer hashes UTF-8 bytes. Excel failed to unprotect a test sheet with
the same non-ASCII password used to protect it. An empty password is refused too; leave the key out to protect
without a password.

An error message never quotes the password, any character of it or its length, and the
repr of an [`ExportOptions`](export-options.md) bundle shows every password in `protection`
as `'***'`. The bundle itself keeps the real password and passes it on unchanged.

`True`, `False` and the permission keys also take a `numpy.bool_`, as the other bool
options do.

## Locked and hidden cells

Protection works together with the `locked` and `hidden` keys of the cell formats (see
[Formatting](formatting.md)):

- Every cell is **locked** by default, and a locked cell on a protected sheet cannot be
  changed. Set `locked: False` in `column_formats`, `header_format` or a cell's `format`
  for the cells users should fill in.
- A cell whose format sets **`hidden: True`** shows its value but not its formula in the
  formula bar while the sheet is protected.
- Neither key has any effect on a sheet that is not protected.

## Ranges users may edit

`unprotected_ranges` lists ranges users may edit on the protected sheet, as Excel's
**Allow Edit Ranges** dialog does. Each entry is a range string, or a dict with a `range`
and optionally a `name` and a `password`:

```python
xlsxturbo.df_to_xlsx(df, "ranges.xlsx",
    protection={
        'password': 'sheet-password',
        'unprotected_ranges': [
            'C2:C4',                                         # editable by anyone
            {'range': 'E1', 'name': 'Approval', 'password': 'approver'},
        ],
    },
)
```

A range with a password asks for that password before it can be edited. A range without a
name is titled `Range1`, `Range2` and so on by its position in the list. A name starts with
a letter or an underscore and holds only letters, digits, underscores and periods, like a
defined name, and is not a cell reference such as `'AB12'`; two ranges cannot have the same
name, compared without regard to case. The same password rules apply as for the sheet.

Ranges are plain Excel references such as `'B2'` or `'B2:D10'`, in upper or lower case,
like the cell keys of [`sheet_view`](sheet-view.md): no `$` signs, sheet name, whole column
or row, leading zero in a row number, or spaces.

## Tables, filters and pivot tables

A protected sheet keeps its table, filter buttons and charts. Without `autofilter: True`
the filter buttons of a table or of `autofilter=True` cannot be used; without `sort: True`
users cannot sort. Even with `sort: True`, Excel does not sort locked cells, so unlock the
data columns users should sort.

## Several sheets

Protection belongs to a sheet. `dfs_to_xlsx` takes it as a keyword for every sheet, and
each sheet's options dict can replace it, switch it off with `False` or `{}`, or protect
just that sheet:

```python
xlsxturbo.dfs_to_xlsx(
    [
        (df, "Summary", {'protection': True}),
        (df, "Inputs", {'protection': False}),
        (df, "Data"),
    ],
    "book.xlsx",
    protection={'password': 'change-me', 'autofilter': True},
)
```

On a sheet that holds several frames, protection describes the whole sheet: the first entry
for the sheet sets it, and a later entry that sets it is refused. A sheet added by
`pivot_tables` is not protected. Protection works with `constant_memory=True`.

Protecting the workbook's structure (adding, moving or deleting sheets) is not available:
the writer underneath does not support it.
