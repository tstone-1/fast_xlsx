# Printing

`page_setup` decides how a sheet prints: orientation, paper, margins, what to print, the
rows to repeat on every page, scaling, page breaks, and the header and footer. It is a
dict, and every key is optional; a key left out keeps Excel's default.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'Region': ['East', 'West', 'East', 'West'] * 25,
    'Volume': list(range(100)),
})

xlsxturbo.df_to_xlsx(df, "report.xlsx", sheet_name="Data",
    page_setup={
        'orientation': 'landscape',
        'paper_size': 'a4',
        'fit_to_pages': (1, 0),      # one page wide, as many pages long as needed
        'print_area': 'A:B',
        'repeat_columns': 'A:A',     # repeat only column A
        'repeat_rows': 0,            # the header row on every page
        'header': '&C&"Calibri,Bold"Sales report',
        'footer': '&LPrinted &D&RPage &P of &N',
    },
)
```

## Keys

| Key | Value |
|---|---|
| `orientation` | `'portrait'` (Excel's default) or `'landscape'` |
| `paper_size` | [Excel's paper index](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7d79dcce-d8fb-43da-a189-f0e46658da62) from 0 (printer default) to 118, excluding reserved values 48 and 49, or one of the names `'letter'` (1), `'tabloid'` (3), `'legal'` (5), `'a3'` (8), `'a4'` (9), `'a5'` (11), in lowercase as written here |
| `margins` | A dict of `left`, `right`, `top`, `bottom`, `header`, `footer` in inches (below) |
| `print_area` | A cell (`'B2'`), a range (`'A1:D20'`) or whole columns (`'A:D'`) |
| `repeat_rows` | A zero-based row, or a `(first, last)` pair (a tuple or a list), printed at the top of every page |
| `repeat_columns` | A zero-based column, a `(first, last)` pair or a column range such as `'A:B'`, printed at the left of every page |
| `fit_to_pages` | `(width, height)` in pages, a tuple or a list; 0 means as many as needed, so `(1, 0)` is one page wide |
| `scale` | Print scale in percent, 10 to 400 |
| `print_gridlines` | `True` prints the cell gridlines |
| `print_headings` | `True` prints the row numbers and column letters |
| `black_and_white` | `True` prints in black and white |
| `draft` | `True` prints in draft quality |
| `center_horizontally` | `True` centres the data between the left and right margins |
| `center_vertically` | `True` centres the data between the top and bottom margins |
| `first_page_number` | First printed page number (1 to 65535). Omit for automatic numbering. Use `&P` in the header or footer to display it. |
| `page_order` | `'down_then_over'` (Excel's default) or `'over_then_down'` |
| `row_breaks` | Zero-based rows that start a new page |
| `column_breaks` | Zero-based columns that start a new page |
| `header` | The page header, in Excel's header codes (below) |
| `footer` | The page footer, in the same codes |
| `header_images` | Map `left`, `center` or `right` to an image path (string) or image bytes |
| `footer_images` | Images for the footer, with the same positions and sources |
| `header_footer_scale_with_doc` | `False` keeps the header and footer at their size when the sheet is scaled |
| `header_footer_align_with_margins` | `False` stops aligning the header and footer with the page margins |

Rows and columns are zero-based, as `startrow` and `freeze_panes` are: `repeat_rows: 0` is
the first row, `repeat_columns: (0, 1)` columns A and B. A break goes before the row or
column given, so `row_breaks: [20]` starts a new page with the 21st row; 0 is refused,
since nothing comes before the first row. A break given twice counts once. Excel keeps at
most 1023 breaks in each direction.

## Margins

The writer sets all six margins at once. A margin you leave out keeps Excel's default, not
zero:

| Margin | Excel's default (inches) |
|---|---|
| `left`, `right` | 0.7 |
| `top`, `bottom` | 0.75 |
| `header`, `footer` | 0.3 |

```python
xlsxturbo.df_to_xlsx(df, "narrow.xlsx", page_setup={'margins': {'left': 0.25, 'right': 0.25}})
```

A margin must be a number of inches from 0 to 50.

## Headers and footers

A header or footer is one string with three sections: text after `&L` is on the left,
after `&C` in the centre and after `&R` on the right. Codes in the text are filled in when
the sheet prints:

| Code | Prints |
|---|---|
| `&G` or `&[Picture]` | The image for this section |
| `&P` or `&[Page]` | The page number |
| `&N` or `&[Pages]` | The number of pages |
| `&D` or `&[Date]` | The date |
| `&T` or `&[Time]` | The time |
| `&F` or `&[File]` | The file name |
| `&A` or `&[Tab]` | The sheet name |
| `&Z` or `&[Path]` | The folder of the workbook |
| `&12` | Font size 12 for the text that follows |
| `&"Arial,Bold"` | That font and style for the text that follows |
| `&&` | A literal `&` |

Excel allows 255 characters, counted with the long codes in their short form, so
`&[Page]` counts as two. A longer text is refused.

For an image without text, `page_setup={"header_images": {"left": "logo.png"}}`
adds the picture code automatically. To combine images and text, give each image
one matching code in an explicit section. For example, use
`{"header": "&L&G&CQuarterly report&R&P", "header_images": {"left": "logo.png"}}`
to print a logo on the left, a centred title and the page number on the right.
The same rule applies to the footer. Supply images at their intended print size.
An image needs exactly one picture code in its section. Avoid escaped section
codes (`&&L`, `&&C` and `&&R`) in a header or footer with images. Excel can
misread them, so xlsxturbo rejects that combination.

Use `'&&[Page]'` to print the literal text "&[Page]" or `'&&&[Page]'` to print
an ampersand followed by the page number. Escaped codes count at their full length.

## Combinations that are refused

- `scale` and `fit_to_pages` together: a sheet prints either at a scale or fitted to pages.
- `fit_to_pages` and `row_breaks` or `column_breaks` together: Excel ignores manual page
  breaks on a sheet fitted to pages.
- `fit_to_pages: (0, 0)`: at least one side has to be a number of pages.
- A `print_area` of the whole sheet: it cannot be stored as a print area, and leaving
  `print_area` out prints the used range anyway.

```python
xlsxturbo.df_to_xlsx(df, "bad.xlsx", page_setup={'scale': 80, 'fit_to_pages': (1, 0)})
# ConfigurationError: sheet 'Sheet1': page_setup: 'scale' and 'fit_to_pages' are both set
```

The print area and the repeated rows and columns are stored as the names `Print_Area` and
`Print_Titles` of the sheet. A `defined_names` entry of the same name on the same sheet,
such as `'Data!Print_Area'`, is refused with `WorkbookValidationError` when `page_setup`
sets that one too. The name is compared without case, as Excel compares names; the sheet
must be written exactly as it is named, as in every sheet-scoped defined name.

## Several sheets

On `dfs_to_xlsx`, the keyword is the default for every sheet, and a per-sheet dict replaces
it for that sheet. `{}` turns it off for one sheet; `None` keeps the default.

```python
regions = pd.DataFrame({'Region': ['East', 'West'], 'Manager': ['Ann', 'Bo']})

xlsxturbo.dfs_to_xlsx(
    [
        (df, "Data", {"page_setup": {"orientation": "landscape", "repeat_rows": 0}}),
        (regions, "Regions"),          # takes the keyword
        (regions, "Notes", {"page_setup": {}}),   # no page setup at all
    ],
    "workbook.xlsx",
    page_setup={"paper_size": "a4"},
)
```

`page_setup` describes the whole sheet, so on a sheet that holds
[several frames](multi-sheet-workbooks.md#several-frames-on-one-sheet) the first entry for
the sheet sets it, and a later entry that sets one is refused.

It also works with [`constant_memory=True`](constant-memory.md): the writer stores the
settings and writes them after the rows.

## Not covered

`page_setup` does not set the first page number. The writer stores the number in the
attribute that the file format defines as an on/off flag (`useFirstPageNumber="2"`, where
the format has `firstPageNumber="2" useFirstPageNumber="1"`), so it is left out until that
is fixed. Header and footer pictures are not supported either.
