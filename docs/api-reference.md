# API reference

The four public functions are re-exported from the compiled extension:

```python
from xlsxturbo import csv_to_xlsx, df_to_xlsx, dfs_to_xlsx, version
```

The package ships a `py.typed` marker and full type stubs, so the authoritative
signatures — including every keyword argument, its type, and its default — are the ones
your editor and type checker already see. This page describes the shape of each entry
point and where to find the detail; it deliberately does not restate the parameter lists,
which would be a second copy to keep in step with the first.

For which options each function accepts, use the
**[capability matrix](capability-matrix.md)**. It is generated from the Rust sources, so
it cannot drift from what the extension actually takes.

## `df_to_xlsx(df, output_path, **options)`

Writes one pandas or polars DataFrame to one worksheet.

- **`df`** — a pandas or polars DataFrame, including subclasses. The type is
  detected at runtime. Neither library is a required dependency of xlsxturbo.
- **`output_path`** — `str`, `os.PathLike`, or a binary file-like object such as
  `io.BytesIO`. See [Writing to memory](dataframe-export.md#writing-to-memory-instead-of-a-file).
- **returns** `tuple[int, int]` — the number of rows and columns written, the header
  row included when `header=True`. `startrow` and a table's total row are not counted;
  formula columns are.

Everything else is a keyword argument. See [DataFrame export](dataframe-export.md).

## `dfs_to_xlsx(sheets, output_path, **options)`

Writes several DataFrames into one workbook, one sheet each. Entries that name the same
sheet share it: see [Several frames on one sheet](multi-sheet-workbooks.md#several-frames-on-one-sheet).

- **`sheets`** — a list of `(df, sheet_name)` or `(df, sheet_name, options)` tuples. The
  two-tuple form uses the top-level options; the three-tuple form overrides them for that
  sheet only. A `list` of the same shape is accepted wherever a tuple is shown; the tuple is
  the recommended form and the one the type stubs describe.
- **`output_path`** — `str`, `os.PathLike`, or a binary file-like object such as
  `io.BytesIO`. See [Writing to memory](dataframe-export.md#writing-to-memory-instead-of-a-file).
- **returns** `list[tuple[int, int]]` — one `(rows, cols)` pair per entry of `sheets`,
  in the order given, each counted as `df_to_xlsx` counts it.

Top-level keyword arguments become the default for every sheet. Not every option is
overridable per sheet; the capability matrix has the exact set. See
[Multi-sheet workbooks](multi-sheet-workbooks.md).

## `csv_to_xlsx(input_path, output_path, sheet_name=..., parallel=..., date_order=..., compression_level=...)`

Converts a CSV file to `.xlsx`, detecting each value's type from its text.

- **`input_path`** — `str` or `os.PathLike`.
- **`output_path`** — the same targets as `df_to_xlsx`.
- **returns** `tuple[int, int]` — the number of rows and columns written.

This is a much smaller surface than the DataFrame functions: it takes no formatting,
table, chart, or validation options at all. See [CSV conversion](csv-conversion.md).

## `version()`

Returns the extension's version as a string. `xlsxturbo.__version__` holds the same
value. Both come from the compiled extension rather than from package metadata, which
makes them the right thing to report in a bug report — they describe the binary that
actually ran.

## Annotating options: `xlsxturbo.types`

Every option that takes a dict has a `TypedDict`, and every option that takes one of a fixed
set of strings has a `Literal` alias. They are real runtime objects in `xlsxturbo.types`, so
no `TYPE_CHECKING` guard is needed:

```python
from xlsxturbo.types import ChartOptions, HeaderFormat

header: HeaderFormat = {"bold": True, "bg_color": "#DDDDDD"}
chart: ChartOptions = {
    "type": "column",
    "categories": "Sheet1!$A$2:$A$10",
    "values": "Sheet1!$B$2:$B$10",
}

xlsxturbo.df_to_xlsx(df, "out.xlsx", header_format=header, charts={"D2": chart})
```

Chart and sparkline ranges must name their sheet: an unqualified `"B2:B10"` is refused
rather than quietly plotting the wrong thing (a values range without a `!` produces a
misleading error from the writer, and a categories range without one is ignored
altogether). See [Charts and media](charts-and-media.md).

The type definitions use only the standard library. Importing `xlsxturbo.types`
also initialises the package, so the compiled extension must be installed. `SheetOptions` is the shape of a `dfs_to_xlsx`
per-sheet dict, `PathArg` is what `input_path` accepts, and `OutputTarget` (a `PathArg` or a
`BinaryWriter`) is what `output_path` accepts. `__all__` names the option
shapes and aliases and nothing else, so `import *` brings those in without the typing
helpers they are built from.

**The dict- and list-valued options are annotated `Mapping` and `Sequence`, and take any
mapping or sequence.** A `dict` is invariant in its value type, so a parameter declared
`dict[str, str | int | ...]` refuses a variable you annotated `dict[str, str]`, although
every value in it is allowed. A `list` is invariant in the same way. `Mapping` and
`Sequence` are covariant, so the narrow types check:

```python
notes: dict[str, str] = {"D1": "checked", "D2": "open"}
links: list[tuple[str, str]] = [("A1", "https://example.com")]
xlsxturbo.df_to_xlsx(df, "out.xlsx", cells=notes, hyperlinks=links)
```

At runtime the same options accept a mapping that is not a `dict`, such as a
`types.MappingProxyType`, and a sequence that is not a `list`, such as a tuple. Each is
read in its own order. This covers `merged_ranges`, `hyperlinks`, the segment lists in
`rich_text`, a rule list in `conditional_formats`, and the `sheets` argument of
`dfs_to_xlsx`. Three details:

- `column_widths` is declared as three mappings (integer keys, string keys, both),
  because a mapping is invariant in its key type.
- A string is a sequence of strings to a type checker, so `rich_text={"A1": "plain"}`
  type-checks. The runtime refuses it; write `["plain"]`.
- A per-sheet options dict and every nested option dict stay `dict`: they are
  `TypedDict` shapes.

**Fields the library requires are marked required.** `ImageOptions` needs `path`,
`ChartOptions` needs `type`, `SparklineOptions` needs `range`, and so on — so a checker
rejects `images={"D1": {}}` rather than leaving it for the runtime. `ChartSeriesOptions` is
the exception: it requires one of `values_range` / `values` / `data_range`, which a
`TypedDict` cannot express, so all three stay optional to the checker and the runtime
enforces the choice.

Field annotations are unevaluated strings, so `typing.get_type_hints()` resolves them and
anything building a schema from these shapes -- pydantic, FastAPI, attrs -- works. That was
not true before 1.1.0: on Python 3.9 a `bool | str` annotation could be written but not
evaluated, so resolving the hints raised. Dropping 3.9 removed the split.

## Exceptions

Nine classes, all exported from `xlsxturbo`:

```
XlsxTurboError                      # base -- catches everything the library raises
├── OptionError                     # never raised itself; catches both of its children
│   ├── ConfigurationError          # also ValueError
│   │   └── WorkbookValidationError
│   │       └── FrameOverlapError   # also FileError, for compatibility
│   └── ConfigurationTypeError      # also TypeError
├── InputDataError                  # also ValueError
└── FileError                       # also OSError and ValueError
    ├── FilePermissionError         # also PermissionError
    └── FrameOverlapError           # the same class as above
```

`FilePermissionError` is the `FileError` raised when the operating system refuses the
read or write, for example for a workbook that is open in Excel on Windows. It is also a
`PermissionError`, which is what `pandas.to_excel` raises there. `FrameOverlapError` has
two parents: it is a `WorkbookValidationError`, and it is a `FileError` only because the
failure it replaces, a sheet name used twice, raised `FileError` until 1.10.0.

`OptionError` exists so that `except OptionError` catches every problem with what you
passed -- a bad value and a wrong type -- and nothing else. It has no builtin base of its
own, which is what keeps the value/type split meaningful to an `except` clause.

Each of the others keeps the builtin exception its failures raised before 0.19.0, so
`except ValueError` and `except TypeError` behave as they always did. See
[Errors and warnings](errors.md) for which failures land where, and for the two places the
classification is deliberately coarser than the class names suggest.

## Option value types

Options fall into a few recurring shapes, and knowing which one you are looking at
usually answers the question faster than the stub does:

| Shape | Example options | Keyed by |
|-------|-----------------|----------|
| Scalar flag or name | `header`, `autofit`, `table_style`, `freeze_panes`, `autofilter`, `tab_color`, `startrow`, `compression_level`, [`read_only_recommended`](document-properties.md#recommend-opening-read-only) | — |
| Column-keyed mapping | `column_widths` | Column index (`0`), or `"_all"` for every column |
| Column-keyed mapping | `column_formats`, `header_formats` | Column name, or wildcard pattern such as `"price_*"` |
| Column-keyed mapping | `formula_columns` | The name of the new column the formula fills |
| Cell-keyed mapping | `cells`, `comments`, `images`, `charts` | An A1-style reference such as `"B7"` |
| Range-keyed mapping | [`array_formulas`](formulas.md#array-formulas) | Output range or spill anchor |
| Range-keyed mapping | [`ignore_errors`](sheet-view.md#excel-warning-indicators) | A cell or range such as `"B2:B20"` |
| List of cell/link tuples | `hyperlinks` | Each tuple starts with a cell reference |
| Row-keyed mapping | `row_heights` | Row index |
| List of ranges | `row_groups`, `column_groups` | Excel rows such as `'5:20'` or columns such as `'C:E'`, or a dict with `collapsed` |
| Format dictionary | `header_format`, and the nested `format` key in many options | Format property names |
| Settings dictionary | `page_setup`, `sheet_view`, `properties`, `protection`, `table_options` | Setting names such as `orientation`, `margins`, `zoom`, `title` or `total_row`; `protection` also takes `True` |

Two rules hold across all of them:

- **Unknown keys are rejected.** Every option dictionary validates its keys and raises on
  one it does not know, rather than ignoring it. See [Errors](errors.md).
- **Iteration order is preserved.** Cell- and column-keyed options are applied in the
  order you supplied them. Identical input produces identical archive members except
  for `docProps/core.xml`, which records the creation time. See
  [Generated files](stability.md#generated-files).

## Ordering guarantees

Within a sheet, options are applied in a fixed order, and `cells` is applied last. That
is deliberate: an explicit `cells` entry can overwrite a value that came from the
DataFrame, which is what makes it usable for corrections and annotations over the data.
See [Individual cells](cells.md).
