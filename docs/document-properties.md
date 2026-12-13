# Document properties

`properties` sets the document properties of the workbook: the title, author, company and
the other fields Excel shows under **File > Info** and in the file's Properties dialog,
plus custom properties of your own. It is a dict, every key is optional, and it belongs to
the workbook: it is a keyword argument of `df_to_xlsx` and `dfs_to_xlsx`, never a per-sheet
option.

```python
from datetime import datetime, timezone

import pandas as pd
import xlsxturbo

df = pd.DataFrame({'Region': ['East', 'West'], 'Volume': [120, 95]})

xlsxturbo.df_to_xlsx(df, "report.xlsx",
    properties={
        'title': 'Volume by region',
        'author': 'Finance team',
        'company': 'ACME Ltd',
        'keywords': 'volume, regions, 2024',
        'status': 'Draft',
        'custom': {
            'Department': 'Finance',
            'Revision': 3,
            'Checked': True,
            'Review date': datetime(2024, 9, 30, 12, 0, tzinfo=timezone.utc),
        },
    },
)
```

## Keys

| Key | Value | Written to |
|---|---|---|
| `title` | The document title | `docProps/core.xml` |
| `subject` | The subject | `docProps/core.xml` |
| `author` | The author; also written as the last person to change the file | `docProps/core.xml` |
| `manager` | The manager | `docProps/app.xml` |
| `company` | The company | `docProps/app.xml` |
| `category` | The category | `docProps/core.xml` |
| `keywords` | Keywords, as one string | `docProps/core.xml` |
| `comments` | A comment or summary | `docProps/core.xml` |
| `status` | The status, such as `'Draft'` or `'Final'` | `docProps/core.xml` |
| `hyperlink_base` | The base address Excel resolves relative hyperlinks against | `docProps/app.xml` |
| `created` | The creation time, a timezone-aware `datetime` | `docProps/core.xml` |
| `custom` | A dict of custom property name to value | `docProps/custom.xml` |

Text values can contain up to 32,768 UTF-16 units. A character outside the Basic
Multilingual Plane, such as an emoji, counts as two. This is the length tested
through opening and saving in Excel. Custom property names still have a limit
of 255 units. A value may hold any
character except a control character and U+FFFE and U+FFFF, which XML does not allow; a
tab and a line feed (`'\n'`) are allowed. A string holding a lone surrogate (half of a
UTF-16 pair, such as `'\ud800'`) cannot be encoded and is refused too. An empty string
writes nothing, as if the key were left out.

## Recommend opening read-only

Pass `read_only_recommended=True` to `df_to_xlsx` or `dfs_to_xlsx` to have Excel suggest
opening the workbook read-only. Readers can decline and edit the file. The option applies
to the whole workbook and defaults to `False`. Pass it directly to the function, outside
the `properties` dictionary.

```python
import pandas as pd
import xlsxturbo

df = pd.DataFrame({'Region': ['East', 'West'], 'Volume': [14, 23]})
xlsxturbo.df_to_xlsx(df, "report.xlsx", read_only_recommended=True)
```

## Custom properties

Each value of `custom` is stored with the type Excel's Custom tab shows for it:

| Python value | Excel type |
|---|---|
| `str` (not empty) | Text |
| `int` from -2147483648 to 2147483647 | Number |
| `float` (finite) | Number |
| `bool` | Yes or no |
| `datetime` with a time zone | Date |

A whole number outside that range is refused; pass it as a `float` or a `str`.

A custom `float` is written with up to 15 significant digits. For example,
`0.12345678901234568` becomes `0.123456789012346` and `1e22` is written as `1E+22`.
Pass a string if you need to preserve the exact digits.

numpy scalars are taken as the other options take them: a numpy integer as an `int`, with
the same range, a `numpy.bool_` as a `bool`, and a numpy float as a `float`. A `date`
without a time is refused as well: give a `datetime` with a time zone, such as
`datetime(2024, 9, 30, tzinfo=timezone.utc)`. Names are strings of 1 to 255 characters
without control characters. Two names that differ only in case, such as `'Dept'` and
`'dept'`, are refused, because whether Excel keeps both is not verified. The properties are
written in the order of the dict.

## Dates and times

`created` and the datetime values of `custom` must carry a time zone. A document property
is stored as a moment in UTC, and a naive `datetime` does not say which moment it means:
reading it as UTC would shift it for a caller who meant local time, and reading it as local
time would make the file depend on the machine that wrote it. So it is refused, with a
message that shows how to add the time zone. An aware value is converted to UTC and stored
to the second; microseconds are dropped. The year in UTC must lie between 1900 and 9999,
Excel's date range. A pandas `Timestamp` with a time zone is accepted like a `datetime`;
`pd.NaT` is no moment and is refused. An exception raised by the value's own `tzinfo`
reaches the caller unchanged.

## Byte-identical files with `created`

Without `created`, the workbook records the moment it was written, so two exports of the
same data differ in `docProps/core.xml` and nowhere else (see
[Stability](stability.md#generated-files)). With `created`, that moment is fixed, and the
two files are identical byte for byte, which makes a hash of the file a reliable test for
"did the content change?":

```python
import hashlib
from datetime import datetime, timezone

fixed = {'created': datetime(2024, 1, 1, tzinfo=timezone.utc)}
xlsxturbo.df_to_xlsx(df, "first.xlsx", properties=fixed)
xlsxturbo.df_to_xlsx(df, "second.xlsx", properties=fixed)

digest = lambda name: hashlib.sha256(open(name, "rb").read()).hexdigest()
assert digest("first.xlsx") == digest("second.xlsx")
```

`created` sets both the creation and the last-modified time, as Excel does for a new file.

## Several sheets

`dfs_to_xlsx` takes `properties` as a keyword for the whole workbook. A per-sheet options
dict refuses it, as it refuses `defined_names`:

```python
xlsxturbo.dfs_to_xlsx(
    [(df, "East"), (df, "West")],
    "regions.xlsx",
    properties={'title': 'Regions', 'custom': {'Sheets': 2}},
)
```

`properties` works with `constant_memory=True`, and in
[`ExportOptions`](export-options.md) it is a workbook-level field, which
`as_sheet_options()` leaves out.
