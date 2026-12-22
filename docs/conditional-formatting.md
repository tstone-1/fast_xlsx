# Conditional formatting

Conditional formats are evaluated by Excel when the file is opened, so they stay live
as the reader edits or filters the data.

## Conditional Formatting

Apply visual formatting based on cell values. Unknown keys in the nested `format` dict raise errors (see [Header Styling](formatting.md#header-styling)).

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'name': ['Alice', 'Bob', 'Charlie', 'Diana'],
    'score': [95, 72, 88, 45],
    'progress': [0.9, 0.5, 0.75, 0.3],
    'status': [3, 2, 3, 1]
})

xlsxturbo.df_to_xlsx(df, "report.xlsx",
    autofit=True,
    conditional_formats={
        # 2-color gradient: red (low) to green (high)
        'score': {
            'type': '2_color_scale',
            'min_color': '#FF6B6B',
            'max_color': '#51CF66'
        },
        # Data bars: in-cell bar chart
        'progress': {
            'type': 'data_bar',
            'bar_color': '#339AF0',
            'solid': True  # Solid fill instead of gradient
        },
        # Icon set: traffic lights
        'status': {
            'type': 'icon_set',
            'icon_type': '3_traffic_lights'
        }
    }
)
```

**Supported conditional format types:**

| Type | Options |
|------|---------|
| `2_color_scale` | `min_color`, `max_color`, `min_value`, `max_value`, `min_type`, `max_type`, `across_columns` |
| `3_color_scale` | `min_color`, `mid_color`, `max_color`, `min_value`, `mid_value`, `max_value`, `min_type`, `mid_type`, `max_type`, `across_columns` |
| `data_bar` | `bar_color`, `border_color`, `solid`, `direction`, `min_value`, `max_value`, `min_type`, `max_type`, `negative_bar_color`, `negative_border_color`, `show_border`, `axis_position`, `axis_color`, `bar_only`, `across_columns` |
| `icon_set` | `icon_type`, `reverse`, `icons_only`, `icons`, `across_columns` |
| `cell` | `criteria`, `value`, `min_value`, `max_value`, `format`, `stop_if_true` |
| `top`, `bottom` | `value`, `percent`, `format`, `stop_if_true`, `across_columns` |
| `average` | `criteria`, `format`, `stop_if_true`, `across_columns` |
| `duplicate`, `unique` | `format`, `stop_if_true`, `across_columns` |
| `time_period` | `criteria`, `format`, `stop_if_true` |
| `formula` | `formula`, `format`, `stop_if_true` |

**Fixed scale.** By default each column's colour scale or data bars run from that
column's lowest value to its highest, so the bars of two columns cannot be compared.
`min_value` and `max_value` fix the ends of the scale to numbers; give one or both.
For share columns holding values from 0 to 1:

```python
conditional_formats={'share_*': {'type': 'data_bar', 'min_value': 0, 'max_value': 1}}
```

Both must be finite numbers, and `min_value` may not be greater than `max_value`
(equal bounds are accepted). On a `3_color_scale` the midpoint stays at the 50th percentile
unless `mid_value` sets it.

**One rule over several columns.** A pattern key writes one rule per matched column, and
each rule looks at its own column only: `top` with `value=1` marks one value in every
column. With `across_columns=True` all matched columns share one rule, so it marks the
highest value of the whole block:

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'region': ['North', 'South', 'West'],
    'sales_jan': [1, 2, 3],
    'sales_feb': [10, 20, 3],
})

xlsxturbo.df_to_xlsx(df, "block.xlsx", conditional_formats={
    'sales_*': [
        {'type': '2_color_scale', 'min_color': '#FFFFFF', 'max_color': '#51CF66',
         'across_columns': True},
        {'type': 'duplicate', 'format': {'bold': True}, 'across_columns': True},
    ],
})
```

It works for colour scales, data bars, icon sets, `top`, `bottom`, `average`, `duplicate`
and `unique`. The other types test each cell on its own, so they refuse the key. The
columns do not have to be next to each other, and only the DataFrame's data rows are
covered. Each DataFrame on a sheet has its own rule.

**Scale rule types.** `min_type`, `mid_type` and `max_type` say what the matching value
means:

| Type | Value |
|------|-------|
| `number` | A finite number; the default when only the value is given |
| `percent` | 0 to 100, a share of the range between the lowest and highest value |
| `percentile` | 0 to 100 |
| `formula` | A formula string starting with `=`, such as `'=$H$1'` |
| `lowest` (`min_type` only), `highest` (`max_type` only) | None; the column's own extreme |
| `automatic` (data bar `min_type`/`max_type` only) | None; Excel's default for data bars |

`mid_type` takes the first four only. Two numbers of the same type may not be reversed.

```python
conditional_formats={
    'score': {'type': '3_color_scale',
              'min_type': 'percentile', 'min_value': 10,
              'mid_type': 'number', 'mid_value': 50,
              'max_type': 'percentile', 'max_value': 90},
}
```

**Data bar options.** `negative_bar_color` and `negative_border_color` colour the bars of
negative values; `axis_position` (`'automatic'`, `'midpoint'` or `'none'`) and `axis_color`
place and colour the axis between negative and positive bars; `bar_only=True` hides the
values; `show_border=False` draws the bars without a border. A border colour with
`show_border=False`, and an `axis_color` with `axis_position='none'`, would not be written,
so they raise `ConfigurationError`.

```python
conditional_formats={
    'change': {'type': 'data_bar', 'bar_color': '#63BE7B',
               'negative_bar_color': '#F8696B', 'axis_position': 'midpoint',
               'axis_color': '#808080', 'show_border': False},
}
```

**Custom icons.** `icons` sets the threshold and icon of each band of an icon set,
lowest band first, one dict per icon of the set. The first band starts at the lowest
value and takes no threshold; every later band needs `value`, with `type` (`'percent'`
by default, or `'number'`, `'percentile'`, `'formula'`) and `criteria` (`'>='` by
default, or `'>'`). A band can show an icon from another set with `icon_type` and
`icon_index` (counted from 0), or none with `no_icon=True`. Replaced icons are an
Excel 2010 feature, written only in the part of the file that Excel 2010 and later read.

```python
conditional_formats={
    'status': {'type': 'icon_set', 'icon_type': '3_traffic_lights', 'icons': [
        {},
        {'type': 'number', 'value': 2},
        {'type': 'number', 'value': 3, 'icon_type': '3_flags', 'icon_index': 2},
    ]},
}
```

**Available icon types:**
- 3 icons: `3_arrows`, `3_arrows_gray`, `3_flags`, `3_traffic_lights`, `3_traffic_lights_rimmed`, `3_signs`, `3_symbols`, `3_symbols_uncircled`
- 4 icons: `4_arrows`, `4_arrows_gray`, `4_traffic_lights`, `4_rating`
- 5 icons: `5_arrows`, `5_arrows_gray`, `5_quarters`, `5_rating`

**Cell rules** — highlight cells based on value conditions:
```python
# Single rule
conditional_formats={
    'status': {
        'type': 'cell',
        'criteria': 'equal_to',
        'value': 'ERROR',
        'format': {'bg_color': '#FF0000', 'font_color': 'white', 'bold': True}
    }
}

# Multiple rules on one column (pass a list)
conditional_formats={
    'severity': [
        {'type': 'cell', 'criteria': 'equal_to', 'value': 'HIGH', 'format': {'bg_color': '#FF0000'}},
        {'type': 'cell', 'criteria': 'equal_to', 'value': 'MEDIUM', 'format': {'bg_color': '#FFA500'}},
        {'type': 'cell', 'criteria': 'equal_to', 'value': 'LOW', 'format': {'bg_color': '#FFFF00'}},
    ]
}

# Numeric comparison
conditional_formats={'score': {'type': 'cell', 'criteria': 'between', 'min_value': 0, 'max_value': 50, 'format': {'bg_color': '#FF0000'}}}
```

Numeric comparison thresholds must be finite. NaN and positive or negative infinity
raise `ConfigurationError`; string comparison values remain supported. A `value` of
`True` or `False` is not a number here and raises `ConfigurationError` too.

String comparisons use the literal text supplied in Python. For `equal_to`,
`'OPEN'` matches the four letters and `'"OPEN"'` matches the six characters
including the quotation marks. An empty string compares against `""` in Excel.

**Available criteria for `cell` type:**

| Criteria | Value keys | Description |
|----------|-----------|-------------|
| `equal_to`, `not_equal_to` | `value` | Exact match (string or number) |
| `greater_than`, `less_than` | `value` | Numeric comparison |
| `greater_than_or_equal_to`, `less_than_or_equal_to` | `value` | Numeric comparison |
| `between`, `not_between` | `min_value`, `max_value` | Range check |
| `containing`, `not_containing` | `value` | Text contains substring |
| `begins_with`, `ends_with` | `value` | Text prefix/suffix match |
| `blanks`, `no_blanks` | *(none)* | Empty/non-empty cells |
| `errors`, `no_errors` | *(none)* | Cells holding an error value, or not |

**Stop if true.** On every rule type above and below (not the scales, data bars and icon
sets, which Excel never stops at), `stop_if_true=True` makes Excel skip the later rules
of the same cells when this one applies.

**More rule types:**

| Type | Keys | Highlights |
|------|------|------------|
| `top`, `bottom` | `value` (1 to 1000), `percent` | The `value` highest or lowest values; with `percent=True`, the top or bottom `value` percent (1 to 100) |
| `average` | `criteria` | `above` (default), `below`, `equal_or_above`, `equal_or_below`, `1_std_dev_above`, `1_std_dev_below`, `2_std_dev_above`, `2_std_dev_below`, `3_std_dev_above`, `3_std_dev_below` |
| `duplicate`, `unique` | - | Values that occur more than once in the column, or exactly once (in all matched columns with `across_columns`) |
| `time_period` | `criteria` | Dates `yesterday`, `today`, `tomorrow`, `last_7_days`, `last_week`, `this_week`, `next_week`, `last_month`, `this_month`, `next_month`, counted from the day the file is opened |
| `formula` | `formula` | Cells for which the formula, starting with `=`, is true |

A relative reference in a `formula` rule is read from the first data cell of the column and
moves down with each row: in a rule for column A, `A2` tests each cell itself. `$A$2` stays
fixed. With a pattern key, every matched column gets the same formula text, so `A2` tests
column A in all of them. To colour whole rows by the value in column A, use the key `'*'`
with a formula such as `'=$A2="open"'`.

Excel refuses an array constant such as `{1,2}` in a conditional format formula,
wherever it stands (`'=A2={1}'`, `'=OR(A2={1,2})'`, `'=SUM({1,2})>A1'`), and offers to
repair the file. Such a `formula`, and a `'formula'` threshold of a colour scale, data
bar or icon, raises `ConfigurationError`. Braces inside a `"..."` string or a quoted
sheet name such as `'my{sheet'!A1` are text and are allowed. A worksheet formula, in
`formula_columns` or a cell, may use an array constant.

```python
import datetime
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'sales': [120, 80, 300, 80, 45],
    'due': [datetime.date(2025, 1, 1)] * 5,
})

xlsxturbo.df_to_xlsx(df, "rules.xlsx",
    conditional_formats={
        'sales': [
            {'type': 'top', 'value': 1, 'format': {'bold': True}, 'stop_if_true': True},
            {'type': 'duplicate', 'format': {'bg_color': '#FFC7CE'}},
            {'type': 'average', 'criteria': 'below', 'format': {'font_color': '#9C0006'}},
            {'type': 'formula', 'formula': '=A2>2*$A$2', 'format': {'italic': True}},
        ],
        'due': {'type': 'time_period', 'criteria': 'last_7_days', 'format': {'bg_color': '#FFEB9C'}},
    }
)
```

Column patterns work with conditional formats:
```python
# Apply data bars to all columns starting with "price_"
conditional_formats={'price_*': {'type': 'data_bar', 'bar_color': '#9B59B6'}}
```

On a DataFrame with no data rows nothing is written, but every config is still
checked, including that each pattern matches a column.
