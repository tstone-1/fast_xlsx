# Charts and media

Charts are native Excel charts, not pictures: the reader can click one and edit its
series, and it updates if the underlying cells change. Images and textboxes are
anchored to a cell and float above the grid.

## Native Excel Charts

Add editable Excel charts anchored to cells. Use `data_range`/`values_range` for a single series, or `series` for multiple series.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'month': ['Jan', 'Feb', 'Mar'],
    'sales': [120, 145, 160],
    'margin': [32, 41, 48],
})

xlsxturbo.df_to_xlsx(df, "charts.xlsx",
    charts={
        'E2': {
            'type': 'column',
            'series': [
                {'name': 'Sales', 'values_range': 'Sheet1!$B$2:$B$4'},
                {'name': 'Margin', 'values_range': 'Sheet1!$C$2:$C$4'},
            ],
            'categories_range': 'Sheet1!$A$2:$A$4',
            'title': 'Quarter Results',
            'x_axis_name': 'Month',
            'y_axis_name': 'Amount',
            'width': 720,
            'height': 480,
            'show_data_table': True,
            'legend_position': 'bottom',
        }
    }
)
```

**Chart format:**
- `{'E2': {'type': 'bar', 'data_range': 'Sheet1!$B$2:$B$10'}}`
- `{'E2': {'type': 'line', 'series': [{'values_range': 'Sheet1!$B$2:$B$10', 'name': 'Sales'}]}}`

**Available options:**
- `type` (str, required): `area`, `bar`, `column`, `doughnut`, `line`, `pie`, `radar`, `scatter`, `stock`, plus stacked variants
- `data_range`, `values_range`, `values` (str): Range for a single data series
- `categories_range`, `categories` (str): Category/X-axis range. Required for scatter series, including those in a combined chart
- `series` (list): Multiple series, each with `values_range`/`data_range`, optional `categories_range`, and optional `name`
- `title`, `x_axis_name`, `y_axis_name` (str): Chart and axis titles
- `width`, `height`, `x_offset`, `y_offset` (int pixels): Size and position
- `style` (int): Excel chart style ID, 1-48
- `show_data_table` (bool): Show data table below the chart
- `show_legend` (bool): Show or hide legend
- `legend_position` (str): `right`, `left`, `top`, `bottom`, `top_right`
- Series styling, axes, the remaining chart-level options and combined charts: see the
  sections below. A key a chart type cannot show (a marker on a column chart, a hole size on
  a pie) raises `ValueError` instead of being dropped

**Notes:**
- Charts are native Excel chart objects, not static images
- Value and category ranges accept lowercase or uppercase column letters and optional `$` markers. For example, `Sheet1!b2:b10` and `Sheet1!$B$2:$B$10` refer to the same cells. Quote sheet names as in Excel, for example `'April! Sales'!B2:B10`. A bare range like `B2:B10` raises `ValueError`.
- `series` carries the ranges and names for every series it holds, so combining it with a chart-level `data_range`, `values_range`, `values`, `name` or `series_name` raises `ValueError` — put those inside the series list
- `categories_range`/`categories` is the exception: at chart level it is the shared fallback for series items that specify none of their own, as in the example above
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode

### Lines, fills and fonts

Three small dicts recur in the options below, and each takes the same keys wherever it
appears:

- **line** (`line`, or its alias `border`): `color`, `width` (points, 0-1584), `dash_type`
  (`solid`, `round_dot`, `square_dot`, `dash`, `dash_dot`, `long_dash`, `long_dash_dot`,
  `long_dash_dot_dot`), `transparency` (0-100), `none` (`True` removes the line).
  With automatic color, a transparency above zero emits a `RuntimeWarning` and the line stays opaque. Set `color` to apply the transparency.
- **fill** (`fill`): `color`, `transparency` (0-100), `none` (`True` removes the fill).
  A fill needs `color` unless `none` is set
- **font**: `name`, `size` (points, 1-4000), `bold`, `italic`, `underline`, `strikethrough`,
  `color`, `rotation` (-90 to 90, or 270 and 271 for stacked text). `bold: False` writes
  not-bold, which turns off the bold that titles have by default

Colors are `'#RRGGBB'` or a named color, as everywhere else. `none` cannot be combined
with another key of the same dict, and `line` and `border` cannot both be given.

### Styling a series

Each item of `series` takes styling keys beside its ranges and name. They are accepted
inside `series` only, so a single-series chart that needs them uses a one-item list.

```python
xlsxturbo.df_to_xlsx(df, "styled_series.xlsx",
    charts={
        'E2': {
            'type': 'line',
            'categories_range': 'Sheet1!$A$2:$A$4',
            'series': [
                {
                    'name': 'Sales',
                    'values_range': 'Sheet1!$B$2:$B$4',
                    'line': {'color': '#1F77B4', 'width': 2.25},
                    'marker': {'type': 'circle', 'size': 7, 'fill': {'color': 'white'}},
                    'data_labels': {'show_value': True, 'position': 'above'},
                    'trendline': {'type': 'linear', 'display_equation': True},
                },
                {
                    'name': 'Margin',
                    'values_range': 'Sheet1!$C$2:$C$4',
                    'line': {'dash_type': 'dash'},
                    'smooth': True,
                    'y_error_bars': {'type': 'percentage', 'value': 10},
                    'secondary_axis': True,
                },
            ],
            'y2_axis': {'name': 'Margin'},
        }
    }
)
```

- `line`/`border` (line dict), `fill` (fill dict): the series line, or the border and fill of
  a column, bar, area or pie series
- `marker` (dict, line, scatter, radar and stock charts): `type` (required: `automatic`,
  `none`, `square`, `diamond`, `triangle`, `x`, `star`, `short_dash`, `long_dash`, `circle`,
  `plus`), `size` (2-72), `line`/`border`, `fill`
- `smooth` (bool, line and scatter charts): draw the line smoothed
- `data_labels` (dict): `show_value`, `show_category`, `show_series_name`, `show_percentage`
  (pie and doughnut only), `show_leader_lines`, `show_legend_key` (bools), `position`,
  `num_format`, `font`, `separator` (`,` `;` `.` `\n` or a space), `line`/`border`, `fill`.
  An empty dict shows the values. `position` depends on the chart type: `center`, `right`,
  `left`, `above`, `below` on line, scatter and stock charts; `center`, `inside_base`,
  `inside_end`, `outside_end` on bar and column charts (no `outside_end` when stacked);
  `center`, `inside_end`, `outside_end`, `best_fit` on pie charts; `center` on area and
  radar charts; none on doughnut charts
- `trendline` (dict, area, bar, column, line and scatter charts, not stacked): `type`
  (required: `linear`, `exponential`, `logarithmic`, `polynomial`, `power`, `moving_average`),
  `order` (polynomial, required, 2-6), `period` (moving average, required, 2-255 and
  less than the number of points for a plain cell range), `name`,
  `forward`, `backward` (not for a moving average), `intercept` (linear, exponential above 0,
  or polynomial), `display_equation`, `display_r_squared` (not for a moving average),
  `label_font` (needs one of the two), `line`, `show_in_legend`
- `y_error_bars` (area, column, line, scatter and stock charts) and `x_error_bars` (bar and
  scatter charts), dicts: `type` (required: `fixed`, `percentage`, `standard_deviation`,
  `standard_error`, `custom`), `value` (required for the first three; above 0 for `fixed`),
  `plus_values` and `minus_values` (sheet-qualified ranges, both required for `custom`),
  `direction` (`both`, `plus`, `minus`), `end_cap` (bool), `line`
- `gap` (0-500) and `overlap` (-100 to 100), bar and column charts: Excel keeps one value per
  axis group, so the last series that sets one decides it
- `secondary_axis` (bool): plot the series on the secondary axes (not on pie, doughnut or
  radar charts)
- `invert_if_negative` (bool) and `invert_if_negative_color` (str), bar and column charts:
  a different fill for negative values; the color implies the flag
- `points` (list): one item per data point, each a dict with `fill`, `line`/`border`, or
  `None` to keep that point's default. This colors pie slices. It needs a plain cell range
  as the values range, and may not list more items than the series has points
- `show_in_legend` (bool): `False` removes the series from the legend

### Axes

`x_axis` and `y_axis` take a dict each; `x2_axis` and `y2_axis` do the same for the
secondary axes and need a series with `secondary_axis: True` (in the chart or in its
`combine` chart). On a bar chart the x axis is the horizontal value axis and the y axis
the category axis; in the same way `x2_axis` is its secondary value axis, drawn at
the top, and `y2_axis` its secondary category axis. Neither is accepted on a bar chart
with a `combine` chart. Pie and doughnut charts have no axes.

```python
xlsxturbo.df_to_xlsx(df, "axes.xlsx",
    charts={
        'E2': {
            'type': 'column',
            'values_range': 'Sheet1!$B$2:$B$4',
            'categories_range': 'Sheet1!$A$2:$A$4',
            'x_axis': {'name': 'Month', 'font': {'rotation': -45}, 'label_position': 'low'},
            'y_axis': {
                'name': 'Sales',
                'min': 0,
                'max': 200,
                'major_unit': 50,
                'num_format': '#,##0',
                'major_gridlines_line': {'color': '#DDDDDD'},
                'display_units': 'hundreds',
            },
        }
    }
)
```

- `name` (str), `name_font` (font): the axis title. `x_axis_name` and `y_axis_name` keep
  working; giving one of them together with the same axis's `name` raises `ValueError`.
  `name_font` needs a title: `name`, or `x_axis_name`/`y_axis_name` for the x and y axes
- `font` (font), `num_format` (str): the tick labels
- `min`, `max`, `major_unit`, `minor_unit` (numbers; units above 0): value or date axis only
- `log_base` (2-1000), `display_units` (`hundreds`, `thousands`, `ten_thousands`,
  `hundred_thousands`, `millions`, `ten_millions`, `hundred_millions`, `billions`,
  `trillions`), `display_units_visible` (bool): value axis only
- `major_unit_type`, `minor_unit_type` (`days`, `months`, `years`): date axis only
- `label_alignment` (`center`, `left`, `right`), `label_interval`, `tick_interval`
  (1-31999): category axis only
- `position_between_ticks` (bool), `text_axis` (bool): category or date axis
- `date_axis` (bool, `x_axis` of an area, column, line or stock chart): make the category
  axis a date axis, which the secondary x axis follows. A stock chart's x axis is a date
  axis already, and `date_axis: False` makes it a text axis
- `reverse`, `hidden` (bools)
- `major_gridlines`, `minor_gridlines` (bools), `major_gridlines_line`,
  `minor_gridlines_line` (line dicts, which turn the gridlines on)
- `label_position` (`next_to`, `high`, `low`, `none`), `major_tick_type`, `minor_tick_type`
  (`none`, `inside`, `outside`, `cross`)
- `crossing`: where the other axis crosses this one - `automatic`, `min`, `max`, or a
  number. On a category axis the number is a category position, counting from 1
- `line` (line dict), `fill` (fill dict): the axis line and the fill behind its labels

A key the axis cannot show raises `ValueError` naming the axis kind, rather than being
written where Excel ignores it.

### Chart-level options

```python
xlsxturbo.df_to_xlsx(df, "chart_level.xlsx",
    charts={
        'E2': {
            'type': 'doughnut',
            'series': [{
                'values_range': 'Sheet1!$B$2:$B$4',
                'categories_range': 'Sheet1!$A$2:$A$4',
                'points': [{'fill': {'color': '#4E79A7'}}, {'fill': {'color': '#F28E2B'}}, None],
                'data_labels': {'show_percentage': True},
            }],
            'title': 'Share of sales',
            'title_font': {'size': 16, 'color': '#333333'},
            'legend_font': {'italic': True},
            'hole_size': 40,
            'rotation': 90,
            'chart_area': {'border': {'none': True}},
            'alt_text': 'Doughnut chart of the sales share per month',
        }
    }
)
```

- `title_font` (font), `title_overlay` (bool), `show_title` (bool; `False` hides the title,
  including Excel's automatic one, and cannot be combined with `title`). `title_font` and
  `title_overlay` need `title`
- `legend_font` (font), `legend_overlay` (bool), `legend_delete_series` (list of positions
  to hide: the series, then one entry per trendline; on a pie or doughnut chart, the
  slices). None of the three goes with `show_legend: False`
- `chart_area`, `plot_area` (dicts with `fill`, `line`/`border`)
- `show_empty_cells_as` (`gaps`, `zero`, `connected`), `show_hidden_data` (bool),
  `show_na_as_empty_cell` (bool)
- `up_down_bars` (line and stock charts): `True`, or a dict with `up` and `down`, each a
  dict with `fill`, `line`/`border`
- `high_low_lines` (line and stock charts), `drop_lines` (area, line and stock charts):
  `True`, or a line dict
- `hole_size` (doughnut, 10-90), `rotation` (pie and doughnut, 0-360): the doughnut hole and
  the angle of the first slice
- `alt_text` (str, at most 255 characters), `decorative` (bool)
- `object_movement`: `move_and_size`, `move_but_dont_size`, `dont_move_or_size`,
  `move_and_size_after`
- `scale_width`, `scale_height` (numbers above 0): multiply the size; the scaled chart may be
  at most 100,000 pixels wide and high. A zero width or height uses the default dimension
  (480 pixels wide, 288 pixels high)
- `data_table` (dict, area, bar, column, line and stock charts): `show_horizontal_borders`,
  `show_vertical_borders`, `show_outline_borders`, `show_legend_keys` (bools), `font`.
  Giving it shows the table; it cannot be combined with `show_data_table: False`

### Combined charts

`combine` draws a second chart type on the same plot, for example a line over columns. It
takes `type` and its series the same two ways a chart does (`series`, or the single-series
range keys); its series take the styling keys above. Title, axes and legend are set on the
primary chart.

```python
xlsxturbo.df_to_xlsx(df, "combined.xlsx",
    charts={
        'E2': {
            'type': 'column',
            'series': [{'name': 'Sales', 'values_range': 'Sheet1!$B$2:$B$4'}],
            'categories_range': 'Sheet1!$A$2:$A$4',
            'combine': {
                'type': 'line',
                'series': [{'name': 'Margin', 'values_range': 'Sheet1!$C$2:$C$4',
                            'secondary_axis': True}],
            },
            'y2_axis': {'name': 'Margin'},
        }
    }
)
```

A scatter, pie or doughnut chart cannot be the primary chart, a bar, pie or doughnut chart
cannot be the combined one, and a chart combined with a bar chart has to put all its series
on the secondary axis.

## Sparklines

Add sparklines - mini charts that live inside a single cell - to show trends next to your data. The dict key is the sparkline *location*: a single cell (e.g. `'D2'`) places one sparkline, while a range (e.g. `'D2:D10'`) places a group, with one sparkline per source row by default. The `range` key (the data to plot) is required and must be sheet-qualified (e.g. `'Sheet1!A2:C10'`), like chart ranges.

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({
    'q1': [10, 30, 20],
    'q2': [15, 25, 35],
    'q3': [25, 20, 45],
    'trend': [None, None, None],  # column to hold the sparklines
})

xlsxturbo.df_to_xlsx(df, "sparklines.xlsx",
    sparklines={
        # One sparkline per row, plotting that row's q1:q3 values into column D
        'D2:D4': {
            'range': 'Sheet1!A2:C4',
            'type': 'line',
            'markers': True,
            'high_point': True,
            'low_point': True,
        }
    }
)
```

**Sparkline format:**
- `{'D2': {'range': 'Sheet1!A2:C2', 'type': 'column'}}` - a single sparkline
- `{'D2:D10': {'range': 'Sheet1!A2:C10', 'type': 'line'}}` - a grouped sparkline (one per row)

**Available options:**
- `range` (str, required): The data range to plot, sheet-qualified (e.g. `'Sheet1!A2:C10'`); 1D for a single cell, 2D for a group
- `type` (str): `line` (default), `column`, or `win_loss`
- `style` (int): Built-in sparkline style ID, 1-36
- `markers`, `high_point`, `low_point`, `first_point`, `last_point`, `negative_points` (bool): Point highlighting
- `show_axis` (bool): Show a horizontal axis line
- `color` (str): Sparkline series color (`'#RRGGBB'` or named)
- `high_point_color`, `low_point_color`, `first_point_color`, `last_point_color`, `negative_points_color`, `markers_color` (str): Per-feature colors
- `line_weight` (float): Line weight in points (line sparklines)
- `custom_max`, `custom_min` (float): Fixed vertical-axis bounds
- `group_max`, `group_min` (bool): Share a common max/min across a grouped sparkline
- `date_range` (str): Sheet-qualified range supplying X-axis date values
- `right_to_left`, `column_order`, `show_hidden_data` (bool): Plot direction and hidden-data handling
- `show_empty_cells_as` (str): How empty cells in the data are plotted - `gaps` (default), `zero`, or `connected` (join the points on either side); the same names as the chart key

**Notes:**
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- A group needs one destination cell per source row, or per source column with `column_order=True`. A 2-row by 3-column source needs two destinations in row order and three in column order.
- `range` and `date_range` must be sheet-qualified Excel ranges (e.g. `'Sheet1!A2:C10'`), as with chart ranges
- Not available in constant memory mode

## Images

Embed images in cells. Unknown keys raise errors (see [Header Styling](formatting.md#header-styling)).

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Product': ['Widget A', 'Widget B'], 'Price': [19.99, 29.99]})

xlsxturbo.df_to_xlsx(df, "catalog.xlsx",
    autofit=True,
    images={
        # Simple path
        'C2': 'images/widget_a.png',
        # With options
        'C3': {
            'path': 'images/widget_b.png',
            'scale_width': 0.5,
            'scale_height': 0.5,
            'alt_text': 'Widget B photo'
        }
    }
)
```

**Image format:**
- Simple: `{'C2': 'path/to/image.png'}`
- With options: `{'C2': {'path': '...', 'scale_width': 0.5, ...}}`
- From bytes: `{'C2': {'data': b'...', ...}}`

**Available options:**
- `path` (str): Path to image file. Give `path` or `data`, not both
- `data` (bytes): The image file's contents, for an image that is already in memory
- `scale_width` (float): Width scale factor (1.0 = original)
- `scale_height` (float): Height scale factor (1.0 = original)
- `width`, `height` (int pixels, 1 to 100,000): Displayed size. Either may be given alone; not together with the scale factor of the same side. The image's own resolution is taken into account, so `width: 100` draws 100 pixels wide for a 72 dpi image too
- `keep_aspect_ratio` (bool): With both `width` and `height`, fit the image inside that box without distorting it
- `fit_to_cell` (str): Scale the image to the size of its cell: `stretch` fills the cell, `keep_aspect_ratio` keeps the proportions and anchors at the top left, and `centered` keeps the proportions and centres the image. Not with offsets, scale factors, `width` or `height`
- `x_offset`, `y_offset` (int pixels, at most 100,000): Shift within the anchor cell
- `alt_text` (str, at most 255 characters): Alternative text for accessibility. A longer
  text is left out with a `RuntimeWarning`
- `decorative` (bool): Mark the image as decorative, so screen readers skip it
- `url` (str): A link opened by clicking the image (`https://...`, `mailto:...`, `internal:Sheet2!A1`, ...)
- `tip` (str): Screen tip of that link, at most 255 characters (needs `url`)
- `object_movement` (str): How the image behaves when the cells under it move or change size: `move_and_size`, `move_but_dont_size` (Excel's default for images), `dont_move_or_size`, or `move_and_size_after` (for an image in a row or column that is hidden later)

```python
import xlsxturbo
import pandas as pd
from pathlib import Path

df = pd.DataFrame({'Product': ['Widget A', 'Widget B'], 'Photo': ['', '']})
logo = Path('images/widget_a.png').read_bytes()

xlsxturbo.df_to_xlsx(df, "catalog_links.xlsx",
    column_widths={1: 20},
    row_heights={1: 40, 2: 40},
    images={
        # Scaled into the cell, keeping its proportions
        'B2': {'path': 'images/widget_a.png', 'fit_to_cell': 'keep_aspect_ratio'},
        # From bytes, at a fixed size, with a link
        'B3': {
            'data': logo,
            'width': 30,
            'height': 30,
            'x_offset': 4,
            'y_offset': 4,
            'url': 'https://example.com/widget-b',
            'tip': 'Product page',
            'object_movement': 'move_and_size',
        },
    }
)
```

**Supported formats:** PNG, JPEG, GIF, BMP

**Notes:**
- Images are positioned at the specified cell (overlays any existing content)
- Image file must exist; non-existent files will raise an error
- `fit_to_cell` uses the cell's size at the time the image is placed, which includes `column_widths`, `row_heights` and `autofit`
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode

## Textboxes

Add floating text shapes (callouts, annotations) that sit on top of cells. Unknown keys raise errors (both at the top level and inside `font`).

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Region': ['North', 'South'], 'Sales': [120, 95]})

xlsxturbo.df_to_xlsx(df, "report.xlsx",
    textboxes={
        # Bare string - simplest form, default size/style
        'D2': 'Simple note',
        # Dict form with full options
        'E5': {
            'text': 'Q4 target met for all regions',
            'width': 220,
            'height': 80,
            'x_offset': 10,
            'y_offset': 5,
            'font': {
                'name': 'Arial',
                'size': 12,
                'bold': True,
                'italic': False,
                'underline': False,
                'color': '#2C3E50',
            },
            'fill_color': '#ECF0F1',
            'line_color': '#34495E',
            'alt_text': 'Q4 summary callout',
        },
    }
)
```

**Textbox format:**
- Simple: `{'D2': 'Some text'}`
- With options: `{'D2': {'text': '...', 'width': 200, 'font': {'bold': True}, ...}}`

**Available options (dict form):**
- `text` (str, required): Textbox contents
- `width`, `height` (int pixels): Shape size. Defaults are 192 × 120 pixels
- `x_offset`, `y_offset` (int pixels): Shift within the anchor cell
- `font` (dict): Font options - `name`, `size` (points), `bold`, `italic`, `underline`, `strikethrough`, `color` (hex or named)
- `fill_color` (str): Background fill — hex `#RRGGBB` or named color
- `line_color` (str): Border line — hex `#RRGGBB` or named color
- `alt_text` (str, at most 255 characters): Alternative text for accessibility. A longer
  text is left out with a `RuntimeWarning`

Text placement:

- `align_horizontal` (str): `left`, `center` or `right`
- `align_vertical` (str): `top` (default), `middle` or `bottom`; `top_centered`, `middle_centered` and `bottom_centered` also centre the block of text across the box
- `text_direction` (str): `horizontal` (default), `rotate_90`, `rotate_270`, `rotate_90_east_asian` or `stacked`
- `text_link` (str): Show the value of a cell instead of `text`, e.g. `'A1'` or `'Sheet1!$B$2'`. `text` is still required and is stored in the file as the linked text's cached value

Border and fill:

- `line_width` (float): Border width in points, 0 to 1584
- `line_dash_type` (str): `solid`, `round_dot`, `square_dot`, `dash`, `dash_dot`, `long_dash`, `long_dash_dot` or `long_dash_dot_dot`
- `line_transparency` (int): Border transparency in percent, 0 to 100 (needs `line_color`)
- `show_line` (bool): `False` removes the border; not together with the other border keys
- `fill_transparency` (int): Fill transparency in percent, 0 to 100 (needs `fill_color`)
- `show_fill` (bool): `False` leaves the box unfilled; not together with a fill key
- `fill_pattern` (dict): A pattern fill - `pattern` (required; Excel's patterns as `percent_5` ... `percent_90`, `light_downward_diagonal`, `dark_horizontal`, `dashed_vertical`, `small_confetti`, `zigzag`, `wave`, `diagonal_brick`, `horizontal_brick`, `weave`, `plaid`, `divot`, `dotted_grid`, `dotted_diamond`, `shingle`, `trellis`, `sphere`, `small_grid`, `large_grid`, `small_check`, `large_check`, `outlined_diamond`, `solid_diamond`, and the other `light_`, `dark_`, `wide_`, `narrow_` and `dashed_` stripes), `fg_color`, `bg_color`
- `fill_gradient` (dict): A gradient fill - `colors` (required, 2 to 10), `positions` (0 to 100 in ascending order, one per color; optional for 2 to 4 colors), `type` (`linear`, `radial`, `rectangular` or `path`), `angle` (0 to 359, linear only)

Only one of `fill_color`, `fill_pattern` and `fill_gradient` may be given.

Link and placement:

- `url` (str): A link opened by clicking the textbox; `tip` (str) is its screen tip (needs `url`)
- `object_movement` (str): `move_and_size` (Excel's default for textboxes), `move_but_dont_size`, `dont_move_or_size` or `move_and_size_after`

```python
import xlsxturbo
import pandas as pd

df = pd.DataFrame({'Region': ['North', 'South'], 'Sales': [120, 95]})

xlsxturbo.df_to_xlsx(df, "callouts.xlsx",
    textboxes={
        'D2': {
            'text': 'Target met',
            'align_horizontal': 'center',
            'align_vertical': 'middle',
            'font': {'bold': True, 'strikethrough': False},
            'line_color': '#1F4E79',
            'line_width': 1.5,
            'line_dash_type': 'dash',
            'fill_gradient': {'colors': ['#DDEBF7', '#9BC2E6'], 'angle': 90},
            'url': 'https://example.com/targets',
            'tip': 'How targets are set',
        },
        'D10': {
            'text': '(total)',
            'text_link': 'Sheet1!$B$2',
            'show_line': False,
            'fill_pattern': {'pattern': 'light_upward_diagonal', 'fg_color': '#BFBFBF'},
            'object_movement': 'dont_move_or_size',
        },
    }
)
```

**Notes:**
- Textboxes are floating shapes anchored to a cell, not cell-content — they overlay cells without overwriting them
- Works with both `df_to_xlsx` and `dfs_to_xlsx` (global or per-sheet)
- Not available in constant memory mode
