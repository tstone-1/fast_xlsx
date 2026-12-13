# Backlog

Planned work that is not scheduled for a release yet. `ROADMAP.md` is the user-facing list of
feature gaps and milestones; this file holds the follow-ups behind them. The upstream issue
numbers refer to jmcnamara/rust_xlsxwriter, and the full account of each is in
`dev-docs/upstream-rust-xlsxwriter.md`.

## Waiting for a rust_xlsxwriter release

Each item has a cap, refusal or workaround here that goes when the fix is released and past
the three-day wait.

- [ ] #232, fixed on `main` (a169f87): raise the trendline caps in
  `src/apply/charts/series.rs` (polynomial `order` to 6, moving-average `period` to 255), and
  refuse a period of the row count or more, since Excel then shows no trendline.
- [ ] #233: remove `types::whole_formula` and the test that pins the doubled brace.
- [ ] #234: offer the centred fit-to-cell image mode.
- [ ] #235: nothing to lift; re-pin the messages that quote `{num_rules}`.
- [ ] #236: add `first_page_number` to `page_setup`.
- [ ] #237: accept an escaped ampersand before a long header code (`escaped_long_code`).
- [ ] #238: allow `first_tab` on a sheet that is hidden afterwards, if the crate unhides it.
- [ ] #239: lift `MAX_PROPERTY_REAL_TEXT` (a float custom property over 22 characters).

## Needs a look in Excel before it can be decided

Opening without a repair prompt is checked for every option. What Excel displays is not. Each
point below is refused or capped today, and a person has to look at a sample before the
refusal is lifted or an upstream issue is filed.

- [ ] `sheet_view`: `top_left_cell` beside frozen panes; `freeze_panes_top_left_cell` scrolling
  an axis that is not frozen; a `selection` inside the frozen area.
- [ ] `sheet_view`: that the active sheet, the hidden sheets and the first tab show as written.
- [ ] `protection`: whether Excel unprotects a sheet whose password has non-ASCII characters
  (the crate hashes UTF-8 bytes). If yes, lift the printable-ASCII rule; if no, file it.
- [ ] `properties`: whether Excel decodes `_X0041_` with a capital X in `hyperlink_base`;
  whether property texts over 255 UTF-16 units are kept (the limit is a choice, not a
  measurement).
- [ ] `table_options`: whether a named total on a header that contains `@` computes
  (`SUBTOTAL(109,[cost@site])` opens). If it does not, file it; if it does, lift the refusal.
- [ ] `table_options`: that totals on date and currency columns read as dates and currency.
- [ ] Formats: how `indent` of 250 renders. Charts: a secondary axis on a bar chart (refused).
- [ ] Text such as `=1+1`, `001` or `TRUE` is written without Excel's quote marker
  (`tests/excel_native/text_lookalikes.xlsx` has it). Unmeasured: whether F2 + Enter in
  Excel turns such a cell into a formula, number or Boolean. Writing `Range.Formula` back
  through COM cannot tell, because it converts Excel's own marked cells as well; it needs a
  person or real keystrokes. If it converts, decide whether strings starting with `=`
  should get the marker by default (a change of output, so 2.0) or the docs keep pointing
  at `quote_prefix=True`.
- [ ] Dates from 1900-01-01 to 1900-02-28 are written as text, while Excel stores them as
  serials 1-59 (`tests/excel_native/dates_1900.xlsx`). Writing serials would show them as
  dates but with Excel's wrong weekdays and differences across 1900-02-29. Changing it
  changes 1.x output, so it is a 2.0 question, if at all.
- [ ] `formula_columns` cache `<v>0</v>` for every formula, so pandas and openpyxl with
  `data_only=True` read 0, even for text, Boolean and error results. The crate can write a
  result (`Formula::set_result`); an option for it would only help if the caller knows the
  results, so it waits for a request.

## Features not exposed yet

- [ ] Rows and columns: hidden rows and columns outside an outline group, default row height,
  `hide_unused_rows`. Outline groups are `row_groups` and `column_groups`.
- [ ] Array and dynamic array formulas, and `ignore_errors` for the green error triangles.
- [ ] Header and footer images in `page_setup` (`&G` is refused until then).
- [ ] Not possible today: workbook structure protection (the crate writes no
  `<workbookProtection>`).

## Decisions for 2.0, since they narrow released behaviour

- [ ] Image `scale_width` / `scale_height` and the pixel offsets and sizes of images, textboxes
  and charts have no upper bound in keys that 1.14.2 already had. A huge scale is very slow and
  an object can be anchored past the last column. The new keys are capped at
  `MAX_OBJECT_PIXELS`.
- [ ] Image and textbox `alt_text` over 255 UTF-16 units is dropped by the crate without an
  error. Comments refuse it.
- [ ] `FrameOverlapError` still has `FileError` as a parent for compatibility.

## Housekeeping

- [ ] Time the cell writer properly. `write_py_value_with_format` now reports what each value
  was written as (for the total-row format). A six-run interleaved comparison of a 200,000-row
  export showed no slowdown larger than the noise; the benchmark suite has not been run on it.
- [ ] File the upstream findings that have no visible fault yet, once one is shown: the two
  silent sheet-state fixes, the unescaped alt texts of a table, a total label written beside a
  total function.
