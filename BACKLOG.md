# Backlog

Planned work that is not scheduled for a release yet. `ROADMAP.md` is the user-facing list of
feature gaps and milestones; this file holds the follow-ups behind them. The upstream issue
numbers refer to jmcnamara/rust_xlsxwriter, and the full account of each is in
`dev-docs/upstream-rust-xlsxwriter.md`.

## Waiting for rust_xlsxwriter

- [ ] [#244](https://github.com/jmcnamara/rust_xlsxwriter/issues/244): when the release with
  07ab2acb (the boundary fix) and ccffd93 (no extra marker) is out, open in Excel collapsed
  groups at the final row and column with summaries above or left, and rows 1:2 and columns
  A:B collapsed with summaries above or left. ccffd93 writes no `collapsed` marker for a
  group that starts in the first row or column, so compare each with a workbook Excel wrote
  for the same groups (none exists yet for rows 1:2 or columns A:B). Then drop the final-cell
  refusal in `check_outline_groups` and the extra-marker handling in
  `tests/test_outline_groups.py`.
- [ ] [#246](https://github.com/jmcnamara/rust_xlsxwriter/issues/246): direct row output.
  The maintainer builds it himself, so the fork's API is not the one to compare against.
  When it ships, measure peak temporary disk use and the time to the first byte written to a
  file-like output against `constant_memory=True` on the current release. A save to a path
  still goes through the temporary file and rename in `src/workbook.rs`, so the gain there
  is only the per-sheet temporary files.
- [ ] [#245](https://github.com/jmcnamara/rust_xlsxwriter/issues/245): verify secondary
  bar chart axis scaling in the saved XML before allowing custom secondary axes.

## Features not exposed yet

- [ ] `formula_columns` cache `<v>0</v>` for every formula, so pandas and openpyxl with
  `data_only=True` read 0, even for text, Boolean and error results. The crate can write a
  result (`Formula::set_result`); an option for it would only help if the caller knows the
  results, so it waits for a request.
- [ ] Not possible today: workbook structure protection (the crate writes no
  `<workbookProtection>`).

## Decisions for 2.0, since they narrow released behaviour

- [ ] Decide whether to set `quote_prefix=True` by default for strings starting with
  `=`. Excel can turn them into formulas on F2 + Enter. The 1.x default stays unchanged.
- [ ] Dates from 1900-01-01 to 1900-02-28 are written as text, while Excel stores them as
  serials 1-59 (`tests/excel_native/dates_1900.xlsx`). Writing serials would show them as
  dates but with Excel's wrong weekdays and differences across 1900-02-29. Changing it
  changes 1.x output, so it is a 2.0 question, if at all.
- [ ] Image `scale_width` / `scale_height` and the pixel offsets and sizes of images, textboxes
  and charts have no upper bound in keys that 1.14.2 already had. A huge scale is very slow and
  an object can be anchored past the last column. The new keys are capped at
  `MAX_OBJECT_PIXELS`.
- [ ] Image and textbox `alt_text` over 255 UTF-16 units is dropped by the crate without an
  error. Comments refuse it.
- [ ] `FrameOverlapError` still has `FileError` as a parent for compatibility.

## Checks in Excel still owed

- [ ] Dynamic arrays after Excel recalculates. `tests/test_array_formulas.py` reads the XML
  only, and no workbook in `tests/excel_native/` has an array formula. Export a spill formula
  with a clear range and again with a blocked cell, open both in Excel, then clear the
  obstruction and reopen; compare with workbooks Excel wrote for the same formulas. Also
  check that the zeros cached in a fixed array are recalculated on open. This verifies the
  `#SPILL!` and result claims in `docs/formulas.md`.

## Housekeeping

- [ ] File the upstream findings that have no visible fault yet, once one is shown: the two
  silent sheet-state fixes, the unescaped alt texts of a table, a total label written beside a
  total function.
