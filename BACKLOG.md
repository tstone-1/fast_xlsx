# Backlog

Planned work that is not scheduled for a release yet. `ROADMAP.md` is the user-facing list of
feature gaps and milestones; this file holds the follow-ups behind them. The upstream issue
numbers refer to jmcnamara/rust_xlsxwriter, and the full account of each is in
`dev-docs/upstream-rust-xlsxwriter.md`.

## Follow-ups from rust_xlsxwriter 0.107.0

- [ ] [#246](https://github.com/jmcnamara/rust_xlsxwriter/issues/246): stream exports to a
  file-like output. Released in 0.107.0 as the `streaming` feature, not enabled here. Measured
  2026-12-21 with a Rust program on Linux (500,000 rows x 8 columns, one sheet, 30 MB file,
  four rotated runs, median):

  | Mode | Total | First byte | Temporary disk | Peak memory |
  |---|---|---|---|---|
  | constant memory to a file-like output (today) | 2.0 s | 2.0 s | 176 MB | 34 MB |
  | constant memory to a path (today) | 1.9 s | 0.56 s | 176 MB | 4 MB |
  | streaming | 1.9 s | 0.003 s | none | 4 MB |

  So it saves no time overall. It removes the temporary disk use and the ZIP held in memory,
  and output starts at once. Python's share (reading the frame, calling `write()`) is not in
  these numbers. Three things to settle before exposing it:
  - Everything stored before the rows (freeze panes, column widths and groups, tab colour, view,
    print scale) must be set before the first row; `finish_sheet` sets it afterwards, and the
    writer then ignores it with a message on stderr only.
  - A failed export leaves a broken partial file in the caller's object, where today nothing is
    written. It therefore needs an option of its own, not a change to `constant_memory`.
  - Each write to the object needs the GIL (about 1,200 writes for the file above).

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
- [ ] Image and textbox `alt_text` over 255 UTF-16 units is left out with a `RuntimeWarning`.
  Comments, charts and tables refuse it; do the same here.
- [ ] `FrameOverlapError` still has `FileError` as a parent for compatibility.

## Housekeeping

- [ ] File the upstream findings that have no visible fault yet, once one is shown: the two
  silent sheet-state fixes, the unescaped alt texts of a table, a total label written beside a
  total function.
