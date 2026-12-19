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

## Housekeeping

- [ ] File the upstream findings that have no visible fault yet, once one is shown: the two
  silent sheet-state fixes, the unescaped alt texts of a table, a total label written beside a
  total function.

## Tests

- [ ] With the [rust_xlsxwriter I/O fix](https://github.com/jmcnamara/rust_xlsxwriter/commit/cc2f38855438267220a7c9835e838d9b6faa8c00),
  let a `constant_memory` sheet create its temporary file, then force a row flush to fail.
  Exercise both a flush triggered by writing the next row and one triggered by the final
  save. In each case, check that Python raises `FileError` with the underlying OS error
  and that an existing destination file stays byte-for-byte unchanged.
- [ ] `TestSaveReleasesTheGil` (`tests/test_concurrency.py`) reported 1.07x on hosted Windows
  on 2026-12-18, for a commit that changed only `ci.yml`. The test times the same work on one
  and on four threads, best of three each, and needs more than 1.25x (`parallel < serial *
  0.80`). Reference runs: about 1.00x with the GIL held, about 2.33x with it released. The
  failure message then says "The archive write is not running without the GIL", but a low
  ratio can also come from a regression in the detach, a runner with too few cores, other
  load on the runner, a slow or busy disk, build instrumentation, or noise.
  - On failure, print all six timings with median and spread; the available cores, the CPU
    affinity and any CPU quota; CPU time against wall time; OS, Python version and build
    configuration.
  - Print `parallel / serial` in the failure message to match the JUnit ratio and the
    0.80 threshold. Label `serial / parallel` separately as speedup. Correct the triage
    example in `AGENTS.md`: 0.449 s parallel and 0.481 s serial give a ratio of 0.93
    and a speedup of 1.07x.
  - Later, split it in two: a functional test that checks another Python thread makes
    progress while the native write runs, and a performance test for how well parallel
    exports scale. Keep the 1.25x threshold until then.
