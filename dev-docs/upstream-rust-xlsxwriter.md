# rust_xlsxwriter: upstream defects and name validation

Moved verbatim from the repository-root `AGENTS.md`, which keeps a one-line index entry for each section. Read the section before working in its area.

## Upstream defects belong upstream — file them

**When rust_xlsxwriter is what is wrong, report it to jmcnamara/rust_xlsxwriter.** Not
instead of the local workaround, but alongside it: work around the defect so users are not
holding a corrupt file, then file the report so the workaround has an end. This is the
standing rule for this repository, and it was learned the expensive way.

The case that established it: a `data_bar` conditional format beside a sparkline on one
worksheet made rust_xlsxwriter emit unbalanced `<ext>` elements, and Excel reported the
workbook as damaged. xlsxturbo refused the combination from 1.0.0 and **carried that guard
across two upstream releases without anyone filing an issue.** When it was finally reported
as [#185](https://github.com/jmcnamara/rust_xlsxwriter/issues/185) on 2026-08-15, jmcnamara
acknowledged it within two hours, fixed it the same evening and released 0.98.1 the next
morning. The whole cost of the workaround was the cost of not asking. He also said outright
in that thread: report anything else you hit here so it gets fixed.

What makes a report land, from the one that worked:

- **A reproducer that needs no Excel.** Counting `<ext>` opens against closes in the
  generated XML shows the defect in a `println!`, so the maintainer can see it without
  opening a workbook or trusting your description of what Excel said.
- **Controls in the same program.** Each feature alone was printed beside the broken pair.
  That is what establishes the defect is in the combination rather than in either feature,
  and it is the difference between a report and a complaint.
- **Say what you measured and stop there.** The report proposed the sibling-`<ext>`
  structure as what it took the intent to be, and said the maintainer would know better.
  Do not assert a cause in his code you have not read.

**Pin the defect in a test that fails when it is fixed**, if the workaround makes it
unreachable from Python. That was `tests/upstream_defect.rs` — driving rust_xlsxwriter
directly, asserting the bug was *still present*, with a control so a worse regression could
not be misread as the known one. It went red on the 0.98.1 bump exactly as designed, which
is what triggered the guard's removal in 1.1.2. Delete such a file with the workaround; its
whole job is to be the thing that notices.

**The second workaround is also gone, one day after it was filed:**
[#186](https://github.com/jmcnamara/rust_xlsxwriter/issues/186) (2026-08-16) —
`Workbook::define_name` panicked on a name whose local part is empty (`""` or `"Sheet1!"`),
at `defined_name.name.chars().next().unwrap()`, `workbook.rs:1578` in 0.98.1 — was fixed in
0.98.2 (2026-08-17), which returned
`ParameterError("Name '' cannot be empty in Excel")` — 0.99.0 says `Name cannot be blank`
instead, so do not quote that string from here. The screen in `apply_defined_names` is gone,
and `Cargo.toml` carries an exact floor rather than `0.98`, because the guard's absence is
what makes the floor load-bearing.

That check — whether the crate's message is as good as the guard's — is worth keeping as
the removal criterion, and here the answer had two halves. The crate reports the **local**
part, so it says `Name ''` for both `""` and `"Sheet1!"` and cannot identify which
`defined_names` key a caller got wrong. What saves it is the `map_err` already wrapping the
call, which puts the caller's own key back in front:
`Failed to define name 'Sheet1!': Parameter error: 'Name '' cannot be empty in Excel'.`
`test_empty_defined_name_error_names_the_offending_key` pins that half specifically, because
it comes from xlsxturbo and not from the crate.

An independent review of that draft before filing caught three over-claims and asked for
two controls, and every one of them was right: **the controls decide whether a report is
about the thing you say it is about.** `"Sheet1!1abc"` (invalid but non-empty local part →
proper error) is what turns "empty names panic" from an assertion into a measurement, and
`"!MyName"` separates an empty local part from an empty sheet qualifier. The cut claims were
"the one input that falls through to a panic" (never measured to be the only one) and a
statement about pyo3 panic handling made from memory rather than from a test. Review the
draft against the packet of what you actually ran, not against what you believe.

**Closed: [#213](https://github.com/jmcnamara/rust_xlsxwriter/issues/213)** (2026-10-19) --
since 0.100.0 a failed temporary file is `XlsxError::TempFileError(String)`, which drops the
`io::Error`; `set_tempdir()` returned `IoError` with its kind in 0.99.1. So
`convert::temp_file_failure` sets no `errno`, and a temporary folder the process may not
write raises `FileError` where everything else raises `FilePermissionError`. Pinned in
`tests/upstream_defect.rs`, which names what to change when it goes red.

Fixed upstream in `4966f122f2` (2026-10-20, not yet released): the variant is now
`TempFileError(PathBuf, std::io::Error)` and `source()` returns the `io::Error`. Measured on
Windows against that commit: a missing folder gives `NotFound`, a write-denied folder
`PermissionDenied` (`raw_os_error` 5, a Win32 code), through both `set_tempdir()` and
`add_worksheet_with_constant_memory()` with `TMP` pointed at the folder. `posix_errno` maps
by `kind()` on Windows, so the planned switch to `FileFailure::from_io` yields
`FilePermissionError` there too. A file given as the folder reports `NotFound` on Windows, not
`NotADirectory` as on Unix. The issue stays open until we report back.

Released in 0.101.0 (2026-10-20) and taken the next day: `temp_file_failure` maps the
`io::Error` through `FileFailure::from_io`, `tests/upstream_defect.rs` is deleted, and
`tests/test_file_permission.py::TestRefusedTempFolder` covers the refused folder (an `icacls`
deny for Everyone on Windows, `chmod 0o555` on POSIX). Reverting the mapping turns that test
and the `ENOENT` assertion in `tests/test_constant_memory.py` red.

**Closed by rust_xlsxwriter 0.103.0, which quotes the name (`'TRUE'!`);
`tests/test_attribute_escaping.py::TestBooleanSheetNameIsQuoted` pins it.** The record below
is the state before that release.

**Was open, fixed upstream but not released: a sheet named `TRUE` or `FALSE` with
`autofilter=True` gives a workbook Excel cannot open** (measured 2026-11-13, xlsxturbo 1.13.1
on rust_xlsxwriter 0.102.0, any letter case). `quote_sheet_name` does not quote a boolean
sheet name, so the hidden filter name is written as
`<definedName name="_xlnm._FilterDatabase" ...>TRUE!$A$1:$B$4</definedName>`. Excel through
COM refuses the file (`Unable to get the Open property of the Workbooks class`). Controls in
the same run opened: sheet `Data` and sheet `RC1` (written as `'RC1'!`) with the autofilter,
and sheet `TRUE` with no filter and with a `table_style`. The autofilter is the only place
where the crate builds a sheet reference for us; chart and sparkline ranges are strings the
caller writes. The fix is upstream commit `0c034f85b` (2026-11-08, "utility: add boolean
values to sheet quoting rules"), one commit after `v0.102.0`; no issue was filed for it.
At the time nothing here guarded or tested it; the plan was to take the release that carries
the commit and add a test that reads the definedName back (`'TRUE'!`), which is what 0.103.0
and `TestBooleanSheetNameIsQuoted` did.

**Closed by rust_xlsxwriter 0.103.0: #216 and #217.** The release escapes all three cases
below; `tests/test_attribute_escaping.py` and
`tests/test_table_headers.py::TestHeadersTheWriterNowEscapes` pin the escaped output, and
`unwritable_table_header` keeps only its length rule. The paragraphs up to the one on
#221 record the state on 0.102.0 and the main-branch measurements before the release.

**Filed as #216 and #217, both fixed upstream before 0.103.0: three more ways
rust_xlsxwriter 0.102.0 writes a workbook Excel cannot open** (measured and filed 2026-11-13).
[#216](https://github.com/jmcnamara/rust_xlsxwriter/issues/216) is case 1 below,
[#217](https://github.com/jmcnamara/rust_xlsxwriter/issues/217) is cases 2 and 3. Each report
carries a program that saves to a buffer, reads the part back with the `zip` crate and prints
the offending XML, so it needs no Excel. Found by writing 2083 workbooks through xlsxturbo 1.13.1
(45 string-taking options x 50 hostile strings) and opening each in Excel through COM, then
confirmed with a program that drives the crate alone: 13 cases refused by Excel, 6 controls
opened, and the crate returned `Ok` for all 19.

1. *A control character in a string the crate writes as an XML attribute gives XML that is
   not well-formed.* U+0001, U+000B, U+001F, U+0000, U+FFFE and U+FFFF each did it in: sheet
   name, table column header, data-validation titles and messages, hyperlink URL and internal
   link, font name, number format, a `containing` conditional format, textbox alt text and
   font, image alt text. The same characters in a cell value are written as `_x0001_` and
   open (the control). **Released in 0.103.0; before that, fixed upstream, not released:**
   #216 was closed 2026-11-15 by commit
   `da60a0138` ("xmlwriter: escape control characters in attributes and urls"), changelog
   entry `0.102.1`. On 2026-11-15 the issue's program against main `1bd0291fa` found no raw
   U+0001 in any part, and Excel 16.0 build 20527 through COM opened all seven files, where
   the same program on `=0.102.0` gave six refusals and the cell control opening. That test
   covered U+0001 in the six places of the report only. The same commit adds the null
   character to the `SheetnameContainsInvalidCharacter` text, so U+0000 in a sheet name
   becomes an error rather than an escape (read from the diff, not run).
2. *A table column header holding a tab or a carriage return* is written raw into
   `<tableColumn name="...">`, where attribute normalisation turns it into a space, so the
   name no longer matches the header cell. A line feed is written as `&#xA;` and opens (the
   control). A header that is literally `_x000D_` fails for the same reason from the other
   side: the cell is escaped to `_x005F_x000D_`, the attribute is not. A header of 256
   characters is accepted by the crate and refused by Excel; 255 opens.
3. *A sheet named `_x000D_` with an autofilter*, and a table named `_x000D_`. The sheet
   without the filter opens.

**2 and 3 are released in 0.103.0; before that, fixed upstream, not released:** #217 was closed 2026-11-15 by commit
`a94fc21cf` ("xmlwriter: escape tabs, CRs and _xHHHH_ strings in more places"), changelog
entry `0.102.1`, which also adds an error for a column name over 255 characters. On
2026-11-15 the report's headers plus both case-3 workbooks were built against main
`a94fc21cf` and `=0.102.0` and opened with `scripts/excel_open_check.ps1` in Excel 16.0
build 20527: 0.102.0 had 10 of 13 refused, with the line-feed control, 255 `x` and 127 emoji
opening; main opened all 11 files it wrote and returned `Err` for 256 `x` and 128 emoji.
Read back through COM, every main table column name equals its header cell, code point
for code point (tab, CR, CR LF, `_x000D_`, `_x000d_`, `a_x0041_b`), the table named
`_x000D_` keeps that name, and the `_x000D_` sheet keeps its filter.

**On 0.103.0 the next paragraph is history: the guard keeps only its length rule (the
paragraph after it).** The realistic one for xlsxturbo is 2: a DataFrame column name with a
tab or `\r\n` in it and a `table_style`. Before 0.103.0 that one was guarded:
`unwritable_table_header` (`src/parse/tables.rs`), called from
`reject_unwritable_table_headers` in `apply_frame_features`, refused the table with a
`ConfigurationError`; `tests/test_table_headers.py` covered it, and replacing the call's `?`
with a discarded result reddened 13 of its 32 tests. It could not escape instead of
refusing: the header string we pass is used for both the cell and the attribute, and the
two need different escaping. 1 and 3 were not guarded; the crate update closed them.

With 0.103.0 the guard keeps only its length rule: the release writes every other header
it refused in the form Excel opened on main `a94fc21cf`, and
`tests/test_table_headers.py::TestHeadersTheWriterNowEscapes` pins that form. The length
rule stays for its message, which names the sheet and the column; the crate's own error
for it names only the table's position.

1 and 3 reach users of xlsxturbo 1.x through ordinary options, measured 2026-11-19 on
0.102.0: U+0001 in `sheet_name`, a `header_format` `font_name`, a `column_formats`
`num_format`, a validation `input_title` or a textbox `alt_text` each leaves one part that
is not well-formed XML; `sheet_name="_x000D_"` and `table_name="_x000D_"` are written raw.
`tests/test_attribute_escaping.py` pins the 0.103.0 output for all of them, plus the quoted
`'TRUE'` in the autofilter's defined name (upstream `0c034f85b`). It fails on 0.102.0 by
design, and goes green with the crate update alone, with no guard in xlsxturbo.

What the guard's rules were measured as, crate alone, opened in Excel: every C0 character
tried except the line feed fails (U+0000, U+0001, U+0009, U+000D, U+001F), as do U+FFFE and
U+FFFF; U+007F and U+0085 open. The escape shape is `_x` + four hex digits of either case +
`_`; `_X000D_`, `_x00G0_`, `_x000D` and `_x0000D_` open. The length limit is 255 UTF-16 code
units: 127 emoji open, 128 do not. What Excel itself writes into the attribute for such a
header, built through COM and saved: `a_x0009_b` for a tab, `a_x000d_b` for a CR, `a_x000a_b`
for an LF, `_x005f_x000D_` for the literal text `_x000D_`, and it cuts a 256-character header
to 255. Remove a rule from the guard only when a crate release writes that header in a form
Excel opens.

Checked and found clean in the same session: the crate's sheet-name quoting against Excel's
own for 6293 names (every string of 1 to 3 characters over `ABCEFRTXZ0159_.- é` plus 180
patterns). Excel quotes four names the crate does not: `TRUE`, `FALSE` (above) and two with
an Arabic-Indic digit, which Excel opens unquoted. The crate quotes 20 names Excel leaves
bare, which is harmless. Two traps in that harness: the crate sorts `definedName` entries by
name, so pair them with sheets by `localSheetId`, never by position; and the many refusals
for `formula_columns`, `defined_names` values and `num_format` in the first run are invalid
input, not defects.

**Closed by rust_xlsxwriter 0.103.0: [#221](https://github.com/jmcnamara/rust_xlsxwriter/issues/221).**
In 0.103.0 `save()` runs `prepare_save()`, the save-time checks, before `File::create(path)`
(read in the crate source; its changelog cites #221). That covers the checks, not an error
while the parts are written, so the rule at the end of this paragraph stands. The rest of
the paragraph is the report as filed.

**Filed as #221 (2026-11-17): a failed `Workbook::save(path)` leaves a 0-byte file and
replaces a workbook that was at that path.** `save()` calls `File::create(path)` before `save_internal()`, and
the save-time checks (duplicate table names, a chart series naming a missing sheet) run
inside it. Measured on 0.102.0 and main `e6476c5`: 5437 bytes before, `Err(NameReused)`,
0 bytes after. `save_to_buffer()` is not affected, and `save_to_writer()` returns these
errors before it writes. **xlsxturbo is not affected and must stay that way:** `src/workbook.rs`
saves through `save_to_writer()` into a temporary file and renames it on success. Do not
replace that path with `Workbook::save()`, also not after #221 is closed without reading
what the fix covers: a check moved before `File::create` does not help an error that occurs
while the parts are written.

**Exposed as `pivot_tables` on rust_xlsxwriter 0.103.0.** `src/apply/pivot.rs` always passes
the frame's header texts with `set_field_names()`, refuses an empty or (without case) repeated
column name and an anchor inside a written frame before the save, and works under
`constant_memory`. What was re-run against the release, on 2026-11-19 with Excel 16.0 build
20625 through `scripts/excel_open_check.ps1 -NoDialog`: four workbooks written by xlsxturbo
with `pivot_tables` opened, namely a basic pivot table on a new sheet, the same with
`constant_memory=True`, a pivot table on the frame's own sheet beside a table named
`PivotTable1`, and a frame with a column named `Sum of Volume` beside a value field on
`Volume`. The basic one was reported `REFUSED ... RPC_E_CALL_REJECTED` in two of three runs:
that is Excel busy refreshing the table on load, not a refusal, and the script now retries
it and reports a call still rejected as `BUSY`. **The full set of branch probes below was
not re-run against the release.**

Measured the same day through the same script, outside the pivot work: a `decimal`
validation bound of `1e308` and of `1.7976931348623157e308` (the largest double) was refused
by Excel on open, while `9.99999999999999e307` opened; a `whole_number` validation with
`min` 10 and `max` 0 opened.

**Pivot tables shipped in rust_xlsxwriter 0.103.0 (2026-11-18) as `PivotTable` and
`Worksheet::add_pivot_table()`; PR [#220](https://github.com/jmcnamara/rust_xlsxwriter/pull/220)
was closed and the feature landed separately. The findings below were measured on the branch
(`238bc5b`, then `30147bb`), before the release.**
The branch at `238bc5b` was probed with about 130 workbooks, each opened in Excel 16.0 build
20527 with the dialog text read. Normal use works (all 36 combinations of layout, field shape
and grand totals). Inputs that saved with `Ok` and got Excel's repair prompt: two source
headers with the same name, also when they differ only by case and when the pivot table uses
neither; a blank header; a header cell that is a formula, a boolean or a rich string (written
as `<cacheField name="">`); a filter field that moves the table body below the last row; a
source range past the grid; a pivot table placed on a worksheet table; first and last source
column swapped (panic in a debug build). A pivot table on a chartsheet is dropped without an
error. Three things matter for xlsxturbo in particular, whatever the final API looks like:

- *The header row is read from the worksheet's in-memory cells at save time.* Superseded at
  `30147bb` by `set_field_names()` (the first item of the re-run below), which xlsxturbo
  always calls. On `238bc5b` a source on a constant-memory worksheet could not be used: the header row is flushed and its strings are
  `InlineString`, so every field lookup fails with "doesn't match a header in the source
  data".
- *Column names come from the DataFrame, so duplicate and empty names are ordinary input
  here.* xlsxturbo now refuses both before the save with a `ConfigurationError`
  (`src/apply/pivot.rs`); whether the released crate also refuses them was not re-run.
- *A pivot table over a table is refused by Excel, and one over other cells shows `#SPILL!`.*
  xlsxturbo writes tables by default paths (`table_style`), so placement needs a rule. The
  rule taken: an anchor inside any written frame is refused before the save; a table body
  that grows into a frame below or beside the anchor is not checked (see the placement item
  of the re-run below).

**Re-run at `30147bb` (2026-11-17, the branch squashed to one commit after the maintainer's
fixes).** Debug and release builds give the same output and nothing panics. The inputs that
got the repair prompt are now handled. An error from `add_pivot_table()` or `save()`:
duplicate headers (also by case, and a number `1` beside a string `"1"`), a blank header, the
first body row below the last row, a source past the grid, a pivot table whose first cell is
on a worksheet table, a chartsheet as the place of the pivot table, swapped rows or columns, a
source with only a header row, a repeated value field name. Written and correct in Excel: a
formula, boolean or rich string header. 36 workbooks that still save were opened in Excel 16.0
build 20527 in two runs: every one opens with alerts off, and `scripts/excel_open_check.ps1`
found no dialog for any of them. Each pivot table was refreshed and read back.
What that showed:

- *A constant-memory or low-memory source needs the new `PivotTable::set_field_names()`.*
  Without it `save()` returns an error that names the method; with it the file is written, also
  on a second save, and Excel fills the table. The crate does not read the cells of such a
  sheet, so the names are not compared with them. `["A", "B", "C", "D"]` with row field `A`
  over headers `Region, Item, Volume, Month` saves with `Ok`, and Excel shows an empty pivot
  table (range `A3:C20`, no cells), with and without a value field; the two controls with the
  right names are filled. xlsxturbo knows the DataFrame's column names, so it must pass exactly
  those. On an in-memory sheet a mismatch is an error.
- *Excel accepts a duplicate or blank header when the names stored in the file are valid.*
  Supplied names `Region, Item, Volume, Month` over the cells `Region, Item, Volume, Item` open,
  and Excel names the fourth field `Item2`; over a blank cell it is `Field4`. A formula header
  that calculates to an existing name gives `Item2` too. So the repair prompt at `238bc5b` came
  from the repeated or empty `cacheField` names in the file, not from the cells.
- *A formula header takes the formula's stored result as the field name.* With the default
  result that is `0`: a field given by the real header text fails at `save()` with "doesn't
  match a header", and two such headers fail as a duplicated header `0`. When the file is
  written, Excel calculates the formula and uses that text.
- *A number header is known to the crate by its plain value and to Excel by its formatted
  text.* `1000` with format `#,##0.00` is `1000` in the crate and `1,000.00` in Excel. A boolean
  header is `TRUE` on both sides.
- *The placement checks cover the first column of the pivot table, from its first cell down
  to the first body row, at the time of `add_pivot_table()`.* A source comment says so: the
  full size is not known before Excel refreshes. All of these save with `Ok` and show `#SPILL!`
  in Excel: a worksheet table one row below the first cell, two pivot tables side by side (A3
  and B3), a pivot table in the last column or the last row, and a sheet renamed to the source
  sheet's name after the pivot table was added on its own data. A merged range added after the
  pivot table is not checked either; the one tried (A3:B3) did not disturb the table. Placement
  still needs a rule here.
- *A chartsheet can be the source.* Cells written to a chartsheet are not saved, the pivot
  table saves with `Ok`, and the refresh in Excel fails with "Reference isn't valid".
- *Accepted by Excel as written:* headers that differ only by a trailing space (two fields), a
  300-character header, a header with `& < " ' >`, one field as row and value field. A
  protected pivot sheet still opens with an empty table that cannot refresh. The `u16` count of
  pivot tables is not changed, as the maintainer said.

Three method notes from this run. Reading a pivot table back through COM: with alerts off, the
refresh on load had not run two seconds after `Workbooks.Open` for most files, so `TableRange2`
was one cell and the field names were the ones stored in the file; call `RefreshTable()` first,
then read. `excel_open_check.ps1` printed `REFUSED ... RPC_E_CALL_REJECTED ... no dialog, the
workbook loaded` for a workbook that Excel was still refreshing; that line was not a refusal.
The script now retries a rejected call and reports one still rejected as `BUSY`, with exit
code 2 ("could not check").
And the first wrong-names case differed from its control in two things (the names and a
missing value field), which an independent read-only review found; the claim held only after
both controls were added.

Two method corrections came out of an independent read-only review of those findings, and
both generalise. A COM "refused" is not yet a repair prompt, which is why
`scripts/excel_open_check.ps1` now reads the dialog. And a case that differs from its
control in two things proves nothing about either: three of the first cases needed a second
control before the claim held.

**Historical findings against 0.105.0. See [0.106.0](#rust_xlsxwriter-01060) for the current checks.**

- **#232, `insert_chart()` refuses `Polynomial(6)` and `MovingAverage(4)`**, although the crate documents 2-6 and 2-4 (`(2..6)` and `(2..4)` in `Chart::validate()`). `src/apply/charts/series.rs` caps a trendline `order` at 5 and `period` at 3. After the fix, raise both caps by one, with the docs page and `types.py` comments. Fixed on `main` on 2026-12-06 (commit a169f87, not released yet): a moving-average period is 2-255 there, and the crate also refuses a period of the series length or more when it knows the length, because Excel then shows no trendline. When the caps are lifted, add that length check here too: xlsxturbo always knows the row count.
- **#233, `Formula::new()` strips a trailing `}` from every formula**, so `={1,2,3}` is written as `{1,2,3` and Excel shows its repair prompt. `formula_columns` had written such a template broken since 0.9.0. `types::whole_formula` appends a second `}` for the writer to strip, in formula columns, validation formulas and conditional-format formulas. `TestFormulaEndingInAnArrayConstant` pins the written text, so it fails with a doubled brace once the writer is fixed; delete the function then.
- **#234, zero-height rows.** The centred fit underflowed in 0.105.0. Fixed in 0.106.0 and exposed as `fit_to_cell="centered"`.
- **#235, six error messages print `{num_rules}` or `{name}` literally** (icon set rule count, VBA name). xlsxturbo checks the icon count itself, so its users never see the first; it does not set VBA names.

**Found 2026-12-06 while adding `page_setup`, confirmed in the 0.105.0 source, filed the same day and open since, each with a gap or refusal here that goes when the fix is released:**

- **#236, first page number.** In 0.105.0 the number went into the flag `useFirstPageNumber`. Version 0.106.0 writes `firstPageNumber` separately, so `page_setup` now exposes it.
- **#237, `set_header()` / `set_footer()` rewrite a long code after an escaped ampersand**: `&&[Page]` is written as `&&P`, which prints "&P" and not "&[Page]", because the codes are replaced with plain `.replace()` calls. `escaped_long_code` in `src/extract.rs` refuses such a header or footer.

**Found 2026-12-06 while adding `sheet_view`, measured with a Rust program against 0.105.0:**

- **#238 (filed 2026-12-06, open), `set_first_tab(true)` keeps a hidden sheet hidden and writes `firstSheet` pointing at it.** The setter's comment says "First visible worksheet cannot be hidden", but it tests `self.selected`, which `set_hidden` has just cleared, instead of `self.first_sheet`; XlsxWriter's `set_first_sheet()` unhides the sheet. `extract_sheet_view` refuses `hidden` with `first_tab`; lift that refusal when the fix is released.

Not filed yet:
- **A hidden first sheet is unhidden at save without a word** when no other sheet is active: `set_active_worksheets` calls `set_active(true)` on sheet 0, which sets it visible. Documented behaviour of Excel's model, not a defect, but silent; `workbook::reject_sheet_state_conflicts` refuses it before the save. Several sheets with `set_active(true)` likewise keep `tabSelected` on all of them while the last becomes `activeTab`.
- **`set_view_page_layout()` and `set_freeze_panes()` are written side by side** (`view="pageLayout"` and a frozen `<pane>`), although Excel offers no frozen panes in page layout view. Refused by `workbook::reject_sheet_view_freeze_conflicts`.

**Found 2026-12-06 while adding `properties` and `protection`, read in the 0.105.0 source, measured in the written XML and, for `vt:r8`, in Excel, not filed yet:**

- **`utility::hash_password` hashes UTF-8 bytes and uses the byte count.** Keep printable ASCII only. See the [Excel checks](#rust_xlsxwriter-01060).
- **#239 (filed 2026-12-06, open): `docProps/custom.xml` writes a `vt:r8` through Rust's `Display` for `f64` (`custom.rs`, `write_vt_r_8`), which never uses an exponent, and Excel refuses the long form.** `1e300` becomes a 301-digit integer and `-0.0` becomes `-0`. Measured in Excel for Mac on 2026-12-06: a workbook opens when the number is written with at most 22 characters (`1e21`, `-1e20` and `1e-20`, 22 each; `0.12345678901234568`, 19; `1.2345678901234568e20`, 21) and shows the repair prompt "We found a problem with some content" at 23 or more (`1e22`, `-1e21`, `1e-21`, 23 each; `1.2345678901234567e-7`, written as `0.00000012345678901234566`, 25; `1e100`, `1e300`, `1e-100`). The same file with the element edited by hand to `1E+22` opens, so it is the long plain form Excel refuses, not the value. `properties` refuses a float whose written text, computed as the crate computes it, is longer than 22 characters (`MAX_PROPERTY_REAL_TEXT` in `src/extract.rs`), and writes `-0.0` as `0`. The fix upstream would be to write an exponent form, as `{:E}` or Excel's own `1E+22`, for such numbers; lift the refusal when it is released. Python XlsxWriter writes `1e+22` for the same value. Lift `MAX_PROPERTY_REAL_TEXT` when the crate writes an exponent.
- **#240 (fixed on main in af9a3ff, still present in 0.105.0): `HyperlinkBase` is written without the `_xHHHH_` escaping every other text property gets** (`app.rs`, `write_hyperlink_base`, against `escape_attribute_escapes` for the title in `core.rs`). A literal `_x0041_` in the title is written as `_x005f_x0041_`, so Excel shows it as typed; in `hyperlink_base` it is written raw, and Excel decodes it: measured 2026-12-08 in Excel for Mac against rust_xlsxwriter `main` at 3f11e68 (still unescaped there), `https://x/_x0041_/` reads back as `https://x/A/` through AppleScript (`value of document property "Hyperlink base"`), while the title `T_x0041_T` in the same file reads back as typed. Before 0.106.0, `properties` refused a `hyperlink_base` holding `_x`, four hex digits and `_`.
- **`ProtectionOptions::contents` is read for chart sheets only**; a worksheet always gets `sheet="1"`. xlsxturbo writes no chart sheets, so `protection` has no `contents` key.
- **No workbook structure protection.** The crate has `Workbook::read_only_recommended()` but nothing that writes `<workbookProtection>`, so `protection` is per sheet only.

**Found 2026-12-06 while adding `table_options`, read in the 0.105.0 source (`table.rs`, `worksheet.rs::add_table`) and measured in the written XML, not filed yet:**

- **Named totals leave `@` unescaped in the header reference.** Excel calculates the intended total and adds the escape itself. See the [Excel checks](#rust_xlsxwriter-01060).
- **A custom total formula is copied as given**, while `TableColumn::set_formula` runs `escape_table_functions()` to store `@` as `[#This Row],`. `table_options` refuses an `@` that is an operator (`unescaped_at_sign` in `src/extract.rs`): one outside a string, outside a quoted sheet name (`'my@sheet'!A1`, with `''` for a quote) and not escaped by a `'` inside brackets. An `@` in a quoted sheet name is taken, because `Formula::new` only prefixes future functions and the formula reaches the cell and `<totalsRowFormula>` unchanged (pinned in `tests/test_table_options.py`).
- **A column given both a total label and a total function gets the label in its cell and a mixed table part, without a word.** `add_table` tests the label first and writes only the label into the cell. In the table part, `write_column` writes `totalsRowLabel` and leaves out `totalsRowFunction`, but for a custom function it still writes `<totalsRowFormula>` beside the label, since that element depends on the function alone (`table.rs` ~1383-1406). Refused in `extract::table_column_total`.
- **A total function or label on a table without `set_total_row(true)` loses its cell, not its attributes.** `add_table` writes the total cells only with the total row on, while `write_column` still writes `totalsRowLabel` or `totalsRowFunction` (and `<totalsRowFormula>` for a custom function) beside `totalsRowShown="0"` (`table.rs` ~1343-1406). Refused at extract time.
- **A total cell is written with no format, and the table's way to give it one formats every data cell too.** `add_table` writes each total cell with the column's `TableColumn::set_format` format or the default; that format is then put on every data cell of the column (`update_cell_format`), replacing the date formats the cells were written with, and the table part gains a `dataDxfId`. `write_frame` instead sets the format of the total cell alone with `Worksheet::set_cell_format` after the table is added, for `sum`, `average`, `max` and `min`; the data cells, `styles.xml` and the table part stay byte-identical (`TestTotalCellFormat`). Not a defect, so not filed.
- **Every total formula gets the cached result 0** (`<v>0</v>`); the workbook asks for a full calculation on load, so Excel shows the real total, but pandas and openpyxl with `data_only=True` read 0. Documented in `docs/tables.md`.
- **The alt texts (`set_alt_text`, `set_alt_text_title`) are written without the `_xHHHH_` escaping the table name and the total label get.** `table_options` refuses `_x`, four hex digits and `_` in them, and control characters in both texts and labels.
- **The crate's own doc for `set_total_label` says Excel reports a table as corrupt when a total-row cell is overwritten by a later write.** `table_options` refuses a cell-addressed write into the total row (`apply::reject_total_row_writes`).
- **Not exposed:** `set_header_row(false)` (with `header=False` xlsxturbo writes no table at all, so it would be a second way to say the same thing), `TableColumn::set_formula` (calculated columns; `formula_columns` writes its formulas beside the table, not in it), `TableColumn::set_format` (it would replace the format of every data cell of the column, including the date formats xlsxturbo writes, and duplicates `column_formats`) and `TableColumn::set_header` (the header is the frame's column name; `cells` already rewrites a header text).

A draft is audited independently before it is posted (stated 2026-12-06). The audit of these four changed all of them: a first sentence that named the wrong function as the source of the error, a proposed fix that would still have broken a bare `{1,2}`, an "expected" result that the suggested change would not have produced, and a second place with the same mistake (the VBA name messages). Each audit finding was checked against the source or by a run before it went into the text; two that could not be measured here were left out.

## Name validation is ours now — upstream has drawn its line

On 2026-08-21 the rust_xlsxwriter maintainer closed the validation half of
[#189](https://github.com/jmcnamara/rust_xlsxwriter/issues/189#issuecomment-5368521583): he cannot
replicate Excel's name rules maintainably, so the crate reverted to a simple rule set plus a "keep
names simple, test in Excel if in doubt" note, and said so directly — *"Other libraries that wrap
`rust_xlsxwriter` may need a stricter validation but I think that is up to them."* Duplicate-name
comparison got the same answer: no case folding, out of scope.

**So the crate's checks are a foot-gun guard, not a specification, and they are not going to move
closer to Excel.** The two screens below stop being temporary workarounds waiting for an upstream
fix and become the layer xlsxturbo owns. That is a change of intent, not of code — read the removal
criteria in their doc comments with this in mind.

**What exists today is asymmetric on purpose.** `reject_reference_shaped_name`
(`src/workbook.rs`) **refuses** a defined name Excel would read as a cell reference, because
silently renaming one leaves every formula pointing at a name the workbook no longer defines.
`sanitize_table_name` (`src/parse/tables.rs`) **rewrites** a table name instead, since nothing
references it. Preserve that split in anything new: rename what nobody points at, refuse what
somebody might.

**Taken: `Cargo.toml` pins `0.99.0` (2026-08-23), the release of every #189 fix.** The rename
`XlsxError::TableNameReused` -> `NameReused` cost nothing, as predicted — we name neither variant.
Three things the bump did change, and only the last needed code:

- The crate now refuses cell-reference-shaped *defined* names itself.
  `reject_reference_shaped_name` was kept anyway, on the criterion in its doc comment: the crate
  reports the unqualified name only (`Name error for 'Q1'` for both `"Q1"` and `"Sheet1!Q1"`),
  while ours names the `defined_names` key the caller wrote and suggests a replacement.
- Calls that used to succeed now raise — a `defined_names` key holding a character Excel forbids
  (`My-Name`, `Total$`), a logical constant, a reserved `_xlnm.*` name. Every one of them wrote a
  workbook Excel objects to, so the change is a fix, but it is still a behaviour change and the
  CHANGELOG says so.
- **The crate's message for an empty defined name moved** (`Name '' cannot be empty in Excel` ->
  `Name cannot be blank`), reddening the three tests that pin it. That is the standing cost of
  having deleted our own screen for #186: those assertions are pinned to a message no test here
  controls. Re-pin them on a bump; do not reinstate the screen.

**A collision between a table name and a defined name is now a pre-check, not a save failure.**
0.99.0 enforces Excel's rule that the two kinds must be unique against each other, but from inside
`Workbook::save` — and `save_workbook` maps everything from there to `FileFailure`, so the caller
was told their *file* had failed, in a message naming neither the sheet nor the option. Measured,
with the pre-check disabled: `FileError: Failed to save workbook to '...': Name 'Sales' has already
been used in this workbook.` The general shape is worth carrying: **a library that validates at
save time will have its errors classified by whatever the save layer assumes**, so every new
save-time rule upstream adds is a candidate for a pre-check here.

**`claimed_table_name` (`src/convert.rs`) owns the gate that decides whether a sheet claims a name
at all** — a style requested, a header row, at least one data row, `constant_memory` off. Both
pre-checks call it, because a pre-check that guessed the gate differently would refuse workbooks
that save cleanly. It sits beside `apply_frame_features`, the code it mirrors.

⚠ **`sanitize_table_name` silently mangled names Excel accepts — measured 2026-08-21 end to end
through the shipped 1.2.0 wheel, half fixed the same day.** It branches on `is_alphanumeric()`,
which is the predicate upstream abandoned for exactly this reason: a combining mark is not
alphanumeric, so it became `_`.

| `table_name=` | written into the workbook |
|---|---|
| `Verkäufe` in NFD (`Verka` + U+0308) | `Verka_ufe` |
| `ไม่` Thai, tone mark U+0E48 | `ไม_` |
| `हिन्दी` Hindi, virama U+094D | `हिन_दी` |
| `がくせい` in NFD (U+3099) | `か_くせい` |

Controls in the same run behaved: ASCII `Sales`, NFC `Verkäufe`, `日本語` and NFC `がくせい` all
survived byte for byte, and `Q1` became `_Q1` as designed. Excel accepts every one of the mangled
inputs, there was no warning, and NFD text reaches a caller routinely.

**The fix taken was NFC normalisation before the screen** — the smallest of the three candidates,
because it repairs the mangling without widening what is *accepted*. It closes the first and
fourth rows of that table and not the second or third: Thai and Hindi marks have no precomposed
form, so those names are still rewritten. `marks_without_a_composed_form_are_still_rewritten` pins
that, deliberately, so the remaining gap is a decision on record rather than a surprise — and so
that widening the allowlist later goes red instead of passing silently. **NFC and not NFKC**:
NFKC folds `U+FF21` FULLWIDTH A to ASCII `A`, which would turn a name Excel treats as distinct
into the cell reference `A1` and then into `_A1`. `compatibility_forms_are_not_folded` is that
control.

**Closing the rest means inverting the allowlist to a denylist, and that direction needs the
mirror audit** — not "does it still catch the bad names" but "what does it now accept that it used
to rewrite?". Upstream's own flip in that direction moved 962,590 code points from rejected to
accepted, which only an enumeration against a real validator could size. Do not take that step from
reading.

**The proptest cannot see this, and the reason is worth transplanting.**
`sanitized_table_names_are_always_valid` asserts
`sanitized.chars().all(|c| c.is_alphanumeric() || c == '_')` — the same predicate
`sanitize_table_name` branches on. It is the writer agreeing with its own reader, so it holds by
construction for every input `".*"` can generate and would keep holding if the predicate were
wrong in any direction. A property that restates the implementation is not a test of it. The
oracle a name check needs is external: Excel, or a fixed table of names measured against Excel.

**A crate bump will not fix this either**, because the mangling happens in xlsxturbo before
rust_xlsxwriter is called. `sanitize_table_name` is an allowlist, and therefore *stricter* than the
crate's new denylist for exactly the characters at issue — the crate would accept every input in
that table. Confirmed by the 0.99.0 bump, which changed none of it.

⚠ **The mirror of that gap: the allowlist must stay at least as WIDE as the crate's denylist, or a
name we rewrite is still refused.** A sanitized name goes straight to `Table::set_name`, so
anything the crate rejects that we do not repair becomes a hard error on a name the caller expected
us to fix. Two were found that way against 0.99.0 and are now screened —
Excel's logical constants, and a reference with trailing text (`R2D2`) — and the check is
mechanical: read `utility::check_name` in the crate version being pinned and account for each of
its rules. `.` and `?` and the invalid-character list already become `_`; a backslash likewise; the
reserved `_xlnm.*` names cannot survive, since the `.` is rewritten; the 255-character cap and the
empty name are handled by the sanitizer's own tail.

**If a stricter layer is built, do not derive the rules from Excel's documentation** — it is wrong
about several common characters, `?` and `€` among them. Excel's own name validator is scriptable
and answers in a fraction of a second per name, and it rejects names that a clean file load
accepts, so it is the better of the two oracles. The measured character surveys behind that claim
are in the #189 thread.

## Zip compression level — measured before exposing it

rust_xlsxwriter 0.100.0 added `Workbook::set_zip_compression_level(1..=9)`; the default
is 6. xlsxturbo exposes it as `compression_level` since 1.12.0; the measurement through
xlsxturbo is on `docs/performance.md`. The crate only prints a warning to stderr for a
level outside 1 to 9 and keeps 6, which is why `extract_compression_level` validates it.
Measured 2026-10-19 on Windows
against the crate directly, not through xlsxturbo: a seeded 10-column frame (ints,
floats, 20 repeated strings, unique ids), `save_to_buffer`, levels interleaved, median
of 9 rounds after a warmup.

| level | save, 100k rows | save, 500k rows | size vs level 6 |
|------:|----------------:|----------------:|----------------:|
| 1 | 232 ms | 1444 ms | +57% |
| 3 | 302 ms | 1804 ms | +8% |
| 5 | 391 ms | 2273 ms | +0.4% |
| 6 (default) | 503 ms | 2889 ms | 7.96 MiB / 40.0 MiB |
| 7 | 746 ms | 4162 ms | -4% |
| 8 | 2040 ms | 10534 ms | -5% |
| 9 | 1139 ms | 5905 ms | +0.1% |

Level 1 halves the save; level 5 saves about a fifth of it for a file 0.4% larger. 9 is
faster than 8 and no smaller than 6, so it is never the right choice for this data. The
save is roughly 58% of a `df_to_xlsx` call (the GIL-release measurement in
`finish_workbook`), which predicted that level 1 would cut a whole call by about a third.
Measured through xlsxturbo it cut `df_to_xlsx` by 28% and `csv_to_xlsx` by 34%: the
estimate was close for the CSV path and a little high for the DataFrame path, where reading
values out of the frame takes a larger share.

## Custom ribbon UI is not exposed — xlsxturbo writes no macros

rust_xlsxwriter 0.104.0 added `Workbook::add_custom_ui()`, which stores ribbon XML in the
workbook. Checked 2026-11-23 and decided against exposing it. Ribbon controls call VBA
callbacks, and xlsxturbo writes `.xlsx` only, never a macro-enabled `.xlsm`
(`docs/migrating.md`), so a ribbon written by xlsxturbo would show buttons that do
nothing. The release adds the variant `XlsxError::CustomUiError`; both matches on
`XlsxError` (`temp_file_failure` in `src/convert.rs`, `save_failure` in
`src/workbook.rs`) end in an `other =>` arm, so a new variant compiles and reaches the
user through the crate's own message. Reconsider only if xlsxturbo ever writes VBA
projects.

## rust_xlsxwriter 0.106.0

The [published diff](https://github.com/jmcnamara/rust_xlsxwriter/compare/v0.105.0...v0.106.0)
was checked against both crate archives on 2026-12-13. The registry checksum of 0.106.0 is
`aaa3476bc9f6fa85789163b4f7ee65b25c984aa1d5f5db19a48371c8fa72174f`.
The original manifest and packaged sources match tag `v0.106.0` at
`bef76c7f2974fda473b12aa07ea17394f4b12000`. The 18 commits were unsigned.
No build script, dependency, feature or `utility::check_name` change.

- #232: order 2-6 and period 2-255. Check the point count for plain ranges.
  Multi-area and structured formula references have no known length here.
- #233: pass formulas straight through, including fixed and dynamic arrays.
  Keep Excel's separate validation and conditional format restrictions.
- #235: icon count validation remains local for context. #237: count escaped
  long codes at full length and shorten only unescaped ones.
- #238: `set_first_tab(true)` now unhides a sheet. Keep refusing contradictory
  visibility and first-tab requests so neither option is silently lost.
- #239 and #240: finite custom floats use up to 15 significant digits and
  exponent notation. Literal escapes in hyperlink bases are now protected.
- #231 and #241: see the outline comparison below.

**Excel for Mac 16.115.2 checks, 2026-12-13.** Synthetic files, with a known good file
and a mismatched XML closing tag as controls for the repair prompt. Check the workbook
name before querying Excel. For selection probes edit only `activeCell` and `sqref`.
Replacing a reference across the entire XML also moved a data cell and caused a repair.

- #234 and #236: page layout showed the centred picture, header and footer pictures and
  page 37. A zero-height row did not overflow. First page numbers 1, 37 and 65535 read
  back unchanged, omission gave Auto (-4105). All six picture slots coexisted with a
  comment and a worksheet picture. Forcing `&L&&L&G` past the writer left `&&G` in Excel.
  Refuse escaped section markers on a header or footer with pictures.
- Excel honoured the first visible tab independently of the active sheet and distinguished
  hidden from very hidden. Frozen selections retained their active cell and full range,
  including B2:D5 across a B3 freeze. A window origin C8 with B3 frozen put the panes
  at C8, B8, C3 and B3. A scrolling origin D20 became A20 with only rows frozen and
  D1 with only columns frozen. Keep the two origin checks.
- A sheet protected directly by the crate with `Täst` stayed protected after Excel tried
  the same password. ASCII worked, as did protecting and unprotecting in Excel with `Täst`.
  `Worksheet::protect_with_password` explicitly supports ASCII only. Keep the validation.
  This is outside the documented input range, so no upstream bug report is needed.
- All ten built-in text properties survived an Excel save at 256 and 32768 characters,
  and custom values at 256, 1024, 32767 and 32768. A separate cell confirmed the save.
  Custom names were not tested. Uppercase `_X0041_` stayed literal in `hyperlink_base`.
- Named sums returned 42 for 35 and 7 under `cost@site`, `@site`, `@`, `a@@b`, `test@`,
  `@a@b`, `a@b` and `@When` beside `When`. Excel added the apostrophe escape itself.
  Wide columns showed the date maximum as `2025-03-07 00:00:00` and the sum as `$30.00`.
  A narrow date column and a number indented 250 at width 100 showed hashes.
- [#245](https://github.com/jmcnamara/rust_xlsxwriter/issues/245): With series [3, 4, 7] and [300, 400, 700] on separate axes, the secondary bar
  value axis had the x2 title but maximum 800, the automatic result, despite x2 maximum
  1200 and y2 maximum 1400. A column chart showed the y2 title and 1400. Keep
  `secondary_axis=True` available for bars but refuse custom secondary axes.
  In the chart XML the secondary `valAx` lacks a maximum and the hidden `catAx`
  carries 1400. A second probe set min, max and log base on both horizontal axes.
  The primary value axis kept all three and the secondary dropped all three.
  `initialize_bar_chart` types x2 as Category. The axis swap moves the title,
  but `write_scaling` still checks the original type. Python XlsxWriter 3.3.1
  wrote SecondY and 1400 together on the secondary value axis.
  On 2026-12-19 the same Rust reproducer on 0.106.0 with only the
  [chart fix](https://github.com/jmcnamara/rust_xlsxwriter/commit/572ee64829b4fd88781babce193ca060446b9d4c)
  restored min 10, max 1200 and log base 2 on the secondary `valAx` in
  `xl/charts/chart1.xml`. The primary kept 1, 12 and 2 in both builds.
- Actual F2 and Enter keystrokes converted `=1+1`, `001` and `TRUE` to a formula returning
  2, the number 1 and a Boolean. With `quote_prefix=True` all three stayed text.

## The check of #232-#239 against `main` (2026-12-08)

The [0.106.0 changelog](https://github.com/jmcnamara/rust_xlsxwriter/blob/v0.106.0/CHANGELOG.md)
lists #231 through #243 as fixed. The release was published on 2026-12-13. The checks
below describe 0.105.0 and upstream development commits.

The issues: #233 (trailing `}` stripped), #234 (image underflow), #235 (`{num_rules}`), #236 (`useFirstPageNumber`), #237 (`&&P`), #238 (hidden first tab), #239 (`vt:r8`). Each has a cap, refusal or workaround here (`types::whole_formula` for #233) that goes with the fix; only the #233 and #239 pin tests go red against 3f11e68.

All eight fixes were checked against rust_xlsxwriter `main` at 3f11e68: a reproducer per issue built against `main` (debug build) and against 0.105.0 as the control, the files opened in Excel for Mac with `bin/excel-recovery-probe.sh` from agent-memory, and xlsxturbo's suite run in a scratch worktree with a `[patch]` to that commit. The 0.105.0 files for #233, #234 and #239 drew the repair prompt; the `main` files for #234, #236, #237, #238 and #239 opened. The suite had 11 failures, all pin tests of the old #233 output (the `}}` from `whole_formula`) and #239 output. #239's fix writes `vt:r8` with an exponent and 15 significant digits, as Excel stores it: `0.12345678901234568` becomes `0.123456789012346`, which goes in the changelog of the release that takes it.

The data validation example of #233 still drew the prompt with the brace written correctly, which is Excel's rule, not the crate's: Excel refuses an array constant anywhere in a data validation formula (`=A2={1}`, `=OR(A2={1,2})`, `=A1={1}+0`, `=SUM({1,2})>A1`) and in a conditional format rule formula (`=A2={1}`, `=OR(A2={1,2})`), and in a formula threshold (`<cfvo type="formula">`: `MAX({1,2})` in a colour scale, `MIN({1,2})` in a data bar; icon thresholds use the same element and were not measured), while `=A2>0` and `MAX(A1:A3)` open and worksheet formulas with array constants open. xlsxturbo 1.15.1 wrote both; `types::has_array_constant` now refuses them, ignoring braces inside `"..."` literals and `'...'` sheet names. The correction was posted on #233.


## rust_xlsxwriter 0.107.0

The [published diff](https://github.com/jmcnamara/rust_xlsxwriter/compare/v0.106.0...v0.107.0)
was read in full, tests and doc comments aside, on 2026-12-21, the day of the release. The registry
checksum is `aa9eb129d2e27b0ae98885cabe9e6389acfd98c31181294552828b0c6907a248`, and the
packaged sources match tag `v0.107.0` at `57d33da3c8a215a08f68e876441549e63235c869`. The
26 commits were unsigned. No build script, no new required dependency (`log` is optional), no
`utility::check_name` change, and no `unsafe`, process, network or environment access added.

113 workbooks written by the published 1.17.0 wheel and by a build on 0.107.0 (16 chart types
with nine series settings, combined charts, outlines, formulas) differed in 16 files, each
one a fix listed below. Excel 16.0.20625 on Windows gave the answers about behaviour.

- #244, outlines: only the summary row or column carries `collapsed`. Where the grid has no
  such row (rows 1:2 with the summary above, 1048575:1048576 with it below), 0.107.0 writes no
  marker, while Excel marks the outermost row of the group itself. Excel reads the same levels
  and hidden rows from both files, and `Outline.ShowLevels` expands and collapses both, so
  `row_groups` accepts these groups.
- **A collapsed column group ending on XFD stays refused, for a new reason.** The writer stores
  XFC:XFD as one `<col min="16383" max="16384">`, and `Outline.ShowLevels(0, 2)` then leaves XFD
  hidden. With the same file edited to one `<col>` per column it expands, with or without the
  marker, so the marker is not the cause. A file Excel wrote itself, with the summary on
  the left, stores one element and has the same fault. It is Excel's, not the crate's: nothing to file.
- #245, bar charts: `x2_axis` is the secondary value axis and keeps minimum, maximum, major unit,
  log base and number format; `y2_axis` is the hidden category axis. Read back in Excel. A bar chart
  combined with a line chart still gets its secondary axes from the line chart's own type, so an x2
  maximum lands on a category axis and has no effect: `apply_axes` refuses both there.
- cc2f388: a failed write to the constant-memory temporary file is an `XlsxError::IoError`.
- #247: `<c:marker>` now follows `<c:spPr>` in scatter series, as the schema requires. Excel
  opened the old order without a repair prompt.
- XlsxWriter #1244: no `_xlfn.` inside a quoted sheet name.
- Not used here: streaming mode (#246) and the `log` feature.

## Outline groups: two crate defects

Measured 2026-12-11; neither changes what Excel shows.

`row_groups` and `column_groups` call `group_rows`, `group_rows_collapsed`, `group_columns` and `group_columns_collapsed` of rust_xlsxwriter 0.105.0. Their output was compared with workbooks Excel 16.0.20625 wrote for the same groups (`tests/excel_native/outline_*.xlsx`). Two differences come from the crate: the first is filed as #241, the second was already fixed on `main`.

- **No `outlineLevelRow` / `outlineLevelCol` for groups one level deep.** `set_grouped_row` and `set_grouped_column` raise the sheet's recorded maximum level only in the branch for a row or column that already had settings; a fresh one gets level 1 without it. So a sheet whose deepest group is one level deep has no `outlineLevelRow="1"` in `<sheetFormatPr>` (`outlineLevelCol` the same), where Excel writes it. Two levels or more are recorded correctly, because every level-2 row passes the other branch. Excel 16.0.20625 draws the level buttons and collapses and expands the groups the same either way (screenshot and COM, 2026-12-11).
- **The collapsed marker ignores the summary position.** `group_rows_collapsed` always sets `collapsed="1"` on the row after the group. With `group_symbols_above(true)` (`summary_rows_below=False`) Excel puts it on the row before the group. Excel draws the `+` on the row above anyway and ignores the stray marker, also when that row is the summary row of an open group below (measured with groups 9:10 collapsed and 12:14 open). Columns have the same code path with `group_symbols_to_left`, not measured. Fixed in 52fd572 (2026-12-06), released in 0.106.0: it adds the marker on the row before the group and keeps the one after it; the pin test goes red with the release that has it.

In 0.106.0 the one-level maxima match Excel. Set the summary side before grouping
in `start_sheet`, since `group_symbols_above` cannot update rows already flushed to disk.
For rows 9:10 with the summary above, both export modes now mark row 8 as Excel does
and also mark row 11. For columns C:D with the summary left the writer marks B and E.
`tests/test_outline_groups.py` compares the rows with Excel's fixture and accounts for
the extra trailing marker explicitly.

The extra marker also causes a boundary error in 0.106.0, filed separately as
[#244](https://github.com/jmcnamara/rust_xlsxwriter/issues/244) after #231. On fresh worksheets,
`group_symbols_above(true)` followed by `group_rows_collapsed(1048574, 1048575)`
returns `RowColumnLimitError`. So does `group_symbols_to_left(true)` followed by
`group_columns_collapsed(16382, 16383)`. Both calls succeed one position earlier.
The writer marks `last + 1` before checking the summary side. Keep the final-cell
restriction until the writer can omit that marker for these summary positions.
No visible Excel defect was observed for the extra marker inside the grid.

Upstream commit 07ab2acb fixes #244 at the sheet boundary. A standalone check
passed both last-row and last-column calls and both controls one position earlier.
For rows 9:10 with summaries above, the saved XML at that commit still marks rows 8 and 11.

Upstream commit ccffd93 (2026-12-14) removes the extra marker. A standalone program
built against it and against the v0.106.0 tag gave, for rows 9:10 with summaries above,
a marker on row 8 only (0.106.0: rows 8 and 11), and for columns I:J with summaries to
the left, a marker on column 8 only (0.106.0: columns 8 and 11). A constant-memory
sheet gave the same rows. The default below and right output is the same in both builds.
For rows 1:2 with summaries above, ccffd93 writes no `collapsed` marker at all, where
0.106.0 marked row 3. These results come from the saved XML; the files were not opened
in Excel. Check the boundary and the extra marker separately when upgrading.

## Chart titles and combined scatter charts

Reproduced with rust_xlsxwriter 0.105.0 and af9a3ff in standalone Rust programs.
With 0.106.0 the column conversion saturates and the chart parser rejects malformed
coordinates. Keep the explicit errors for invalid sheet references and the child
chart validation for option context. The debug-only arithmetic check is gone.
`combined_scatter_checks_x_values_and_preserves_literal_titles` exercises both
profiles through the writer, including the saved title text and X formulas.

- [#242](https://github.com/jmcnamara/rust_xlsxwriter/issues/242) - `ChartRange::new_from_string` slices a lone sheet quote in `'!A1` and panics.
  In release builds `Sheet1!A0`, `Sheet1!A4294967297` and `Sheet1!CRXQ1` all link to A1.
  In debug builds the column arithmetic overflows even for `!CRXQ1`, which release builds display literally.
  Test both profiles when revisiting `chart_name`. A linked title and a literal title need separate controls.
- [#243](https://github.com/jmcnamara/rust_xlsxwriter/issues/243) - `insert_chart` rejects a standalone scatter series without categories but accepts the same series
  combined with a column chart and writes `!$A$1` for its X range. Validate the child before combining.
  Excel for Mac 16.115.2 opened both the incorrect combined chart and the wrapped title without
  a repair prompt. Check the formulas in `xl/charts/chart1.xml` as well as opening the workbook.

## Pivot table preflight

- *Pivot tables are `pivot_tables`, on rust_xlsxwriter 0.103.0's `PivotTable`: read the branch findings before changing `src/apply/pivot.rs`* -- the field names are always passed with `set_field_names()` (wrong ones give an empty table), and the crate checks placement in the first column only. The crate compares names and captions with the header cells only at the save, which would surface as `FileError`: `plan_pivot_tables` therefore refuses a cell-addressed write into a pivot source's header row and a caption equal to a column name; a new save-time pivot rule upstream needs the same pre-check.
