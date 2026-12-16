# Test environment, coverage and property tests

Moved verbatim from the repository-root `AGENTS.md`, which keeps a one-line index entry for each section. Read the section before working in its area.

  **A declared version range is only supported at the end CI installs.** pip resolves to the
  newest allowed, so `pandas>=2.3.3,<4` means pandas 3 on every leg and pandas 2 never. Since
  1.1.0 a fourth `python-test` leg installs `requirements-test-pandas2.txt`, which **layers**
  the main file (`-r requirements-test.txt`) and overrides only the pandas ceiling — never
  restates the list, which would be a fifth copy of it. `tests/test_ci_config.py` fails if
  that file stops layering, gains a package, stops being referenced by a workflow, or outlives
  its reason (the pandas range narrowing back to one major). It was scoped to pandas while
  that was the only dependency whose range spanned two majors, with the note that a second
  one would need its own leg and nothing would notice on its own.

  polars became the second on 2026-10-13 (`polars>=1.44.2,<3`, leg file
  `requirements-test-polars1.txt`), and the guard now notices: `OLDER_MAJOR_LEGS` in
  `tests/test_ci_config.py` maps each two-major dependency to its layered file, and
  `test_every_two_major_range_has_a_leg` compares that table with the bounded ranges in
  `requirements-test.txt` in both directions. It reads only requirements that have a
  ceiling, so `numpy` and `pyarrow`, which have none, are outside it.

  How the gap was found is the transferable part: the local `.venv` had pandas 3 while
  `requirements-test.txt` said `<3`, so **local runs and CI had not been testing the same
  library for weeks** and everything was green on both. The usual assumption here — that the
  local environment is a strict superset of CI — was simply false, in the direction nothing
  checks.

  **Dependabot must never scan an older-major leg file.** Its pip entry uses
  `increase-if-necessary`, which keeps the floors in `requirements-test.txt` but widens a cap
  as soon as a release falls above it, and a leg file is nothing but such a cap. PR #77
  changed `pandas<3` to `<4`, which would have turned the pandas 2 leg into a second pandas 3
  leg. It was closed with `@dependabot ignore this major version`, a hold stored on GitHub
  and visible nowhere in the repo, and the same change came back as #87 three weeks later.
  Each leg is therefore listed under the pip entry's `exclude-paths`, and
  `test_older_major_legs_are_excluded` fails if one is missing. Close any such PR; never merge
  it. GitHub's options reference documents `exclude-paths` with an npm example only, so if a
  PR for a leg file ever arrives again, the exclusion does not work for pip.

  That guard exists because the same bug landed three times in two days: `tests/test_docs_site.py` imported `yaml` (declared in `dev`, broke three CI jobs); fixing those three left a **fourth** copy of the list in `release.yml`'s smoke-test job, which failed the v0.19.0 release after every wheel had already built; and the guard's first run found `numpy` imported by `tests/test_core.py` and never declared anywhere — working only because pandas pulls it in. A comment saying "remember the other copies" was the fix after the first, and it did not survive a day.

- **The release workflow must smoke-test every published wheel on a runner of its own architecture, not a representative subset.** All five legs install the wheel and run the full suite before the publish job. Two of them existed only from 1.1.0 onward: Linux `aarch64` and macOS `x86_64` are cross-compiled and had no hosted runner when the pipeline was written, so they shipped untested for every release before that. The runners are `ubuntu-24.04-arm` and `macos-15-intel` — note `macos-13`, the old Intel image, has been retired, so check the current label before assuming. Each leg asserts the platform tag of the wheel it downloaded; without that a mistyped `wheel-artifact` installs some other wheel twice and two green legs read as coverage. `tests/test_stability_policy.py` compares the build matrix and the smoke-test matrix in both directions and ties them to the table in `docs/stability.md`, so a new build target cannot be published untested and a leg naming a non-existent artifact fails locally rather than after every wheel has built.

## Coverage, and why the obvious command lies

`python scripts/coverage_report.py` (add `--html` for a browsable report). It needs
`rustup component add llvm-tools-preview`; everything else is in the dev extras.

**Do not use `cargo llvm-cov` on its own to judge this codebase.** It reports **26%** and
shows every `src/apply/*.rs` file at 0%, which reads as an untested library and is false —
those paths are covered thoroughly from the Python suite, on the other side of the FFI
boundary. The script instruments both the Rust test binaries *and* the extension module,
runs both suites, and merges the profiles: 92.96% of lines in the Rust core, 100% of the
Python layer. `cargo-llvm-cov` is deliberately not a dependency, because its `report`
subcommand takes no extra `--object` and the extension module is exactly that; the script
drives `llvm-profdata`/`llvm-cov` directly instead.

The script installs an instrumented extension into the venv, and a later test or benchmark
run would measure it without any check noticing, so it ends, on failure as well, by
rebuilding with plain `maturin develop --release` and prints `[OK]` or `[WARN]` saying which
build is installed; `tests/test_coverage_script.py` holds it to that.

**There is no threshold, in CI or out, and adding one would be a regression.** A coverage
target gets met by tests that execute lines without asserting anything. The CI job is
informational: it publishes the table to the job summary and uploads HTML. It can still fail,
and a failure means the measurement broke, never that coverage fell.

Two filtering caveats the numbers depend on: `tests/`, `src/parse/proptests.rs` and
`src/parse/boundaries.rs` are excluded as test code, but the `#[cfg(test)] mod tests` *inside*
`src/parse/mod.rs` cannot be — `llvm-cov` has no sub-file filter — so that row means "the
tests in this file all ran", not anything about the parsers.

## Property tests

`src/parse/proptests.rs`. Three rules that are the difference between a property and a
decoration, each learned by writing one that failed the test:

- **State it as an equivalence, not an implication.** "A prefix pattern matches a string
  starting with the prefix" is satisfied by an implementation matching *everything*. Each
  pattern property asserts equality with the `str` method it claims to implement.
- **Check the generator can reach the failing case, by mutating the code.** A property over
  all printable ASCII stayed green when the guard it defends was deleted: the discriminating
  inputs were one in seventy thousand of that space. Narrow the alphabet until a near-miss is
  common, and where the case is nameable, write a second property whose generator *is* the
  case.
- **`".*"` generates short strings.** A property asserting a 255-character cap never entered
  the truncation branch. Anything about a length boundary needs a generator that straddles it.

`proptest-regressions/` is gitignored, against the usual advice: mutation-testing the suite
makes proptest save a seed for every property that correctly went red, describing code that no
longer exists. Promote a genuine failing case to a named test instead — it states the input
where a reader can see it.

## Replacing a dependency: run both side by side before the old one goes

`chrono` became unmaintained (RUSTSEC-2026-0543, `cargo audit --deny warnings` red on `main`)
and was replaced on 2026-11-17 by `src/parse/civil.rs`. A date crate decides which CSV cells
become dates, and that is output the stability policy covers, so "the tests still pass" was
not the bar. The bar was: no input gives a different result. What made that checkable:

- **A second date crate was not the replacement.** xlsxturbo needs three things: is this
  year-month-day a date, which day number is it, and does a text match one of ten fixed
  patterns. jiff's years end at 9999 where chrono's end at 262142, and its parser has none of
  chrono's leniencies, so it would have supplied two functions and changed results. The
  leniencies are not documented anywhere as a list; they were read from chrono's
  `format/parse.rs` and `format/scan.rs`: white space of any kind is skipped before every
  number, a number has one digit or more, `%Y` takes four digits or any count after a sign,
  `%.f` matches nothing without a `.`, uses nine digits and drops the rest, second 60 is a
  leap second, and a space in the pattern matches no space at all (`2024-01-1510:30:00` is a
  datetime).
- **The comparison ran with the old crate still in the build**, as a test module that called
  both and compared `f64::to_bits`: every year-month-day from year -262146 to 262145 with
  months 0 to 13 and days 0 to 32 (191,491,529 valid dates), 899,496 combinations of hour,
  minute, second and nanosecond, 43 million timestamps including both ends of the range, and
  80 million generated texts under all ten patterns. No difference.
- **The first text generator was nearly useless and its own count showed it.** It built texts
  from random parts and 128,214 of 40 million matched a pattern, so the accepting side of
  the parser was hardly run. The second generator starts from a pattern, fills it with valid
  numbers and changes about one part in eight; 18 million of 80 million matched. The test
  asserts both counts (more than 10 million accepted, more than 10 million refused), so a
  generator that only produces refusals fails.
- **14 mutations of the new code were declared with the test each should fail, and all 14
  failed it**, among them a third digit for the month, no 400-year rule, no space skip, a
  lost leap second, one more year in the range and a truncating division for timestamps
  before 1970.
- **The comparison cannot stay, because the old crate has to leave the lockfile for the audit
  to pass.** So each rule got a named test in `civil.rs` first, and the same mutations plus
  five more ran against those: 18 of 19 failed, and the survivor was a range check no caller
  can reach, which then got its own test. Do the mutation run twice, once per oracle; the
  second run is the one that says what protects the code from now on.

A date pattern added to `DATE_PATTERNS_*` or `DATETIME_PATTERNS` with a field other than
`%Y %m %d %H %M %S %.f` never matches; `every_pattern_in_use_is_one_this_module_reads` fails
for it.

## A stale build fails the suite

**`tests/test_build_is_current.py` fails when the built extension is older than any tracked Rust source, `Cargo.toml`, `Cargo.lock` or `pyproject.toml`.** A stale `.so` does not error, it measures the wrong code with full confidence: on 2026-09-02 a whole review ran against 1.3.0 code believing it was HEAD, and a later gate run blamed a timing test for what was the build. CI builds immediately before pytest, so the test only ever fires locally, where `maturin develop --release` is the answer. A `git checkout` that touches a `.rs` file trips it on purpose. `pyproject.toml` is compared against the installed `.dist-info/RECORD` rather than the extension file, because cargo never reads it: after a `pyproject.toml`-only change `maturin develop --release` compiles nothing and leaves the extension's mtime alone.

A comment-only edit to `Cargo.toml` trips it as well, and `maturin develop --release` did not clear it (observed once, 2026-11-10): cargo judged the crate fresh and left the extension's mtime alone. `cargo clean -p xlsxturbo --release` and a rebuild cleared it. It recurred on 2026-12-06, when a process outside the session rewrote `Cargo.toml` and `Cargo.lock` with unchanged content after the build; touching a `.rs` file and rebuilding cleared it too. The failure message now names the `cargo clean` step. A dev-dependency-only update to `Cargo.lock` also triggers this check. Cargo can rebuild the tests and still reuse the older extension. Run `cargo clean -p xlsxturbo --release` before `maturin develop --release` in that case.

## Reading a workbook back is not opening it in Excel

**The suite checks output with openpyxl and by reading the XML. Neither parses a value the way Excel does, so a workbook Excel refuses can pass every test.** From 0.10.0 until 2026-11-10 a `decimal` validation with one bound wrote `f64::MAX` (1.797e308) as the missing one. Excel's largest number is 9.99999999999999E+307, and it refused to open the file; the same rule with an explicit `1e300` opened, so the value was the cause, not the 309-digit length. Every decimal test passed both bounds, and openpyxl read the one-sided file without complaint.

So a change that writes a number, a formula or a name Excel has to interpret (validations, conditional formats, defined names, table names) is checked in Excel once, by hand, before it ships. On Windows that takes seconds through COM: a new `Excel.Application` with `Visible` and `DisplayAlerts` off, `Workbooks.Open(path, 0, $true)`, then read the object back (`Range.Validation.Type`, `.Operator`, `.Formula1`). With alerts off, a file Excel would offer to repair fails to open with `Unable to get the Open property of the Workbooks class`. Run a file known to open in the same session as the control, and close only the instance the probe created. `scripts/excel_open_check.ps1 -Control <good.xlsx> <files>` does the open check that way and refuses to give a verdict when the control fails; its first ad-hoc predecessor passed `[Type]::Missing` for the optional arguments, which pwsh COM rejects, so every file failed, the control included (2026-11-15). The COM error alone does not prove a repair prompt, because every failed open raises one: a 0-byte file gives "the file format or file extension is not valid" through the same path. So the script opens each refused file a second time in a new visible Excel process with alerts on and prints the text of the dialog a user would see (`We found a problem with some content in ...` is the repair prompt); that step needs the logged-on desktop session and `-NoDialog` skips it (2026-11-17, after 16 refusals in a pivot table probe were each confirmed by their dialog). The script tells "could not check" apart from a verdict, because each such case was once printed as one: a `-Path` item that matches nothing (it was dropped, and the run said `1 of 1 opened` for two paths given), Excel missing or failing through COM (it exited 1, the code for a refusal), and Excel rejecting the call while it is busy, as it is while a pivot table refreshes on load (`RPC_E_CALL_REJECTED` was printed as `REFUSED`; the same workbook opened in the next run). Now every `-Path` item is resolved on its own, literally when the file exists so a name with `[` or `]` is found; a rejected call is retried and one still rejected is reported as `BUSY`; and each of those cases exits 2. A transport failure after the control opened is reported as `UNAVAILABLE` and also exits 2. Exit 1 means at least one file was refused and nothing was left unchecked. A stand-in value for a missing bound is the shape to distrust: write the one-sided rule, not a range up to the type's limit.

## Workbooks Excel wrote itself: `tests/excel_native/`

**Six small workbooks saved by Excel 16.0.20625.20206 (Microsoft 365, Windows, en-US) on 2026-12-11 are the reference for how Excel stores a value; `tests/test_excel_native.py` writes the same values with xlsxturbo and compares the cell XML.** Cases: a blank cell, an empty-text cell and `=""`; dates in the 1900 and the 1904 system; formulas with their cached results; text such as `=1+1`, `001`, `TRUE`, padded text, a literal `_x0041_` and a control character; integers past 15 digits. `cases.json` beside them records, per file, the steps, the cells and the behaviour expected of xlsxturbo, plus each file's SHA-256: the files are originals and a changed digest fails the suite. Where xlsxturbo and Excel differ on purpose, the test pins both sides, so a change on either side has to be decided rather than drift.

- **Regenerate, never re-save.** `scripts/make_excel_native_fixtures.ps1 -OutDir <empty folder>` has Excel write all six (desktop session; one paste goes through the clipboard), then copy them in and update the digests. Excel writes the Office user name as `lastModifiedBy` even with `Application.UserName` changed, and the save folder as `x15ac:absPath`; the script saves with `RemovePersonalInformation`, which empties both, and `test_no_fixture_names_a_person_or_a_folder` keeps it that way. The first run of the script leaked the account name into all six files.
- **What Excel reads is a separate, opt-in layer.** `XLSXTURBO_EXCEL=1` runs `TestReadInExcel`, which opens xlsxturbo's output and the fixtures through `scripts/excel_read_cells.ps1` and compares `Value2`, its type, `ISBLANK` and `PrefixCharacter`. It showed that `formula_columns` recalculate on open to exactly the results Excel cached (`x1`, `TRUE`, `#DIV/0!`, `""`), and that Excel keeps the double 9007199254740992 xlsxturbo writes although it cuts a typed number to 15 digits.
- **Array formulas, checked by hand in Excel 16.115.2 for Mac on 2026-12-16.** xlsxturbo 1.17.0 wrote the example from `docs/formulas.md` (`D2:D4` = `=A2:A4*B2:B4`, `F2` = dynamic `=UNIQUE(A2:A4)`) twice, the second time with `cells={'F3': 'X'}`. Both files cache `<v>0</v>` in D2:D4 and F2. On open Excel showed 20, 60 and 30 in D2:D4 in both. F2:F3 showed 10 and 15 in the clear file; in the blocked one F2 showed `#SPILL!` and F3 kept `X`. Clearing F3 spilled 10 and 15 at once, and after a save and reopen the file Excel wrote stores `ref="F2:F3"` with `cm="1"` and the cached 10 and 15, the same shape xlsxturbo writes with the anchor alone as `ref`. No fixture or test was added; on Mac open the files with `open -a`, since an AppleScript `open workbook` of a scratch path fails with `-50`, and read the workbook by name.
- **Proven to fail:** a mutant that let serials from 1 through and halved the 2^53 text cutoff turned exactly the two date tests and the integer test red.

Decided behaviour the fixtures pin, each stated on `docs/compatibility.md` or `docs/formulas.md`: `''` is a blank cell like `None` (`ISBLANK` TRUE), never Excel's empty-text cell; dates before 1900-03-01 are text, where Excel stores serials 1-59 (and counts the phantom 1900-02-29, so `WEEKDAY(1)` is Sunday for a Monday); no workbook is in the 1904 system; formula cells cache `<v>0</v>` untyped and the workbook sets `fullCalcOnLoad`; text lookalikes carry no quote marker unless `quote_prefix=True`. Open questions are in `BACKLOG.md`.

## Checking interactive cells and in-cell charts

A checkbox and an ordinary Boolean cell both read as True or False. Follow the cell's style
index to the checkbox extension in styles.xml, with a plain Boolean in the same workbook as
a control. For grouped sparklines use a rectangular source. A square source produces the
same destination count in both orientations and cannot detect a row/column mix-up.

## December 2026 review decisions

- A frozen Python audit export needs `--all-extras --no-emit-project --no-emit-local`. Check for requirement lines before auditing. The default export contains only comments because the package has no mandatory Python dependencies.
- For chart names the writer parses cell references even in title setters. Keep the one-quote guard while the writer strips quotes from both ends of a single apostrophe. Validate reference-shaped titles before the writer can wrap a column or clamp row zero to A1. Combined charts need explicit validation before attaching them to the primary chart.

- With a fixed creation timestamp, sheet-local names can still tie on both local name and formula. Reverse the input mapping and compare complete workbook bytes. Date-total checks should also exercise blanks and precision-protected integers stored as text.
- An example can run successfully after overwriting an entire data row. The merged-title example is checked by reopening its synthetic workbook and comparing both the header and every source record.
- Exercise the pre-push hook on synthetic Git objects through the installed hook entry point. Check intermediate commits, merged history, the complete proposed tip and tag messages. A later cleanup cannot remove content from earlier outgoing commits.
- Enumerate the action references in the workflow before validating any SHA or version comment. A mixed fixture with one valid action and one invalid action detects a partial match.

| Recommendation | Decision and verification |
|---|---|
| Share worksheet reference validation | Charts and sparklines use the same qualified-range parser. Textbox links share its bounded A1 parser. Ordinary placement keeps its existing error handling at the write site. Boundary tests exercise the last Excel row and the first row beyond it. |
| Exercise both command lines | Each command suite compares real help output with the public option list and tests conversions and usage errors. The Python command also accepts the Rust command's signed positive compression levels. |
| Check each CI requirement where it applies | The test-dependency check follows each job in execution order. The action-pin gate enumerates every remote reference before validating it. Both have a mixed valid/invalid control. Further workflow checks need a demonstrated gap. |
| Inspect the history a push will publish | The pre-push check reads the proposed tips, new commit and tag messages, and intermediate versions of changed files. Its synthetic tests invoke the actual hook and include a clean tip over an earlier prohibited file. |
| Reuse multi-frame sheet membership | Layout validation, table ID assignment and finalization share an index in input order. Paired exports with two interleaved frames per sheet produced identical bytes at 400 and 2,000 sheets. |
| Respect Unix file-creation permissions | Calculate the permission bits for a new export using an empty sibling with a 0644 creation mode. The workbook stays private during serialization. Replacement tries to preserve Unix mode bits, not file-specific ACLs. A subprocess compares the export with an ordinary control file under three umasks. |
| Share sequence-valued option extraction | Chart points, legend exclusions and gradient-stop lists now use the same optional-sequence reader on `OptionMap`. Each feature still checks its own values. |
