# Errors and warnings

xlsxturbo validates eagerly and fails loudly. An option it does not recognise is an
error, not a value it quietly ignores — so a misspelled key surfaces at the call rather
than as a missing style in a spreadsheet somebody else opens next week.

## What gets raised

Every failure xlsxturbo itself raises is an `XlsxTurboError`. Catching that one class
catches everything the library validates, and nothing else ([one narrow
exception](#what-is-not-in-the-hierarchy)):

```python
import xlsxturbo

try:
    xlsxturbo.df_to_xlsx(df, "out.xlsx", header_format={"bold": True})
except xlsxturbo.XlsxTurboError as exc:
    log.error("export failed: %s", exc)
```

The subclasses say what kind of failure it was:

| Exception | Raised for | Also a |
|-----------|------------|--------|
| `OptionError` | Never raised itself — the parent of the two below, so `except OptionError` catches every problem with what you passed | — |
| `ConfigurationError` | An option or argument **value** is invalid: an unrecognised key, an unparseable colour or cell reference, an out-of-range number, an invalid chart range, an [image file that cannot be read](#save-time-validation-lands-in-fileerror) | `OptionError`, `ValueError` |
| `ConfigurationTypeError` | An option or argument has the wrong **type**: a list where a dict is required, a non-string dictionary key, a `bytes` path | `OptionError`, `TypeError` |
| `InputDataError` | The object passed as data is not a pandas or polars DataFrame, or its columns cannot be read | `ValueError` |
| `FileError` | A filesystem read or write failed: a missing output directory, a permissions problem, a full disk, an unreadable CSV input, no writable temporary folder for a `constant_memory` sheet — and the [workbook rules Excel's writer checks only during the save](#save-time-validation-lands-in-fileerror) | `OSError`, `ValueError` |
| `FilePermissionError` | The operating system refused the read or write (`EACCES` or `EPERM`): an output workbook that is open in Excel on Windows, a folder the process may not write to, a CSV input it may not read | `FileError`, `PermissionError` |
| `WorkbookValidationError` | The configuration is well-formed but Excel forbids it. Raised by the name pre-checks (two sheets claiming the same table name; a table name, or a print name `page_setup` defines, colliding with a `defined_names` key) and by the [sheet state rules of `sheet_view`](sheet-view.md#hidden-active-and-selected-sheets), such as a hidden active sheet or two active sheets | `ConfigurationError`, so also `OptionError` and `ValueError` |
| `FrameOverlapError` | Two [frames on one sheet](multi-sheet-workbooks.md#several-frames-on-one-sheet) share a row. Raised before anything is written | `WorkbookValidationError`, and for compatibility `FileError`, so also `OSError` |

### "Anything wrong with what I passed"

`ConfigurationError` and `ConfigurationTypeError` split a bad *value* from a
wrong *type*. That distinction is worth having and is usually not the one you
want when writing a handler — most callers want both and nothing else:

```python
try:
    xlsxturbo.df_to_xlsx(df, path, **user_supplied_options)
except xlsxturbo.OptionError as exc:
    return {"error": f"bad export options: {exc}"}    # the caller's mistake
except xlsxturbo.FileError as exc:
    return {"error": f"could not write the file: {exc}"}   # not their mistake
```

`OptionError` arrived in 0.21.0 by reparenting, not renaming, so every existing
`except` clause means exactly what it did before.

Two failures cross that split rather than following it — see [Save-time validation lands
in `FileError`](#save-time-validation-lands-in-fileerror) before writing a handler that
treats the two branches as "their mistake" and "ours".

Messages carry the option and the specific key or cell reference that caused them, so
they identify the offending entry rather than just the option family:

```python
>>> df_to_xlsx(df, "out.xlsx", comments={"B2": {"txt": "note"}})
xlsxturbo.ConfigurationError: comments['B2']: unknown option 'txt'. Valid: text, author, visible, width, height, font_name, font_size, bg_color, show_author_prefix, alt_text
```

An A1 reference uses ASCII column letters and unsigned row digits. A signed row such as
`A+2` raises `ConfigurationError`. A chart or sparkline range and a textbox `text_link`
must address cells within Excel's grid, ending at `XFD1048576`. An array constant such
as `{1,2}` in a data validation or conditional format formula raises `ConfigurationError`,
because Excel refuses it there; a worksheet formula may hold one.

### Existing `except ValueError` and `except TypeError` still work

The hierarchy arrived in 0.19.0 and changed nothing about which builtin any given failure
raises. Every class above inherits the builtin that the same failure raised in 0.18 and
earlier, so upgrading cannot break a handler you already have:

```python
# Written against 0.18. Still correct, and still catches exactly what it did.
try:
    xlsxturbo.df_to_xlsx(df, path, column_widths={-1: 12})
except ValueError as exc:
    ...
```

That constraint is why the mapping is not always the one you would pick from scratch.
`InputDataError` is a `ValueError` rather than a `TypeError`, even though "you passed a
list, not a DataFrame" is really a type problem — that failure has always raised
`ValueError`, and moving it would break working code. Catch `InputDataError` when you
want the distinction.

### I/O failures are an `OSError` — and still a `ValueError`

`FileError` inherits both, so either handler works:

```python
try:
    xlsxturbo.df_to_xlsx(df, "missing-directory/out.xlsx")
except xlsxturbo.FileError as exc:
    ...     # what to write today
except OSError:
    ...     # what you would write for any file operation
except ValueError:
    ...     # what 0.18 required
```

**`errno` is set**, so you can tell one filesystem failure from another without
matching on message text:

```python
import errno

try:
    xlsxturbo.df_to_xlsx(df, "missing-reports/out.xlsx")
except xlsxturbo.FileError as exc:
    if exc.errno == errno.ENOSPC:
        ...          # the disk is full: retry elsewhere
    elif exc.errno == errno.ENOENT:
        ...          # the directory is gone: create it, or fail the job
    raise
```

**A refused write is also a `PermissionError`.** When the operating system refuses the
read or write, the class is `FilePermissionError`, a `FileError` that is also the builtin
`pandas.to_excel` raises for the same failure. The usual case is a workbook that is still
open in Excel on Windows, and the handler written for `to_excel` works unchanged:

```python
while True:
    try:
        xlsxturbo.df_to_xlsx(df, path)
        break
    except PermissionError:
        input(f"{path} is open. Close it and press Enter: ")
```

A missing folder or a full disk stays a plain `FileError`, so `except PermissionError`
catches the refusal and nothing else. One difference from `to_excel` remains on macOS and
Linux: the workbook is written to a temporary file and moved into place, so a target file
that is itself read-only is replaced when its folder is writable, where `to_excel` raises.

Two details worth knowing. The message still begins `Failed to save workbook to '<path>': `
for a save failure, so message-matching code written against 0.18 keeps working — and
that is exactly why **`strerror` and `filename` stay `None`**. `OSError` reformats its
own `str()` into `[Errno n] strerror: 'filename'` as soon as `filename` is set, which
would throw the message away; the path is already in it. `errno` is the one field that
can be populated without changing what the exception prints.

On platforms whose native error numbers are not POSIX — Windows — `errno` carries the
POSIX equivalent rather than the native code, so the comparison above means the same
thing everywhere. Where no meaningful number is available it stays `None`, so compare
against a specific constant rather than testing for truthiness. A pickled filesystem error retains
its error number, including when a worker process sends it to its caller.

### Save-time validation lands in `FileError`

Not every rule Excel imposes can be checked when the option is applied. The underlying
writer defers several of them to the moment the workbook is serialised, and whatever
fails there is reported by the save — so a mistake in what you passed can arrive as a
`FileError`:

```python
xlsxturbo.df_to_xlsx(df, "out.xlsx", charts={"D2": {"type": "bar", "data_range": "Other!$A$2:$A$3"}})
# FileError: Failed to save workbook to 'out.xlsx': Unknown Worksheet name or index
# 'Unknown worksheet name 'Other' in chart range 'Other!$A$2:$A$3''.
```

A chart range naming a sheet the workbook does not contain is the one you are most likely
to meet. It keeps the `Failed to save workbook to '<path>': ` prefix, and the writer's own
sentence after it names the rule that was broken.

A sheet name used twice was the other one until 1.10.0. Two `dfs_to_xlsx` entries may now
name the same sheet, and what is refused is two frames that share a row: a
`FrameOverlapError`, raised before anything is written. See
[Several frames on one sheet](multi-sheet-workbooks.md#several-frames-on-one-sheet).

`FrameOverlapError` is a `WorkbookValidationError`, and it is also a `FileError`. The
second parent is there for one reason: `dfs_to_xlsx([(df, "Data"), (df, "Data")], ...)`
raised `FileError` before, the same call raises `FrameOverlapError` now, and an
`except FileError` or `except OSError` written around it has to keep catching it. No file
is involved, and its `errno` is `None`.

The mirror case runs the other way: an image xlsxturbo cannot open is a
`ConfigurationError`, not a `FileError`, because the path arrived as an option and the
failure is reported by the layer that applies options.

```python
xlsxturbo.df_to_xlsx(df, "out.xlsx", images={"A1": "logo.png"})
# ConfigurationError: images['A1']: Failed to load image 'logo.png': No such file or directory (os error 2)
```

Both messages name the sheet, the option or the path, and `except
xlsxturbo.XlsxTurboError` catches either — which is what a top-level export handler
wants. The distinction matters for a handler that branches on whose fault the failure
was: a `FileError` is not on its own evidence that the disk was involved, and a
`ConfigurationError` is not on its own evidence that it was not.

### What is not in the hierarchy

Argument conversion performed by the Python/Rust binding before xlsxturbo sees the value
raises a plain `TypeError`. Passing a non-string where the signature requires `str` is the
usual way to hit this. Everything xlsxturbo itself validates is in the hierarchy.

No dict-valued option is on the binding's side of that line any more. **`defined_names`**
was the last one: it was typed in the signature, so a wrong inner type was rejected by the
conversion and arrived as a plain `TypeError`. It is read by an extractor now, like
`column_widths` and `row_heights`, and the same mistake is a `ConfigurationTypeError` that
names the entry. That class is a `TypeError`, so an existing `except TypeError` still
catches it. The scalar options the signature types (`header`, `autofit`, `table_style`,
`table_name`, `autofilter`, `constant_memory`, `read_only_recommended`, `sheet_name`) still raise the plain one, so
catch `(XlsxTurboError, TypeError)` if you need to treat all option-type mistakes alike.

`row_heights` was on the binding's side of the line until 1.3.x, and moving it fixed
more than the class name. The conversion accepted `{True: 40}` — `bool` subclasses `int`
in Python — and silently sized row 2; it accepted `{0: True}` as a height of one point;
and it answered a negative or out-of-range key with `OverflowError`, which is an
`ArithmeticError` and so is caught by neither `except XlsxTurboError` nor the
`except (XlsxTurboError, TypeError)` recommended above. Those are now
`ConfigurationTypeError` and `ConfigurationError`, each naming the entry:

```python
>>> df_to_xlsx(df, "out.xlsx", row_heights={-1: 20})
xlsxturbo.ConfigurationError: row_heights['-1']: must be a non-negative row index
```

A dtype problem discovered deep in the write pipeline surfaces as `ConfigurationError`
rather than `InputDataError`: the pipeline reports it as a message without a category, and
inventing one from the text would be guesswork. `InputDataError` covers the case that
matters — the object is not a supported DataFrame at all — which is checked before any
work starts.

## Nothing is half-written

Validation of a given option happens as that option is applied, and the workbook is only
serialised once every option has been applied. Two consequences:

- **A validation error leaves no output file at all.** If the destination already held a
  file, it is exactly as it was.
- **A failure during the save leaves the destination untouched too.** The workbook is
  written to a temporary file in the destination's own directory and renamed over the
  target only once it is complete. Re-exporting over yesterday's report can therefore
  never leave you with neither.

Because the staging file is created beside the destination, that directory must exist and
be writable — a path into a directory that does not exist is a save failure, not a
silently created tree. On Unix, replacement tries to retain the existing file's read,
write and execute bits. On Windows the new file inherits permissions from the folder.
File-specific access rules can be lost. Use a directory with appropriate access restrictions.

See [Compatibility and limitations](compatibility.md) for the full note on output safety.

## Warnings

`constant_memory=True` cannot apply options that need a second pass over a finished
sheet. Rather than dropping them silently, xlsxturbo emits a `RuntimeWarning` naming the
sheet and every option it skipped:

```
RuntimeWarning: sheet 'Data': constant_memory=True disables these features:
table_style, autofit, conditional_formats
```

New options default to skipped-and-warned, which is the safe direction: a feature that
turns out to be compatible gets promoted deliberately, rather than a new one being
silently ignored. The [capability matrix](capability-matrix.md) lists which options
survive constant-memory mode.

An image or textbox `alt_text` over 255 characters, Excel's limit, is also left out with a
`RuntimeWarning` naming the cell. Comments, charts and tables refuse one with
`ConfigurationError`.

Since it is a real warning, it can be promoted to an error in a batch job or a test
suite that should not tolerate a silently reduced export:

```python
import warnings

warnings.simplefilter("error", RuntimeWarning)
```

## Reporting a problem

A crash, a corrupt output file, or a message that misidentifies the cause is a bug worth
reporting — see [CONTRIBUTING.md](https://github.com/tstone-1/xlsxturbo/blob/main/CONTRIBUTING.md).
A file Excel refuses to open is the most valuable kind of report; include the calling
code and the xlsxturbo version from `xlsxturbo.version()`.
