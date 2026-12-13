//! Shared workbook-level helpers.

use crate::errors::FileFailure;
use crate::parse::looks_like_cell_reference;
use crate::types::{
    CustomPropertyValue, DocumentProperties, PageSetup, PageView, SheetView, UtcSecond,
};
use rust_xlsxwriter::{DocProperties, ExcelDateTime, Workbook, XlsxError};
use std::collections::{BTreeMap, HashMap};
use std::path::Path;
use tempfile::NamedTempFile;

/// Preserve an existing export's mode. For a new export, let the filesystem
/// choose the mode for the usual 0644 default on an empty sibling (umask or directory ACL).
/// The workbook itself stays private until serialization is complete.
#[cfg(unix)]
fn set_output_permissions(tmp: &NamedTempFile, dest: &Path, dir: &Path) {
    use std::fs::Permissions;
    use std::os::unix::fs::PermissionsExt;

    let metadata = std::fs::metadata(dest).or_else(|error| {
        if error.kind() != std::io::ErrorKind::NotFound {
            return Err(error);
        }
        tempfile::Builder::new()
            .permissions(Permissions::from_mode(0o644))
            .tempfile_in(dir)?
            .as_file()
            .metadata()
    });
    // If permissions cannot be determined, keep the private staging mode.
    if let Ok(metadata) = metadata {
        let mode = metadata.permissions().mode() & 0o777;
        let _ = tmp.as_file().set_permissions(Permissions::from_mode(mode));
    }
}

/// Windows counterpart: the staged file inherits the destination directory's
/// inheritable ACEs and `persist` carries them across the rename, so there is
/// nothing to fix up.
#[cfg(not(unix))]
fn set_output_permissions(_tmp: &NamedTempFile, _dest: &Path, _dir: &Path) {}

/// Resolve a symlink destination to the file it points at, so an export
/// replaces the *target* and leaves the link in place.
///
/// `NamedTempFile::persist` is a rename, and a rename over a symlink replaces
/// the link itself: measured on 1.3.0, exporting to `link.xlsx -> real.xlsx`
/// left `os.path.islink(link)` false and `real.xlsx` byte-unchanged, so a
/// pipeline exporting to `latest.xlsx -> archive/2026-09.xlsx` silently stopped
/// updating the archive. Before 0.18.0's atomic save this library used
/// `Workbook::save`, i.e. `File::create`, which writes through a link — so the
/// behaviour changed without a note, and this restores it.
///
/// Returns `None` when the path is not a symlink (the ordinary case, where
/// nothing should change) and also when it is a *dangling* one, whose target
/// cannot be canonicalized. For a dangling link the save replaces the link with
/// a regular file at the requested path; it does not create the missing target.
/// This fallback is deliberate and differs from the former `File::create` path.
///
/// Resolving before the staging directory is chosen is load-bearing: the
/// temporary file has to be created beside the resolved target, or the rename
/// crosses filesystems and stops being atomic.
fn resolve_symlink_dest(dest: &Path) -> std::io::Result<Option<std::path::PathBuf>> {
    use std::io::ErrorKind;
    match std::fs::symlink_metadata(dest) {
        Ok(metadata) if metadata.file_type().is_symlink() => match std::fs::canonicalize(dest) {
            Ok(target) => Ok(Some(target)),
            Err(e) if e.kind() == ErrorKind::NotFound => Ok(None),
            Err(e) => Err(e),
        },
        Ok(_) => Ok(None),
        Err(e) if e.kind() == ErrorKind::NotFound => Ok(None),
        Err(e) => Err(e),
    }
}

/// Save a workbook so the destination is only ever replaced by a complete file.
///
/// `Workbook::save` calls `File::create` — which truncates the destination —
/// *before* it serializes and validates anything. Any later failure (a chart
/// range naming a sheet that does not exist, a full disk, a dropped network
/// share) therefore left a 0-byte file where the user's previous export was,
/// destroying it as a side effect of an error that was otherwise reported
/// cleanly. Staging into a temporary file and renaming on success keeps the
/// destination as either the old file or the new one, never a stub.
///
/// The staging file is created in the destination's own directory rather than
/// `$TMPDIR` so the rename stays within one filesystem and is therefore atomic;
/// a cross-filesystem rename would degrade into a copy and reintroduce the
/// partial-write window.
///
/// A symlink destination is written *through* — see [`resolve_symlink_dest`].
fn save_workbook(workbook: &mut Workbook, output_path: &str) -> Result<(), FileFailure> {
    let requested = Path::new(output_path);
    let context = format!("Failed to save workbook to '{}'", output_path);
    let resolved =
        resolve_symlink_dest(requested).map_err(|e| FileFailure::from_io(&context, &e))?;
    let dest = resolved.as_deref().unwrap_or(requested);
    let dir = match dest.parent() {
        Some(parent) if !parent.as_os_str().is_empty() => parent,
        _ => Path::new("."),
    };

    let mut tmp =
        NamedTempFile::new_in(dir).map_err(|e| FileFailure::from_io(context.clone(), &e))?;

    workbook
        .save_to_writer(tmp.as_file_mut())
        .map_err(|e| save_failure(&context, &e))?;

    set_output_permissions(&tmp, dest, dir);

    tmp.persist(dest)
        .map_err(|e| FileFailure::from_io(context, &e.error))?;

    Ok(())
}

/// Classify a failed serialisation as a [`FileFailure`] under `context`.
///
/// `save_to_writer` and `save_to_buffer` wrap the underlying `io::Error`, so a
/// disk-full or permissions failure keeps its number instead of arriving as an
/// opaque library error. The in-memory save can still hit the filesystem:
/// `constant_memory` stages worksheet data in temporary files.
fn save_failure(context: &str, error: &XlsxError) -> FileFailure {
    let io = match error {
        XlsxError::IoError(io) => Some(io),
        // ZIP headers and finalization wrap writer errors one level deeper.
        XlsxError::ZipError(zip) => {
            std::error::Error::source(zip).and_then(|cause| cause.downcast_ref::<std::io::Error>())
        }
        _ => None,
    };
    match io {
        Some(io) => FileFailure::from_io(context, io),
        None => FileFailure {
            message: format!("{context}: {error}"),
            errno: None,
        },
    }
}

/// Where a finished workbook goes.
///
/// Python callers pass either a path or a binary file-like object. The
/// file-like case cannot be written from inside the detached save, because
/// calling its `write()` needs the GIL, so the archive is serialised into
/// `Memory` and handed to the object afterwards by the caller that holds it.
pub enum Destination<'a> {
    /// A filesystem path, replaced atomically by [`save_workbook`].
    Path(&'a str),
    /// A buffer that receives the complete `.xlsx` archive.
    Memory(&'a mut Vec<u8>),
}

/// Save `workbook` to `destination`.
pub(crate) fn save_to(
    workbook: &mut Workbook,
    destination: Destination<'_>,
) -> Result<(), FileFailure> {
    match destination {
        Destination::Path(path) => save_workbook(workbook, path),
        Destination::Memory(buffer) => {
            *buffer = workbook
                .save_to_buffer()
                .map_err(|e| save_failure("Failed to save workbook to the output buffer", &e))?;
            Ok(())
        }
    }
}

/// The part of a defined name Excel validates: everything after a `!` sheet
/// qualifier, or the whole string when there is none.
///
/// `Workbook::define_name` splits on `!` and applies its own rules (non-empty,
/// legal first character, no forbidden characters) to the local part only, so a
/// screen added here has to look at the same half or `"Sheet1!Q1"` walks past
/// it. Reported as an unqualified name by the crate, which is why the caller's
/// key goes back in front of the message.
fn local_part(name: &str) -> &str {
    match name.rfind('!') {
        Some(idx) => &name[idx + 1..],
        None => name,
    }
}

/// Reject a defined name Excel would read as a cell reference.
///
/// Unlike a table name, which is sanitized, this refuses: silently renaming a
/// defined name would leave every formula that references it pointing at a name
/// the workbook no longer defines, so the caller has to choose the new name.
///
/// rust_xlsxwriter 0.99.0 refuses these too (upstream #189), so this screen is
/// no longer the only thing standing between a caller and a workbook Excel
/// repairs. It is kept for the one reason the empty-name screen was dropped
/// for #186: its message is better. The crate reports the unqualified name
/// only — `Name error for 'Q1'` for both `"Q1"` and `"Sheet1!Q1"` — while this
/// names the `defined_names` key the caller wrote and suggests a replacement.
fn reject_reference_shaped_name(name: &str) -> Result<(), String> {
    if looks_like_cell_reference(local_part(name)) {
        return Err(format!(
            "defined_names['{}']: '{}' is a cell reference and cannot be used as a defined name. \
             Excel reserves names that address a cell (A1-style, the R1C1 forms, and the \
             selection shortcuts 'R' and 'C'); pick another name, e.g. '_{}'",
            name,
            local_part(name),
            local_part(name)
        ));
    }
    Ok(())
}

/// A table name a sheet actually claims, as it reaches the workbook.
///
/// Held beside the sheet that claims it so a conflict can name both halves;
/// keyed elsewhere by the fold the writer uses.
pub(crate) struct ClaimedTableName {
    /// The sanitized name, for the message.
    pub(crate) name: String,
    /// The sheet the table is on.
    pub(crate) sheet: String,
    /// Whether the writer assigned this name rather than the caller.
    ///
    /// A caller who never typed `Table2` needs to be told where it came from,
    /// or the message reads as being about a name they cannot find in their own
    /// call.
    pub(crate) auto: bool,
}

/// Explain an auto-assigned table name, for a message that names one.
///
/// Empty when both halves of the conflict were written by the caller, so the
/// common case does not carry an explanation nobody needs.
pub(crate) fn auto_table_name_hint(auto: bool) -> &'static str {
    if auto {
        " A sheet given `table_style` and no `table_name` is named `TableN` by the writer, \
         numbering tables in sheet order; pass an explicit `table_name` to choose it."
    } else {
        ""
    }
}

/// Reject a defined name that collides with a table name.
///
/// Excel requires the two kinds to be unique against each other, not only
/// within their own kind, and repairs a workbook that carries a table `Sales`
/// beside a defined name `Sales` in any scope (measured, rust_xlsxwriter#189).
/// rust_xlsxwriter 0.99.0 enforces it — but at save time, inside
/// `Workbook::save`, where this library classifies a failure as a `FileError`
/// because that is the only thing a save can usually fail at. Catching it here
/// keeps it a `WorkbookValidationError` that names the sheet and both names,
/// the same treatment the duplicate-table-name check already gets.
///
/// The keys are compared after `to_lowercase`, which is the fold
/// rust_xlsxwriter applies; a defined name is judged on its local part, since
/// that is the half the crate stores and compares.
pub(crate) fn reject_table_name_collisions(
    tables: &HashMap<String, ClaimedTableName>,
    defined_names: Option<&BTreeMap<String, String>>,
) -> Result<(), String> {
    let Some(names) = defined_names else {
        return Ok(());
    };
    if tables.is_empty() {
        return Ok(());
    }
    for name in names.keys() {
        if let Some(claim) = tables.get(&local_part(name).to_lowercase()) {
            return Err(format!(
                "defined_names['{}'] collides with the table name '{}' on sheet '{}'. \
                 Excel requires table names and defined names to be unique against each \
                 other across a workbook, ignoring case; rename one of them.{}",
                name,
                claim.name,
                claim.sheet,
                auto_table_name_hint(claim.auto)
            ));
        }
    }
    Ok(())
}

/// The sheet a defined name is scoped to, unquoted, or `None` for a
/// workbook-wide name.
///
/// Not case-folded: rust_xlsxwriter looks the sheet up by its exact name when
/// it saves, so `sheet1!Print_Area` on sheet `Sheet1` is no collision but an
/// unknown sheet, which the save reports as such.
fn name_scope(name: &str) -> Option<String> {
    let idx = name.rfind('!')?;
    let sheet = &name[..idx];
    let sheet = sheet
        .strip_prefix('\'')
        .and_then(|s| s.strip_suffix('\''))
        .map(|s| s.replace("''", "'"))
        .unwrap_or_else(|| sheet.to_string());
    Some(sheet)
}

/// Reject a `defined_names` entry that would duplicate a print name
/// `page_setup` defines on the same sheet.
///
/// rust_xlsxwriter stores a print area as the sheet-scoped name
/// `_xlnm.Print_Area` and the repeated rows and columns as `_xlnm.Print_Titles`.
/// Excel shows those as `Print_Area` and `Print_Titles`, and the crate accepts
/// `"Sheet1!Print_Area"` from `defined_names` as an ordinary name, so both
/// would reach `workbook.xml` side by side under one name and one scope
/// (measured: the crate writes both `definedName` elements without a word).
///
/// The sheet qualifier is compared exactly (`name_scope`), the name itself
/// without case: Excel's names are case-insensitive, so `Sheet1!print_area`
/// is the same name as `Print_Area` to Excel, and the crate's own reserved-name
/// check (`_xlnm.Print_Area`) compares without case too.
pub(crate) fn reject_print_name_collisions(
    sheet: &str,
    setup: &PageSetup,
    defined_names: Option<&BTreeMap<String, String>>,
) -> Result<(), String> {
    let Some(names) = defined_names else {
        return Ok(());
    };
    let claimed = [
        ("print_area", setup.print_area.is_some()),
        (
            "print_titles",
            setup.repeat_rows.is_some() || setup.repeat_columns.is_some(),
        ),
    ];
    for name in names.keys() {
        if name_scope(name).as_deref() != Some(sheet) {
            continue;
        }
        let local = local_part(name).to_lowercase();
        for (print_name, set) in claimed {
            if set && local == print_name {
                let key = if print_name == "print_area" {
                    "print_area"
                } else {
                    "repeat_rows or repeat_columns"
                };
                return Err(format!(
                    "defined_names['{}'] collides with the print name page_setup '{}' defines \
                     on sheet '{}'. Excel keeps one {} per sheet; set it in one place only",
                    name,
                    key,
                    sheet,
                    local_part(name)
                ));
            }
        }
    }
    Ok(())
}

/// Refuse a `sheet_view` that `freeze_panes` contradicts on the same sheet.
///
/// `freeze` is the cell the sheet's `freeze_panes` resolves to
/// (`FreezePanes::cell`); `(0, 0)` and `None` freeze nothing. rust_xlsxwriter
/// writes `view="pageLayout"` and a frozen `<pane>` side by side, although
/// Excel offers no frozen panes in page layout view. It writes the pane's
/// scroll position only when there are frozen panes, and drops it without a
/// word otherwise; a scroll position inside the frozen area names a cell the
/// scrolling pane cannot show.
///
/// Excel ignores the scrolling offset on an unsplit axis. The window origin
/// shifts the frozen region itself.
pub(crate) fn reject_sheet_view_freeze_conflicts(
    view: &SheetView,
    freeze: Option<(u32, u16)>,
) -> Result<(), String> {
    let frozen = freeze.filter(|&cell| cell != (0, 0));
    if let (Some(PageView::PageLayout), Some(_)) = (view.view, frozen) {
        return Err(
            "sheet_view: 'view' is 'page_layout' and freeze_panes freezes panes on this sheet, \
             and Excel cannot show frozen panes in page layout view. Leave one of them out"
                .to_string(),
        );
    }
    if let Some((row, col)) = view.freeze_panes_top_left_cell {
        let cell = rust_xlsxwriter::utility::row_col_to_cell(row, col);
        let Some((freeze_row, freeze_col)) = frozen else {
            return Err(format!(
                "sheet_view: 'freeze_panes_top_left_cell' '{}' is the first cell shown in the \
                 scrolling area of frozen panes, and freeze_panes freezes nothing on this sheet",
                cell
            ));
        };
        if row < freeze_row || col < freeze_col {
            return Err(format!(
                "sheet_view: 'freeze_panes_top_left_cell' '{}' lies in the frozen area: the \
                 scrolling area starts at '{}', the freeze_panes cell, so the cell must be \
                 neither above nor left of it",
                cell,
                rust_xlsxwriter::utility::row_col_to_cell(freeze_row, freeze_col)
            ));
        }
        // Only a frozen axis is scrolled: with no column frozen the scrolling
        // area starts in column A, with no row frozen in row 1. An offset on
        // the other axis is ignored by Excel.
        if freeze_col == 0 && col != 0 {
            return Err(format!(
                "sheet_view: 'freeze_panes_top_left_cell' '{}' scrolls the columns, but \
                 freeze_panes freezes no column on this sheet, and only a frozen axis can be \
                 scrolled: with only rows frozen the cell must be in column A, such as '{}'",
                cell,
                rust_xlsxwriter::utility::row_col_to_cell(row, 0)
            ));
        }
        if freeze_row == 0 && row != 0 {
            return Err(format!(
                "sheet_view: 'freeze_panes_top_left_cell' '{}' scrolls the rows, but \
                 freeze_panes freezes no row on this sheet, and only a frozen axis can be \
                 scrolled: with only columns frozen the cell must be in row 1, such as '{}'",
                cell,
                rust_xlsxwriter::utility::row_col_to_cell(0, col)
            ));
        }
    }
    if frozen.is_some() {
        // The window origin shifts the frozen panes, leaving the scrolling
        // pane at its own position. This can put the panes out of order.
        if let Some((row, col)) = view.top_left_cell {
            return Err(format!(
                "sheet_view: 'top_left_cell' '{}' is set and freeze_panes freezes panes on this \
                 sheet: with frozen panes, set the first cell of the scrolling area with \
                 'freeze_panes_top_left_cell' instead",
                rust_xlsxwriter::utility::row_col_to_cell(row, col)
            ));
        }
    }
    Ok(())
}

/// Refuse a combination of the sheet state keys of `sheet_view` (`hidden`,
/// `active`, `selected`, `first_tab`) that the workbook cannot show.
///
/// `sheets` holds every sheet of the call in workbook order, with the
/// `sheet_view` that applies to it. A hidden sheet that is also active,
/// selected or the first tab of its own dict was refused by
/// `extract_sheet_view`; this covers what needs every sheet:
///
/// - One sheet is active, and the first sheet when none sets `active`. With two,
///   rust_xlsxwriter takes the last and leaves both tabs selected.
/// - The active sheet cannot be hidden. With the first sheet hidden and no
///   other set active, the writer unhides it at save without a word; this also
///   keeps at least one sheet visible.
/// - One sheet is the first tab; with two, the writer takes the last.
/// - `False` on the sheet that is active, or the first tab, anyway cannot be
///   shown, and neither can `selected=False` on the active sheet, which Excel
///   always selects.
///
/// `keyword` is the workbook-wide `sheet_view` of `dfs_to_xlsx`, named in the
/// message when it is what sets the key on every sheet.
pub(crate) fn reject_sheet_state_conflicts(
    sheets: &[(&str, Option<&SheetView>)],
    keyword: Option<&SheetView>,
) -> Result<(), String> {
    let set_on = |pick: fn(&SheetView) -> Option<bool>| -> Vec<usize> {
        sheets
            .iter()
            .enumerate()
            .filter(|(_, (_, view))| view.and_then(pick) == Some(true))
            .map(|(index, _)| index)
            .collect()
    };
    let keyword_hint = |pick: fn(&SheetView) -> Option<bool>| {
        if keyword.and_then(pick) == Some(true) {
            ". The sheet_view keyword of dfs_to_xlsx applies to every sheet; set it in one \
             sheet's options instead"
        } else {
            ""
        }
    };
    let state = |index: usize| sheets[index].1;

    let active = set_on(|v| v.active);
    if let [first, second, ..] = active[..] {
        return Err(format!(
            "sheet_view: 'active' is True on sheets '{}' and '{}', and a workbook has one \
             active sheet{}",
            sheets[first].0,
            sheets[second].0,
            keyword_hint(|v| v.active)
        ));
    }
    let first_tab = set_on(|v| v.first_tab);
    if let [first, second, ..] = first_tab[..] {
        return Err(format!(
            "sheet_view: 'first_tab' is True on sheets '{}' and '{}', and a workbook has one \
             first tab{}",
            sheets[first].0,
            sheets[second].0,
            keyword_hint(|v| v.first_tab)
        ));
    }

    // The first sheet is active unless another sheet is set active.
    if let (None, Some(&(name, view))) = (active.first(), sheets.first()) {
        if view.is_some_and(SheetView::is_hidden) {
            return Err(format!(
                "sheet_view: sheet '{}' is hidden, and with no sheet set active=True the first \
                 sheet is the active one, which Excel cannot hide. Set active=True on a visible \
                 sheet",
                name
            ));
        }
        if view.and_then(|v| v.active) == Some(false) {
            return Err(format!(
                "sheet_view: sheet '{}' sets active=False, but with no sheet set active=True \
                 the first sheet is the active one. Set active=True on another sheet, or leave \
                 'active' out",
                name
            ));
        }
    }
    let active_index = active.first().copied().unwrap_or(0);
    if state(active_index).and_then(|v| v.selected) == Some(false) {
        return Err(format!(
            "sheet_view: sheet '{}' sets selected=False, but it is the active sheet, which \
             Excel always shows selected. Leave 'selected' out",
            sheets[active_index].0
        ));
    }
    if let (None, Some(&(name, view))) = (first_tab.first(), sheets.first()) {
        if view.and_then(|v| v.first_tab) == Some(false) {
            return Err(format!(
                "sheet_view: sheet '{}' sets first_tab=False, but with no sheet set \
                 first_tab=True the first sheet is the first tab. Set first_tab=True on another \
                 sheet, or leave 'first_tab' out",
                name
            ));
        }
    }
    Ok(())
}

pub(crate) fn apply_defined_names(
    workbook: &mut Workbook,
    defined_names: Option<&BTreeMap<String, String>>,
) -> Result<(), String> {
    if let Some(names) = defined_names {
        for (name, reference) in names {
            reject_reference_shaped_name(name)?;
            workbook
                .define_name(name, reference)
                .map_err(|e| format!("Failed to define name '{}': {}", name, e))?;
        }
    }
    Ok(())
}

/// A validated UTC second as the writer's date type, which formats it as
/// `YYYY-MM-DDTHH:MM:SSZ` in `docProps/core.xml` and `docProps/custom.xml`.
fn excel_datetime(moment: UtcSecond) -> Result<ExcelDateTime, String> {
    ExcelDateTime::from_ymd(moment.year, moment.month, moment.day)
        .and_then(|date| {
            date.and_hms(
                u16::from(moment.hour),
                moment.minute,
                f64::from(moment.second),
            )
        })
        .map_err(|e| format!("properties: {}", e))
}

/// A `DocProperties` setter for one text property.
type TextSetter = fn(DocProperties, &str) -> DocProperties;

/// Set the document properties of the workbook.
///
/// Every value was checked by `extract_properties`. With nothing set, the
/// empty dict included, the writer's own properties stay, so the workbook is
/// written as without the option. Without `created` the writer's default, the
/// time of the call, stays; with it, `dcterms:created` and `dcterms:modified`
/// both carry that moment, and two exports of the same data are byte-identical.
pub(crate) fn apply_properties(
    workbook: &mut Workbook,
    properties: Option<&DocumentProperties>,
) -> Result<(), String> {
    let Some(props) = properties.filter(|p| **p != DocumentProperties::default()) else {
        return Ok(());
    };
    let mut doc = DocProperties::new();
    let texts: [(&Option<String>, TextSetter); 10] = [
        (&props.title, |d, v| d.set_title(v)),
        (&props.subject, |d, v| d.set_subject(v)),
        (&props.author, |d, v| d.set_author(v)),
        (&props.manager, |d, v| d.set_manager(v)),
        (&props.company, |d, v| d.set_company(v)),
        (&props.category, |d, v| d.set_category(v)),
        (&props.keywords, |d, v| d.set_keywords(v)),
        (&props.comments, |d, v| d.set_comment(v)),
        (&props.status, |d, v| d.set_status(v)),
        (&props.hyperlink_base, |d, v| d.set_hyperlink_base(v)),
    ];
    for (value, set) in texts {
        if let Some(text) = value {
            doc = set(doc, text);
        }
    }
    if let Some(created) = props.created {
        doc = doc.set_creation_datetime(&excel_datetime(created)?);
    }
    for (name, value) in &props.custom {
        doc = match value {
            CustomPropertyValue::Text(text) => doc.set_custom_property(name, text.as_str()),
            CustomPropertyValue::Int(number) => doc.set_custom_property(name, *number),
            CustomPropertyValue::Real(number) => doc.set_custom_property(name, *number),
            CustomPropertyValue::Bool(flag) => doc.set_custom_property(name, *flag),
            CustomPropertyValue::DateTime(moment) => {
                doc.set_custom_property(name, &excel_datetime(*moment)?)
            }
        };
    }
    workbook.set_properties(&doc);
    Ok(())
}

/// The rows one frame occupies on its sheet, for the layout checks of a sheet
/// that holds several frames.
#[derive(Debug, Clone, Copy)]
pub(crate) struct FrameSpan {
    /// Position of the entry in the caller's `sheets` list.
    pub(crate) entry: usize,
    /// Zero-based first row: the header, or the first data row without one.
    pub(crate) start: u64,
    /// Zero-based row after the last one. Equal to `start` for a frame that
    /// writes nothing (no header and no rows).
    pub(crate) end: u64,
}

impl FrameSpan {
    fn is_empty(&self) -> bool {
        self.end == self.start
    }

    /// The span as Excel shows it: one-based and inclusive.
    fn rows(&self) -> String {
        format!("rows {}-{}", self.start + 1, self.end)
    }
}

/// Refuse two frames on one sheet whose rows intersect.
///
/// Every frame starts in column A, so rows are all there is to compare. A
/// frame that writes nothing occupies nothing and overlaps nothing.
pub(crate) fn reject_overlapping_frames(sheet: &str, spans: &[FrameSpan]) -> Result<(), String> {
    for (position, later) in spans.iter().enumerate() {
        for earlier in &spans[..position] {
            let disjoint = earlier.is_empty()
                || later.is_empty()
                || earlier.end <= later.start
                || later.end <= earlier.start;
            if !disjoint {
                return Err(format!(
                    "sheets[{}] and sheets[{}] overlap on sheet '{}': {} and {}. Move one of \
                     them with startrow.",
                    earlier.entry,
                    later.entry,
                    sheet,
                    earlier.rows(),
                    later.rows()
                ));
            }
        }
    }
    Ok(())
}

/// Refuse frames on one sheet that are not listed from top to bottom, which
/// `constant_memory` needs: it writes each row once, in order, and cannot go
/// back above a row it has written.
pub(crate) fn reject_frames_out_of_order(sheet: &str, spans: &[FrameSpan]) -> Result<(), String> {
    let mut lowest: Option<FrameSpan> = None;
    for span in spans.iter().filter(|span| !span.is_empty()) {
        if let Some(above) = lowest {
            if span.start < above.end {
                return Err(format!(
                    "sheet '{}': constant_memory=True writes rows in order, so sheets[{}] \
                     ({}) cannot follow sheets[{}] ({}). List the frames of a sheet from \
                     top to bottom.",
                    sheet,
                    span.entry,
                    span.rows(),
                    above.entry,
                    above.rows()
                ));
            }
        }
        lowest = Some(*span);
    }
    Ok(())
}

#[cfg(test)]
mod frame_layout_tests {
    use super::{reject_frames_out_of_order, reject_overlapping_frames, FrameSpan};

    fn span(entry: usize, start: u64, end: u64) -> FrameSpan {
        FrameSpan { entry, start, end }
    }

    #[test]
    fn frames_that_touch_do_not_overlap() {
        // Rows 1-3 and rows 4-6: the second starts on the row after the first.
        assert!(reject_overlapping_frames("S", &[span(0, 0, 3), span(1, 3, 6)]).is_ok());
        assert!(reject_overlapping_frames("S", &[span(0, 3, 6), span(1, 0, 3)]).is_ok());
    }

    #[test]
    fn one_shared_row_is_an_overlap_in_either_order() {
        for spans in [
            [span(0, 0, 3), span(1, 2, 5)],
            [span(0, 2, 5), span(1, 0, 3)],
        ] {
            let message = reject_overlapping_frames("S", &spans).unwrap_err();
            assert!(
                message.contains("sheets[0] and sheets[1] overlap on sheet 'S'"),
                "{message}"
            );
        }
    }

    #[test]
    fn the_message_gives_one_based_inclusive_rows() {
        let message = reject_overlapping_frames("S", &[span(0, 0, 3), span(1, 2, 5)]).unwrap_err();
        assert!(message.contains("rows 1-3 and rows 3-5"), "{message}");
    }

    #[test]
    fn a_frame_inside_another_and_a_third_frame_are_found() {
        assert!(reject_overlapping_frames("S", &[span(0, 0, 10), span(1, 4, 5)]).is_err());
        let message =
            reject_overlapping_frames("S", &[span(0, 0, 3), span(1, 5, 8), span(2, 7, 9)])
                .unwrap_err();
        assert!(message.contains("sheets[1] and sheets[2]"), "{message}");
    }

    #[test]
    fn an_empty_frame_overlaps_nothing() {
        assert!(reject_overlapping_frames("S", &[span(0, 0, 5), span(1, 2, 2)]).is_ok());
        assert!(reject_frames_out_of_order("S", &[span(0, 4, 8), span(1, 2, 2)]).is_ok());
    }

    #[test]
    fn frames_listed_bottom_first_are_out_of_order() {
        assert!(reject_frames_out_of_order("S", &[span(0, 0, 3), span(1, 3, 6)]).is_ok());
        let message = reject_frames_out_of_order("S", &[span(0, 5, 8), span(1, 0, 3)]).unwrap_err();
        assert!(
            message.contains("sheets[1] (rows 1-3) cannot follow sheets[0] (rows 6-8)"),
            "{message}"
        );
    }
}

#[test]
fn zip_write_failure_keeps_errno() {
    use std::io::{ErrorKind, Result, Write};

    struct Full;
    impl Write for Full {
        fn write(&mut self, _: &[u8]) -> Result<usize> {
            Err(ErrorKind::StorageFull.into())
        }

        fn flush(&mut self) -> Result<()> {
            Ok(())
        }
    }

    let error = Workbook::new().save_to_writer(Full).unwrap_err();
    assert_eq!(
        save_failure("export", &error).errno,
        Some(crate::errors::errno::ENOSPC)
    );
}
