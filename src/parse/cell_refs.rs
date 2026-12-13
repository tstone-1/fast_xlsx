/// Excel's last row, 1-based. `parse_cell_ref` bounds the column at XFD but
/// deliberately not the row (a row past the grid is caught by the writer), so
/// the name checks below apply this bound themselves.
pub(crate) const MAX_ROW_1BASED: u32 = 1_048_576;

/// Excel's last column, 1-based (XFD).
pub(crate) const MAX_COLUMN_1BASED: u32 = 16_384;

/// True when `name` is a string Excel would read as a cell reference, and is
/// therefore not usable as a table name or a defined name.
///
/// Excel forbids a name that collides with a reference to a cell **that
/// exists**, and the grid bound is the whole subtlety: `"AAAA1"` and
/// `"A1048577"` name no cell (the grid stops at XFD1048576), so Excel accepts
/// both as ordinary names and refusing them would reject input Excel takes. The
/// check is therefore shape-then-grid — the A1 shape is confirmed by
/// [`parse_cell_ref`], which owns the XFD column bound, plus the row bound
/// applied here — rather than a letters-then-digits regex, which would over-reach
/// by exactly those cases.
///
/// Also covered are bare `"R"`/`"C"`/`"RC"` in either case — reserved by Excel
/// as row/column selection shortcuts, not references themselves — and the R1C1
/// forms `R<row>C<col>` with either index optional (`"RC"`, `"R1C1"`, `"R1C"`,
/// `"RC1"`), again only within the grid.
///
/// Excel stops reading an R1C1 form at the end of the index and ignores
/// whatever follows, so `"R2D2"` is the reference `R2` with `D2` trailing. It
/// draws the same recovery prompt as `"R1C1"` — measured on Excel 16.112 for
/// `"R2D2"`, `"C3PO"`, `"R1_total"`, `"R1C1x"` and `"R1C16385"`, with `"RCx"`
/// (no index at all) opening clean as the control (rust_xlsxwriter#189). Only
/// the leading index is therefore bounded by the grid: `"R1C16385"` addresses
/// no cell, but Excel has already committed to row 1 by the time it reaches the
/// column.
///
/// Case-insensitive throughout (`"q1"` is as much a reference as `"Q1"`). A
/// zero-padded row is still a reference: a table named `"A01"` draws the same
/// recovery prompt from Excel as `"Q1"` (measured, Excel 16.112), so the digits
/// are judged by the row they parse to, not their spelling. Row 0 (`"A0"`)
/// parses to no row and stays a legal name.
pub(crate) fn looks_like_cell_reference(name: &str) -> bool {
    is_a1_cell_reference(name) || is_reserved_r1c1_name(name)
}

/// The `A1` half of [`looks_like_cell_reference`].
fn is_a1_cell_reference(name: &str) -> bool {
    let letters = name.chars().take_while(|c| c.is_ascii_alphabetic()).count();
    // Every counted char is ASCII, so the char count is also the byte offset.
    if letters == 0 || letters > 3 {
        return false;
    }
    let digits = &name[letters..];
    if digits.is_empty() || !digits.chars().all(|c| c.is_ascii_digit()) {
        return false;
    }
    // Delegating the column bound keeps one definition of "which columns
    // exist"; `parse_cell_ref` errors past XFD. It also owns the bound on the
    // digit string, by failing to parse a row that overflows `u32` — a length
    // cap here would instead have made `"A00000001"` a legal name, and a
    // zero-padded row is still a row.
    match parse_cell_ref(name) {
        Ok((row_0based, _)) => row_0based < MAX_ROW_1BASED,
        Err(_) => false,
    }
}

/// The R1C1 half of [`looks_like_cell_reference`].
///
/// The trailing-character rule is why this is a prefix test rather than a whole
/// string test: see [`looks_like_cell_reference`] for what Excel does with
/// `"R2D2"`.
fn is_reserved_r1c1_name(name: &str) -> bool {
    // The bare selection shortcuts, which carry no index to bound.
    if name.eq_ignore_ascii_case("r")
        || name.eq_ignore_ascii_case("c")
        || name.eq_ignore_ascii_case("rc")
    {
        return true;
    }

    // Split at the first digit: what precedes it is the R/C prefix, the digits
    // that follow are the index, and anything after those digits is what Excel
    // ignores. An ASCII digit is always a char boundary, so the split is safe.
    let Some(split) = name.find(|c: char| c.is_ascii_digit()) else {
        return false;
    };
    let (prefix, tail) = name.split_at(split);
    let index = &tail[..tail.chars().take_while(|c| c.is_ascii_digit()).count()];

    if prefix.eq_ignore_ascii_case("r") {
        addresses(index, MAX_ROW_1BASED)
    } else if prefix.eq_ignore_ascii_case("c") || prefix.eq_ignore_ascii_case("rc") {
        addresses(index, MAX_COLUMN_1BASED)
    } else {
        false
    }
}

/// True when `digits` names a row or column that exists.
///
/// A row or column past the grid addresses nothing, so the name is Excel's to
/// take: `"R1048577C1"` is an ordinary name.
fn addresses(digits: &str, max_1based: u32) -> bool {
    matches!(digits.parse::<u32>(), Ok(n) if n >= 1 && n <= max_1based)
}

/// Parse a cell reference like "A1" into (row, col) - 0-based
pub(crate) fn parse_cell_ref(cell_ref: &str) -> Result<(u32, u16), String> {
    parse_a1(cell_ref, false)
}

/// A formula reference can anchor its column and row with '$'. Its row
/// must exist because some drawing writers store references verbatim.
pub(crate) fn parse_anchored_cell_ref(cell_ref: &str) -> Result<(u32, u16), String> {
    let (row, col) = parse_a1(cell_ref, true)?;
    if row >= MAX_ROW_1BASED {
        return Err(format!(
            "Cell '{cell_ref}' exceeds Excel's last row ({MAX_ROW_1BASED})"
        ));
    }
    Ok((row, col))
}

fn parse_a1(cell_ref: &str, allow_anchors: bool) -> Result<(u32, u16), String> {
    // ASCII-only fold: `to_uppercase` maps `ß` to `SS` and `ı` (dotless i) to
    // `I`, so `"ß1"` was accepted as column SS and `"ı1"` as I1. With an ASCII
    // fold a non-ASCII letter stays as it is and fails the letter check below
    // with the same error as any other invalid reference.
    let cell_ref = cell_ref.trim().to_ascii_uppercase();
    if cell_ref.is_empty() {
        return Err("Empty cell reference".to_string());
    }

    // Find where letters end and numbers begin
    let body = if allow_anchors {
        cell_ref.strip_prefix('$').unwrap_or(&cell_ref)
    } else {
        &cell_ref
    };
    let col_end = body.chars().take_while(|c| c.is_ascii_alphabetic()).count();
    if col_end == 0 {
        return Err(format!(
            "Invalid cell reference '{}': no column letters",
            cell_ref
        ));
    }

    let (col_str, row_str) = body.split_at(col_end);
    let row_str = if allow_anchors {
        row_str.strip_prefix('$').unwrap_or(row_str)
    } else {
        row_str
    };

    if row_str.is_empty() {
        return Err(format!(
            "Invalid cell reference '{}': no row number",
            cell_ref
        ));
    }

    // Convert column letters to 0-based index (A=0, B=1, ..., Z=25, AA=26, etc.)
    // Use checked arithmetic to detect overflow on adversarial input
    let col_u32: u32 = col_str
        .chars()
        .try_fold(0u32, |acc, c| {
            acc.checked_mul(26)?.checked_add(c as u32 - 'A' as u32 + 1)
        })
        .ok_or_else(|| format!("Column '{}' is too large", col_str))?
        .saturating_sub(1);
    if col_u32 > 16383 {
        return Err(format!(
            "Column '{}' exceeds Excel's maximum column (XFD = 16384)",
            col_str
        ));
    }
    let col = col_u32 as u16;

    // Parse row number (Excel rows are 1-based, so must be >= 1)
    let invalid_row = || format!("Invalid row number in cell reference '{}'", cell_ref);
    if !row_str.bytes().all(|b| b.is_ascii_digit()) {
        return Err(invalid_row());
    }
    let row_1based: u32 = row_str.parse().map_err(|_| invalid_row())?;

    if row_1based == 0 {
        return Err(format!(
            "Invalid cell reference '{}': row number must be >= 1 (Excel rows are 1-based)",
            cell_ref
        ));
    }

    // Convert to 0-based index
    let row = row_1based - 1;

    Ok((row, col))
}

/// Sweep row boundaries, keeping the active, disjoint column intervals ordered.
/// Even a full-sheet range costs two events. End events precede starts on the
/// same row so adjacent ranges never conflict.
pub(crate) fn check_disjoint_ranges<'a>(
    context: &str,
    ranges: impl Iterator<Item = (&'a str, (u32, u16, u32, u16))>,
) -> Result<(), String> {
    let mut events = Vec::new();
    for (address, (top, left, bottom, right)) in ranges {
        events.push((top, true, left, right, address));
        events.push((bottom + 1, false, left, right, address));
    }
    events.sort_unstable();
    let mut active = std::collections::BTreeMap::new();
    for (_, start, left, right, address) in events {
        if !start {
            active.remove(&left);
            continue;
        }
        // If the rightmost candidate ends before our start, all earlier
        // disjoint intervals must also end before our start.
        if let Some((_, &(end, other))) = active.range(..=right).next_back() {
            if end >= left {
                return Err(format!("{context}: '{address}' and '{other}' overlap"));
            }
        }
        active.insert(left, (right, address));
    }
    Ok(())
}

/// Parse a cell range like "A1:D1" into (first_row, first_col, last_row, last_col) - 0-based
pub(crate) fn parse_cell_range(range_str: &str) -> Result<(u32, u16, u32, u16), String> {
    parse_range_with(range_str, parse_cell_ref)
}

/// Parse a single cell or range used in a chart or sparkline formula.
pub(crate) fn parse_anchored_range(range_str: &str) -> Result<(u32, u16, u32, u16), String> {
    if range_str.contains(':') {
        parse_range_with(range_str, parse_anchored_cell_ref)
    } else {
        parse_anchored_cell_ref(range_str).map(|(r, c)| (r, c, r, c))
    }
}

fn parse_range_with(
    range_str: &str,
    parse: fn(&str) -> Result<(u32, u16), String>,
) -> Result<(u32, u16, u32, u16), String> {
    let parts: Vec<&str> = range_str.split(':').collect();
    if parts.len() != 2 {
        return Err(format!(
            "Invalid cell range '{}': expected format 'A1:B2'",
            range_str
        ));
    }

    let (first_row, first_col) = parse(parts[0])?;
    let (last_row, last_col) = parse(parts[1])?;

    if first_row > last_row || first_col > last_col {
        return Err(format!(
            "Invalid cell range '{}': first cell must precede the last cell (top-left to bottom-right)",
            range_str
        ));
    }

    Ok((first_row, first_col, last_row, last_col))
}

#[cfg(test)]
mod cell_ref_tests {
    use super::parse_cell_ref;

    #[test]
    fn letters_that_uppercase_to_ascii_are_not_column_letters() {
        // Each of these was accepted under a Unicode uppercase: `ß` folds to
        // `SS`, dotless `ı` to `I`, long `ſ` to `S`. The ASCII spelling beside
        // each is the control that the reference itself is fine.
        for (unicode, ascii) in [("ß1", "SS1"), ("ı1", "I1"), ("ſ1", "S1"), ("aß1", "ASS1")] {
            assert!(parse_cell_ref(ascii).is_ok(), "control '{}' refused", ascii);
            let err = parse_cell_ref(unicode).expect_err(unicode);
            assert!(
                err.starts_with("Invalid "),
                "'{}' gave an unexpected error: {}",
                unicode,
                err
            );
        }
        assert_eq!(
            parse_cell_ref("ß1"),
            Err("Invalid cell reference 'ß1': no column letters".to_string())
        );
    }
}

#[cfg(test)]
mod name_shape_tests {
    use super::looks_like_cell_reference;

    #[test]
    fn a1_shaped_names_inside_the_grid_are_references() {
        // "A01" is here because it was measured, not assumed: Excel 16.112
        // offers to repair a workbook whose table is named "A01" exactly as it
        // does for "Q1", so a zero-padded row counts as a reference.
        for name in ["A1", "Q1", "a1", "q1", "ABC123", "XFD1048576", "Z9", "A01"] {
            assert!(
                looks_like_cell_reference(name),
                "'{}' should read as a cell reference",
                name
            );
        }
    }

    #[test]
    fn shapes_beyond_the_grid_are_legal_names() {
        // The control that makes the bound mean something: each of these is
        // letters-then-digits and would be caught by a naive regex, but names
        // no cell, so Excel accepts it as an ordinary name.
        for name in [
            "AAAA1",     // 4 letters: past XFD
            "XFE1",      // one column past XFD
            "A1048577",  // one row past the last
            "A0",        // row 0 does not exist
            "A00",       // zero-padded row 0 still does not exist
            "A12345678", // 8 digits, past the row space
        ] {
            assert!(
                !looks_like_cell_reference(name),
                "'{}' names no cell and must stay a legal name",
                name
            );
        }
    }

    #[test]
    fn ordinary_names_are_not_references() {
        // "RCx" carries no index, so Excel reads no reference in it and opens
        // the workbook clean (measured) — it is the control for the
        // trailing-character rule below, which would otherwise be satisfied by
        // refusing everything that starts with an R or a C.
        for name in [
            "Sales",
            "Q1_Sales",
            "_Q1",
            "Table1x",
            "data2024x",
            "RCx",
            "Rate1",
            "Costs2024",
        ] {
            assert!(
                !looks_like_cell_reference(name),
                "'{}' should be a legal name",
                name
            );
        }
    }

    #[test]
    fn reserved_r1c1_forms_are_references() {
        for name in ["R", "C", "r", "c", "RC", "R1C1", "r1c1", "R1C", "RC1"] {
            assert!(
                looks_like_cell_reference(name),
                "'{}' is reserved by Excel",
                name
            );
        }
    }

    #[test]
    fn characters_after_a_complete_r1c1_reference_are_ignored() {
        // Excel 16.112 offers to repair a workbook whose table is named any of
        // these, exactly as it does for "R1C1" (measured, rust_xlsxwriter#189).
        // "R1C16385" is here because it is the one that looks wrong: the column
        // is past the grid, but Excel has read row 1 and stopped.
        for name in [
            "R2D2", "C3PO", "R1_total", "R1C1x", "R1C1D", "R1C16385", "R1C0",
        ] {
            assert!(
                looks_like_cell_reference(name),
                "'{}' is the reference Excel reads before the trailing text",
                name
            );
        }
    }

    #[test]
    fn r1c1_indices_outside_the_grid_are_legal_names() {
        // The *leading* index is what has to exist. Both of these name a row
        // that does not, so there is no reference to trail anything off.
        for name in ["R1048577C1", "R0C1"] {
            assert!(
                !looks_like_cell_reference(name),
                "'{}' addresses nothing and must stay a legal name",
                name
            );
        }
    }

    #[test]
    fn empty_and_whitespace_are_not_references() {
        // `parse_cell_ref` trims its input, so these say the shape check runs
        // on the raw string before delegating.
        for name in ["", " ", " A1", "A1 "] {
            assert!(!looks_like_cell_reference(name), "'{}' matched", name);
        }
    }
}
