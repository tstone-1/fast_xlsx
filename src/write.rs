//! Shared worksheet cell writers.

use crate::convert::ConvertError;
use crate::parse::{
    is_excel_date_serial, naive_date_to_excel, naive_datetime_to_excel, NaiveDate, NaiveDateTime,
    NaiveTime,
};
use crate::types::CellValue;
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyComplex, PyDate, PyDateTime, PyFloat, PyInt, PyString};
use rust_xlsxwriter::{Format, Worksheet, XlsxError};

/// Maximum safe integer for lossless f64 representation (2^53).
/// Integers beyond this range lose precision when cast to f64.
const MAX_SAFE_INT: i64 = 1 << 53;
const MAX_SAFE_INT_U64: u64 = MAX_SAFE_INT as u64;

/// Whether an integer of the given magnitude fits in an f64 without precision
/// loss. Single source of the overflow-to-string policy shared by every integer
/// write path (`write_int`, `write_uint`, and the `CellValue::Integer` arm).
fn int_fits_f64(magnitude: u64) -> bool {
    magnitude <= MAX_SAFE_INT_U64
}

/// Excel number format strings (shared with apply::apply_cells)
pub(crate) const DATE_NUM_FORMAT: &str = "yyyy-mm-dd";
pub(crate) const DATETIME_NUM_FORMAT: &str = "yyyy-mm-dd hh:mm:ss";

/// A caller's cell format, with the variants a date and a datetime value get.
///
/// A date is only readable as a date through its number format, and a caller's
/// `Format` carries one too: `General` unless they set `num_format`. Using the
/// caller's format as it stands therefore turned a bold date column into a
/// column of serial numbers (`46289` for 2026-09-24), with nothing to say so.
/// `Format::merge` keeps every property the caller set, the number format
/// included, and fills an unset one from the date default, which is the rule:
/// an explicit `num_format` wins, anything else keeps the date readable.
///
/// Built once per column or per `cells` entry, never per cell: a merge clones
/// the whole format. [`write_py_value_with_format`] takes this type rather than
/// a bare `Format` so a caller cannot hand it an unmerged one.
#[derive(Clone)]
pub(crate) struct CellFormat {
    value: Format,
    date: Format,
    datetime: Format,
}

impl CellFormat {
    pub(crate) fn new(format: Format) -> Self {
        let date = format.merge(&Format::new().set_num_format(DATE_NUM_FORMAT));
        let datetime = format.merge(&Format::new().set_num_format(DATETIME_NUM_FORMAT));
        CellFormat {
            value: format,
            date,
            datetime,
        }
    }
}

/// What [`write_py_value_with_format`] wrote a value as, for the total row of a
/// table, whose cell takes the format of its column's values.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum WrittenAs {
    /// A number, with the cell format's own number format.
    Number,
    /// A date, with the date variant of the cell format.
    Date,
    /// A datetime, with the datetime variant of the cell format.
    DateTime,
    /// Anything else: text, a bool, an empty cell.
    Other,
}

impl WrittenAs {
    /// The variant of `format` a cell written as `self` carries.
    pub(crate) fn pick(self, format: &CellFormat) -> &Format {
        match self {
            WrittenAs::Date => &format.date,
            WrittenAs::DateTime => &format.datetime,
            WrittenAs::Number | WrittenAs::Other => &format.value,
        }
    }

    /// The format a cell written as `self` carries, or `None` for no format:
    /// the same choice [`write_py_value_with_format`] makes.
    pub(crate) fn format<'a>(
        self,
        cell_format: Option<&'a CellFormat>,
        date_format: &'a Format,
        datetime_format: &'a Format,
    ) -> Option<&'a Format> {
        match self {
            WrittenAs::Date => Some(cell_format.map_or(date_format, |f| &f.date)),
            WrittenAs::DateTime => Some(cell_format.map_or(datetime_format, |f| &f.datetime)),
            WrittenAs::Number | WrittenAs::Other => cell_format.map(|f| &f.value),
        }
    }
}

/// Advancing a constant-memory sheet to the next row can fail while
/// flushing the previous row to its temporary file.
pub(crate) fn write_error(context: String, error: XlsxError) -> ConvertError {
    match error {
        XlsxError::IoError(io) => {
            ConvertError::File(crate::errors::FileFailure::from_io(context, &io))
        }
        other => ConvertError::Config(format!("{context}: {other}")),
    }
}

/// Write a string to a cell, applying column format if provided.
fn write_str(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: impl Into<String>,
    fmt: Option<&Format>,
) -> Result<(), ConvertError> {
    let s = val.into();
    if let Some(f) = fmt {
        worksheet.write_string_with_format(row, col, &s, f)
    } else {
        worksheet.write_string(row, col, &s)
    }
    .map(|_| ())
    .map_err(|e| {
        write_error(
            format!("Failed to write text at row {}, col {}", row, col),
            e,
        )
    })
}

/// Write a number to a cell, applying column format if provided.
fn write_num(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: f64,
    fmt: Option<&Format>,
) -> Result<(), ConvertError> {
    if let Some(f) = fmt {
        worksheet.write_number_with_format(row, col, val, f)
    } else {
        worksheet.write_number(row, col, val)
    }
    .map(|_| ())
    .map_err(|e| {
        write_error(
            format!("Failed to write number at row {}, col {}", row, col),
            e,
        )
    })
}

/// Write a boolean to a cell, applying column format if provided.
fn write_bool(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: bool,
    fmt: Option<&Format>,
) -> Result<(), ConvertError> {
    if let Some(f) = fmt {
        worksheet.write_boolean_with_format(row, col, val, f)
    } else {
        worksheet.write_boolean(row, col, val)
    }
    .map(|_| ())
    .map_err(|e| {
        write_error(
            format!("Failed to write boolean at row {}, col {}", row, col),
            e,
        )
    })
}

/// Write an integer, falling back to string for values beyond f64 precision.
fn write_int(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: i64,
    fmt: Option<&Format>,
) -> Result<WrittenAs, ConvertError> {
    if int_fits_f64(val.unsigned_abs()) {
        write_num(worksheet, row, col, val as f64, fmt).map(|()| WrittenAs::Number)
    } else {
        write_str(worksheet, row, col, val.to_string(), fmt).map(|()| WrittenAs::Other)
    }
}

fn write_uint(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: u64,
    fmt: Option<&Format>,
) -> Result<WrittenAs, ConvertError> {
    if int_fits_f64(val) {
        write_num(worksheet, row, col, val as f64, fmt).map(|()| WrittenAs::Number)
    } else {
        write_str(worksheet, row, col, val.to_string(), fmt).map(|()| WrittenAs::Other)
    }
}

/// Write a float, treating NaN/Inf as empty.
fn write_float(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: f64,
    fmt: Option<&Format>,
) -> Result<WrittenAs, ConvertError> {
    if val.is_nan() || val.is_infinite() {
        write_str(worksheet, row, col, "", fmt).map(|()| WrittenAs::Other)
    } else {
        write_num(worksheet, row, col, val, fmt).map(|()| WrittenAs::Number)
    }
}

/// Write the original text of a date or other scalar that has no Excel representation.
fn write_scalar_as_text(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Bound<'_, PyAny>,
    fmt: Option<&Format>,
    what: &str,
) -> Result<(), ConvertError> {
    let s = value
        .str()
        .map_err(|e| format!("Failed to convert {} to string: {}", what, e))
        .map_err(ConvertError::Config)?
        .to_string();
    write_str(worksheet, row, col, s, fmt)
}

/// Read `year`, `month` and `day` off a Python date or datetime.
///
/// The datetime branch reads six more attributes after these three; only the
/// shared head is here, so the two branches still differ where they actually
/// differ. `what` is "datetime" or "date", reproducing each branch's own
/// wording.
fn extract_ymd(value: &Bound<'_, PyAny>, what: &str) -> Result<(i32, u32, u32), String> {
    let year: i32 = value
        .getattr("year")
        .and_then(|v| v.extract())
        .map_err(|e| format!("Failed to extract {} year: {}", what, e))?;
    let month: u32 = value
        .getattr("month")
        .and_then(|v| v.extract())
        .map_err(|e| format!("Failed to extract {} month: {}", what, e))?;
    let day: u32 = value
        .getattr("day")
        .and_then(|v| v.extract())
        .map_err(|e| format!("Failed to extract {} day: {}", what, e))?;
    Ok((year, month, day))
}

/// Write a cell value to the worksheet with appropriate formatting.
pub(crate) fn write_cell(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: CellValue,
    date_format: &Format,
    datetime_format: &Format,
) -> Result<(), XlsxError> {
    match value {
        CellValue::Empty => {
            // rust_xlsxwriter emits nothing for an empty string, so this leaves
            // a genuinely blank cell: no `<c>` element, and COUNTA/COUNTBLANK
            // treat it as empty. Kept as an explicit write (rather than a skip)
            // so every cell goes through one path regardless of type.
            worksheet.write_string(row, col, "")?;
        }
        CellValue::Integer(v) => {
            if int_fits_f64(v.unsigned_abs()) {
                worksheet.write_number(row, col, v as f64)?;
            } else {
                worksheet.write_string(row, col, v.to_string())?;
            }
        }
        CellValue::Float(v) => {
            worksheet.write_number(row, col, v)?;
        }
        CellValue::Boolean(v) => {
            worksheet.write_boolean(row, col, v)?;
        }
        CellValue::Date(v) => {
            worksheet.write_number_with_format(row, col, v, date_format)?;
        }
        CellValue::DateTime(v) => {
            worksheet.write_number_with_format(row, col, v, datetime_format)?;
        }
        CellValue::String(v) => {
            worksheet.write_string(row, col, &v)?;
        }
    }
    Ok(())
}

/// Write a Python value to the worksheet with optional column format.
///
/// `date_format` and `datetime_format` apply when the cell has no format of its
/// own; with one, the date variants of `cell_format` do (see [`CellFormat`]).
pub(crate) fn write_py_value_with_format(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Bound<'_, PyAny>,
    date_format: &Format,
    datetime_format: &Format,
    cell_format: Option<&CellFormat>,
) -> Result<WrittenAs, ConvertError> {
    let column_format = cell_format.map(|f| &f.value);
    let date_format = cell_format.map_or(date_format, |f| &f.date);
    let datetime_format = cell_format.map_or(datetime_format, |f| &f.datetime);

    // Check for None first.
    if value.is_none() {
        return write_str(worksheet, row, col, "", column_format).map(|()| WrittenAs::Other);
    }

    // Boolean first (before int, since bool is subclass of int in Python).
    if let Ok(b) = value.cast::<PyBool>() {
        return write_bool(worksheet, row, col, b.is_true(), column_format)
            .map(|()| WrittenAs::Other);
    }

    if let Ok(i) = value.cast::<PyInt>() {
        if let Ok(val) = i.extract::<i64>() {
            return write_int(worksheet, row, col, val, column_format);
        }
        let s = i
            .str()
            .map_err(|e| format!("Failed to convert Python int to string: {}", e))
            .map_err(ConvertError::Config)?
            .to_string();
        return write_str(worksheet, row, col, s, column_format).map(|()| WrittenAs::Other);
    }

    if let Ok(f) = value.cast::<PyFloat>() {
        if let Ok(val) = f.extract::<f64>() {
            return write_float(worksheet, row, col, val, column_format);
        }
    }

    if let Ok(s) = value.cast::<PyString>() {
        return write_str(worksheet, row, col, s.to_string(), column_format)
            .map(|()| WrittenAs::Other);
    }

    let type_name = value
        .get_type()
        .name()
        .map_err(|e| format!("Failed to get type name: {}", e))
        .map_err(ConvertError::Config)?
        .to_string();

    if type_name == "NAType" || type_name == "NaTType" {
        return write_str(worksheet, row, col, "", column_format).map(|()| WrittenAs::Other);
    }

    // numpy scalar bool. Checked after the `PyBool` cast above (which only
    // matches real Python bool) and before the generic int/float fallbacks
    // below, since `np.bool_`/`np.bool` satisfies `__index__` and would
    // otherwise be silently written as the number 0/1. The type name is
    // "bool_" on numpy 1.x and "bool" on numpy 2.x.
    if type_name == "bool_" || type_name == "bool" {
        if let Ok(val) = value.extract::<bool>() {
            return write_bool(worksheet, row, col, val, column_format).map(|()| WrittenAs::Other);
        }
    }

    if type_name == "datetime64" {
        // NumPy's original ISO representation works at every unit. Converting
        // a distant date to microseconds first can wrap it into an ordinary
        // date, or raise on overflow, depending on the unit and NumPy version.
        let iso = value
            .str()
            .map_err(|e| format!("Failed to read numpy datetime64: {}", e))
            .map_err(ConvertError::Config)?;
        let iso = iso
            .extract::<&str>()
            .map_err(|e| format!("Failed to read numpy datetime64: {}", e))
            .map_err(ConvertError::Config)?;
        if iso == "NaT" {
            return write_str(worksheet, row, col, "", column_format).map(|()| WrittenAs::Other);
        }
        let year = iso.split('-').next().and_then(|s| s.parse::<u16>().ok());
        if !year.is_some_and(|y| (1900..=9999).contains(&y)) {
            return write_str(worksheet, row, col, iso, column_format).map(|()| WrittenAs::Other);
        }

        let us_since_epoch: i64 = value
            .call_method1("astype", ("datetime64[us]",))
            .and_then(|v| v.call_method1("astype", ("int64",)))
            .and_then(|v| v.call_method0("item"))
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to convert numpy datetime64 scalar: {}", e))
            .map_err(ConvertError::Config)?;
        let seconds = us_since_epoch.div_euclid(1_000_000);
        let nanosecond = (us_since_epoch.rem_euclid(1_000_000) as u32)
            .checked_mul(1_000)
            .ok_or_else(|| {
                ConvertError::Config(
                    "numpy datetime64 microsecond remainder exceeds nanosecond range".into(),
                )
            })?;
        let dt = NaiveDateTime::from_unix_seconds(seconds, nanosecond)
            .ok_or_else(|| format!("Invalid numpy datetime64 timestamp: {}", us_since_epoch))
            .map_err(ConvertError::Config)?;
        let excel_dt = naive_datetime_to_excel(dt);
        if !is_excel_date_serial(excel_dt) {
            return write_str(worksheet, row, col, iso, column_format).map(|()| WrittenAs::Other);
        }
        return write_num(worksheet, row, col, excel_dt, Some(datetime_format))
            .map(|()| WrittenAs::DateTime);
    }

    // A frame whose columns are all timedeltas reaches here as numpy
    // `timedelta64` scalars, and a missing one is `timedelta64('NaT')`: its type
    // name is neither `NaTType` (that is pandas' NaT, which a frame with any
    // other column type yields) nor `datetime64`, so without this check it fell
    // through to `str()` and was written as the text `NaT`. NaT is `i64::MIN`
    // in every unit. Only the missing value
    // is handled here: a present duration still takes the `str()` path below,
    // whose text is part of the 1.x output.
    if type_name == "timedelta64" {
        let ticks: i64 = value
            .call_method1("astype", ("int64",))
            .and_then(|v| v.call_method0("item"))
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to convert numpy timedelta64 scalar: {}", e))
            .map_err(ConvertError::Config)?;
        if ticks == i64::MIN {
            return write_str(worksheet, row, col, "", column_format).map(|()| WrittenAs::Other);
        }
    }

    // Datetime before date, since datetime is subclass of date. Use a typed
    // isinstance-style check (via `cast::<PyDateTime>`) so subclasses such as
    // pendulum.DateTime or freezegun's FakeDatetime are caught here too,
    // instead of falling through to the generic str() path below. The
    // type-name comparisons are kept as a defensive fast path/fallback
    // (pandas Timestamp is itself a datetime subclass, so the typed check
    // already covers it, but the string check costs nothing extra here).
    if value.cast::<PyDateTime>().is_ok() || type_name == "datetime" || type_name == "Timestamp" {
        let (year, month, day) = extract_ymd(value, "datetime").map_err(ConvertError::Config)?;
        let hour: u32 = value
            .getattr("hour")
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to extract datetime hour: {}", e))
            .map_err(ConvertError::Config)?;
        let minute: u32 = value
            .getattr("minute")
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to extract datetime minute: {}", e))
            .map_err(ConvertError::Config)?;
        let second: u32 = value
            .getattr("second")
            .and_then(|v| v.extract())
            .map_err(|e| format!("Failed to extract datetime second: {}", e))
            .map_err(ConvertError::Config)?;
        let microsecond: u32 = value
            .getattr("microsecond")
            .and_then(|v| v.extract())
            .unwrap_or(0);
        let nanosecond_remainder: u32 = value
            .getattr("nanosecond")
            .and_then(|v| v.extract())
            .unwrap_or(0);
        let nanosecond = microsecond
            .checked_mul(1_000)
            .and_then(|v| v.checked_add(nanosecond_remainder))
            .ok_or_else(|| {
                ConvertError::Config("Datetime fractional seconds exceed nanosecond range".into())
            })?;

        let date = NaiveDate::from_ymd_opt(year, month, day)
            .ok_or_else(|| {
                format!(
                    "Invalid datetime date: year={}, month={}, day={}",
                    year, month, day
                )
            })
            .map_err(ConvertError::Config)?;
        let time = NaiveTime::from_hms_nano_opt(hour, minute, second, nanosecond)
            .ok_or_else(|| {
                format!(
                    "Invalid datetime time: hour={}, minute={}, second={}, nanosecond={}",
                    hour, minute, second, nanosecond
                )
            })
            .map_err(ConvertError::Config)?;
        let dt = NaiveDateTime::new(date, time);
        let excel_dt = naive_datetime_to_excel(dt);
        if !is_excel_date_serial(excel_dt) {
            return write_scalar_as_text(worksheet, row, col, value, column_format, "datetime")
                .map(|()| WrittenAs::Other);
        }
        return write_num(worksheet, row, col, excel_dt, Some(datetime_format))
            .map(|()| WrittenAs::DateTime);
    }

    // Typed check first, same rationale as the datetime branch above; this
    // branch is only reached for plain dates because the datetime branch
    // (checked first) already returns for any datetime/subclass instance,
    // even though `PyDate` would also match those (datetime is-a date).
    if value.cast::<PyDate>().is_ok() || type_name == "date" {
        let (year, month, day) = extract_ymd(value, "date").map_err(ConvertError::Config)?;

        let date = NaiveDate::from_ymd_opt(year, month, day)
            .ok_or_else(|| format!("Invalid date: year={}, month={}, day={}", year, month, day))
            .map_err(ConvertError::Config)?;
        let excel_date = naive_date_to_excel(date);
        if !is_excel_date_serial(excel_date) {
            return write_scalar_as_text(worksheet, row, col, value, column_format, "date")
                .map(|()| WrittenAs::Other);
        }
        return write_num(worksheet, row, col, excel_date, Some(date_format))
            .map(|()| WrittenAs::Date);
    }

    // numpy scalar int (before f64 to avoid precision loss).
    if let Ok(val) = value.extract::<i64>() {
        return write_int(worksheet, row, col, val, column_format);
    }

    if let Ok(val) = value.extract::<u64>() {
        return write_uint(worksheet, row, col, val, column_format);
    }

    // NumPy complex scalars implement float() by discarding the imaginary part.
    // dtype.kind also covers complex64 and extended-precision NumPy scalars,
    // which do not inherit from Python's complex.
    if value.is_instance_of::<PyComplex>()
        || value
            .getattr("dtype")
            .and_then(|dtype| dtype.getattr("kind"))
            .and_then(|kind| kind.extract::<String>())
            .is_ok_and(|kind| kind == "c")
    {
        return write_scalar_as_text(worksheet, row, col, value, column_format, "complex value")
            .map(|()| WrittenAs::Other);
    }

    // numpy scalar float.
    if let Ok(val) = value.extract::<f64>() {
        return write_float(worksheet, row, col, val, column_format);
    }

    let s = value
        .str()
        .map_err(|e| format!("Failed to convert value to string: {}", e))
        .map_err(ConvertError::Config)?
        .to_string();
    write_str(worksheet, row, col, s, column_format).map(|()| WrittenAs::Other)
}

#[cfg(test)]
mod tests {
    use super::{int_fits_f64, write_error, ConvertError, XlsxError, MAX_SAFE_INT};

    #[test]
    fn flushing_a_row_keeps_the_io_error() {
        let io = std::io::Error::from(std::io::ErrorKind::StorageFull);
        let failure = write_error("Failed to write text".into(), XlsxError::IoError(io));
        let ConvertError::File(file) = failure else {
            panic!("a failed flush is a file error");
        };
        assert_eq!(file.errno, Some(crate::errors::errno::ENOSPC));
        assert!(file.message.starts_with("Failed to write text: "));
    }

    /// The cutoff is a claim about IEEE-754, so check the claim rather than the
    /// constant.
    ///
    /// `int_fits_f64` says every magnitude up to and including 2^53 survives a
    /// round trip through `f64`. That is only worth asserting against the
    /// hardware: a test comparing the constant to itself would pass with the
    /// boundary set anywhere at all.
    #[test]
    fn the_cutoff_is_where_f64_actually_stops_being_exact() {
        for magnitude in [1u64, 2, MAX_SAFE_INT as u64 - 1, MAX_SAFE_INT as u64] {
            assert!(int_fits_f64(magnitude), "{} should fit", magnitude);
            assert_eq!(
                magnitude as f64 as u64, magnitude,
                "{} claimed to fit but does not round-trip",
                magnitude
            );
        }

        // 2^53 + 1 is the first integer f64 cannot represent: it rounds to
        // 2^53, so the round trip silently returns a different number. This is
        // the whole reason for the string fallback.
        let first_lossy = MAX_SAFE_INT as u64 + 1;
        assert!(!int_fits_f64(first_lossy));
        assert_ne!(first_lossy as f64 as u64, first_lossy);
    }

    /// Both extremes of `i64` take the string path, `i64::MIN` included.
    ///
    /// `i64::MIN.abs()` overflows, and in a release build (no overflow checks)
    /// it wraps back to `i64::MIN`, which compares as *less* than the cutoff --
    /// so the one value most in need of the string fallback would have taken
    /// the lossy numeric path. `unsigned_abs` is what makes this pass; the test
    /// exists so a revert to `abs()` cannot go unnoticed.
    #[test]
    fn both_i64_extremes_are_too_large_for_f64() {
        assert!(!int_fits_f64(i64::MAX.unsigned_abs()));
        assert!(!int_fits_f64(i64::MIN.unsigned_abs()));
        assert_eq!(i64::MIN.unsigned_abs(), 1u64 << 63);
    }

    /// Magnitude, not value: the cutoff is symmetric about zero.
    #[test]
    fn the_cutoff_is_symmetric() {
        for v in [MAX_SAFE_INT, -MAX_SAFE_INT] {
            assert!(int_fits_f64(v.unsigned_abs()));
        }
        for v in [MAX_SAFE_INT + 1, -(MAX_SAFE_INT + 1)] {
            assert!(!int_fits_f64(v.unsigned_abs()));
        }
    }
}
