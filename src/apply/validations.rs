//! Data validation application helpers.

use crate::parse::{
    is_excel_date_serial, matches_pattern, naive_datetime_to_excel, NaiveDate, NaiveDateTime,
    NaiveTime,
};
use crate::types::{pytype_name, reject_array_constant, OptionMap, ValidationConfig};
use indexmap::IndexMap;
use pyo3::prelude::*;
use pyo3::types::{PyDate, PyDateTime, PyString, PyTime};
use rust_xlsxwriter::{
    DataValidation, DataValidationErrorStyle, DataValidationRule, Formula, IntoDataValidationValue,
    Worksheet,
};

/// Every validation type accepts `type` plus the shared input/error
/// title/message keys; only the type-specific keys (e.g. `values`, or
/// `min`/`max`) differ. Combine them here instead of indexing into a shared
/// keys array positionally at each call site.
fn keys_with(extra: &[&'static str]) -> Vec<&'static str> {
    let mut keys = vec!["type"];
    keys.extend_from_slice(extra);
    keys.extend_from_slice(&[
        "input_title",
        "input_message",
        "error_title",
        "error_message",
        "ignore_blank",
        "show_input_message",
        "show_error_message",
        "error_style",
    ]);
    keys
}

/// The type-specific keys of the four types that take a rule: two bounds, or a
/// comparison `criteria` with the operands it needs.
const RULE_KEYS: [&str; 4] = ["min", "max", "criteria", "value"];

/// Extract an `i32` field for `whole_number` validation's `min`/`max`.
/// rust_xlsxwriter's whole-number validation is bounded to the `i32` range;
/// a Python int outside it (e.g. `3_000_000_000`) previously surfaced as the
/// generic "'max' must be an integer, got int" — misleading, since it *is*
/// an integer, just out of range for this validation type. Distinguish that
/// case from an actual type mismatch. Kept bespoke (not an `OptionMap`
/// method) because of that out-of-range wording, which no other feature needs.
fn validation_i32_field(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<i32>, String> {
    let Some(entry) = view.get(key) else {
        return Ok(None);
    };
    let bound = entry.bind(view.py());
    if bound.is_none() {
        return Ok(None);
    }
    if bound.is_instance_of::<pyo3::types::PyBool>() {
        return Err(format!(
            "{}: '{}' must be an integer, got bool",
            view.context(),
            key
        ));
    }
    if let Ok(v) = bound.extract::<i32>() {
        return Ok(Some(v));
    }
    if let Ok(v) = bound.extract::<i64>() {
        return Err(format!(
            "{}: '{}' must be within the i32 range ({}..={}) for \
             whole_number validation, got {}",
            view.context(),
            key,
            i32::MIN,
            i32::MAX,
            v
        ));
    }
    // A Python int too large even for i64 (e.g. 2**70) still needs the
    // i32-range message, not the misleading generic "must be an integer"
    // fallback below (it *is* an integer, just wildly out of range). The
    // value itself may be too large to embed cleanly, so the message omits
    // it rather than reaching for `str()`.
    if bound.is_instance_of::<pyo3::types::PyInt>() {
        return Err(format!(
            "{}: '{}' must be within the i32 range ({}..={}) for \
             whole_number validation, got an out-of-range integer",
            view.context(),
            key,
            i32::MIN,
            i32::MAX
        ));
    }
    Err(format!(
        "{}: '{}' must be an integer, got {}",
        view.context(),
        key,
        pytype_name(bound)
    ))
}

/// Excel's largest number, as Excel itself displays it.
const EXCEL_MAX_NUMBER: f64 = 9.99999999999999e307;

/// Extract a finite `f64` for `decimal` validation's `min`/`max` that Excel
/// can hold.
///
/// A finite bound above Excel's largest number (`1e308`, `sys.float_info.max`)
/// is written out as a 309-digit formula, and Excel refuses to open the
/// workbook (measured in Excel 16.0 for both; `9.99999999999999e307` opens).
/// `sys.float_info.max` is what a caller who wants "no upper bound" reaches for
/// next after `inf` is refused, so it is refused here too, naming the limit.
fn validation_decimal_field(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<f64>, String> {
    let value = view.finite_f64(key)?;
    if let Some(v) = value {
        if v.abs() > EXCEL_MAX_NUMBER {
            return Err(format!(
                "{}: '{}' is {:e}, beyond Excel's largest number 9.99999999999999E+307; \
                 leave the bound out for a one-sided rule",
                view.context(),
                key,
                v
            ));
        }
    }
    Ok(value)
}

/// The rule for a `min`/`max` pair: `Between` when both are given, a one-sided
/// rule when only one is, `None` when neither is.
///
/// One-sided rather than `Between` with the type's extreme as the missing
/// bound: for `decimal` that extreme was `f64::MAX`, written out as a 309-digit
/// number above Excel's largest (9.99999999999999E+307), and Excel refused to
/// open the workbook. The one-sided form opens for all three numeric types.
fn bounds_rule<T: IntoDataValidationValue>(
    min: Option<T>,
    max: Option<T>,
) -> Option<DataValidationRule<T>> {
    match (min, max) {
        (Some(min), Some(max)) => Some(DataValidationRule::Between(min, max)),
        (Some(min), None) => Some(DataValidationRule::GreaterThanOrEqualTo(min)),
        (None, Some(max)) => Some(DataValidationRule::LessThanOrEqualTo(max)),
        (None, None) => None,
    }
}

/// Describe why a `values` entry is not a list of strings.
///
/// Hand-written because `values` is the one field here that extracts into a
/// `Vec<String>` rather than a scalar, so no [`OptionMap`] accessor covers it.
/// It must still name the key and the offending Python type itself: letting the
/// `PyErr` from a failed `extract()` render into the message embeds a demoted
/// exception class name (`TypeError: 'int' object is not an instance of
/// 'Sequence'`) in the text of a `ConfigurationError`, which reads as the wrong
/// class having been raised.
///
/// When the value is an iterable, the first item that is not a string is named
/// by index — a list of ints is a far commoner mistake than a non-list, and
/// "got list" would say nothing about it. Strings are excluded from that walk:
/// a `str` is iterable and every character extracts, so it would report no bad
/// item and pay for the walk anyway.
fn values_type_error(bound: &Bound<'_, PyAny>, context: &str) -> String {
    if !bound.is_instance_of::<pyo3::types::PyString>() {
        if let Ok(items) = bound.try_iter() {
            for (index, item) in items.enumerate() {
                let Ok(item) = item else { break };
                if item.extract::<String>().is_err() {
                    return format!(
                        "{}: 'values' must be a list of strings, but item {} is {}",
                        context,
                        index,
                        pytype_name(&item)
                    );
                }
            }
        }
    }
    format!(
        "{}: 'values' must be a list of strings, got {}",
        context,
        pytype_name(bound)
    )
}

/// Excel's limit on one data validation formula, in characters. The literal
/// list of `values` has the same limit and its own check above.
const MAX_VALIDATION_FORMULA_CHARS: usize = 255;

/// One operand of a validation rule: a value of the type's own kind, or a
/// formula such as `=$H$1` or `=TODAY()`.
enum Operand<T> {
    Value(T),
    Formula(Formula),
}

impl<T: IntoDataValidationValue> IntoDataValidationValue for Operand<T> {
    fn to_string_value(&self) -> String {
        match self {
            Self::Value(v) => v.to_string_value(),
            Self::Formula(f) => f.to_string_value(),
        }
    }
}

/// A formula given for `key`: a string starting with `=`. `None` for anything
/// else, which the caller then reads as a plain value, so a string without the
/// `=` keeps the type error it raised before formulas were accepted.
fn formula_field(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<Formula>, String> {
    let Some(entry) = view.get(key) else {
        return Ok(None);
    };
    let bound = entry.bind(view.py());
    if !bound.is_instance_of::<PyString>() {
        return Ok(None);
    }
    let text: String = bound
        .extract()
        .map_err(|_| format!("{}: '{}' must be a string", view.context(), key))?;
    let Some(body) = text.strip_prefix('=') else {
        return Ok(None);
    };
    check_formula_body(view, key, body)?;
    Ok(Some(Formula::new(text)))
}

/// Refuse an empty formula, one longer than Excel takes in a validation, and
/// one holding an array constant, which Excel refuses in a validation.
fn check_formula_body(view: &OptionMap<'_, '_>, key: &str, body: &str) -> Result<(), String> {
    if body.trim().is_empty() {
        return Err(format!(
            "{}: '{}' is an empty formula; give the expression after '='",
            view.context(),
            key
        ));
    }
    reject_array_constant(
        view.context(),
        key,
        &format!("={body}"),
        "a data validation",
    )?;
    let length = body.encode_utf16().count();
    if length > MAX_VALIDATION_FORMULA_CHARS {
        return Err(format!(
            "{}: '{}' formula is {} characters long; Excel allows at most {} in a data validation",
            view.context(),
            key,
            length,
            MAX_VALIDATION_FORMULA_CHARS
        ));
    }
    Ok(())
}

/// A required formula field (`source`, and `formula` of a `custom` rule): a
/// string that starts with `=`.
fn required_formula(view: &OptionMap<'_, '_>, key: &str, what: &str) -> Result<Formula, String> {
    let text = view
        .string(key)?
        .ok_or_else(|| format!("{}: {} validation requires '{}'", view.context(), what, key))?;
    let Some(body) = text.strip_prefix('=') else {
        return Err(format!(
            "{}: '{}' must be a formula starting with '=', got {:?}",
            view.context(),
            key,
            text
        ));
    };
    check_formula_body(view, key, body)?;
    Ok(Formula::new(text))
}

/// Read `key` as a formula or, failing that, through `value_of`.
fn operand<T>(
    view: &OptionMap<'_, '_>,
    key: &str,
    value_of: impl Fn(&OptionMap<'_, '_>, &str) -> Result<Option<T>, String>,
) -> Result<Option<Operand<T>>, String> {
    if let Some(formula) = formula_field(view, key)? {
        return Ok(Some(Operand::Formula(formula)));
    }
    Ok(value_of(view, key)?.map(Operand::Value))
}

/// The comparison of a rule given with `criteria`.
#[derive(Clone, Copy)]
enum Criteria {
    Between,
    NotBetween,
    EqualTo,
    NotEqualTo,
    GreaterThan,
    LessThan,
    GreaterThanOrEqualTo,
    LessThanOrEqualTo,
}

impl Criteria {
    /// The same names and aliases as the `cell` conditional format's criteria.
    fn parse(view: &OptionMap<'_, '_>) -> Result<Option<Self>, String> {
        let Some(text) = view.string("criteria")? else {
            return Ok(None);
        };
        let criteria = match text.to_lowercase().as_str() {
            "between" => Self::Between,
            "not_between" | "not between" => Self::NotBetween,
            "equal_to" | "equal to" | "==" | "eq" => Self::EqualTo,
            "not_equal_to" | "not equal to" | "!=" | "ne" => Self::NotEqualTo,
            "greater_than" | "greater than" | ">" | "gt" => Self::GreaterThan,
            "less_than" | "less than" | "<" | "lt" => Self::LessThan,
            "greater_than_or_equal_to" | "greater than or equal to" | ">=" | "gte" => {
                Self::GreaterThanOrEqualTo
            }
            "less_than_or_equal_to" | "less than or equal to" | "<=" | "lte" => {
                Self::LessThanOrEqualTo
            }
            _ => {
                return Err(format!(
                    "{}: 'criteria': Unknown criteria '{}'. Valid: between, not_between, \
                     equal_to, not_equal_to, greater_than, less_than, \
                     greater_than_or_equal_to, less_than_or_equal_to",
                    view.context(),
                    text
                ))
            }
        };
        Ok(Some(criteria))
    }

    fn name(self) -> &'static str {
        match self {
            Self::Between => "between",
            Self::NotBetween => "not_between",
            Self::EqualTo => "equal_to",
            Self::NotEqualTo => "not_equal_to",
            Self::GreaterThan => "greater_than",
            Self::LessThan => "less_than",
            Self::GreaterThanOrEqualTo => "greater_than_or_equal_to",
            Self::LessThanOrEqualTo => "less_than_or_equal_to",
        }
    }
}

/// The rule of a type that takes one: from `criteria` and its operands when
/// `criteria` is given, else from the `min`/`max` pair as before. `None` when
/// neither is given, for the caller's own default or error.
fn rule_from<T: IntoDataValidationValue>(
    view: &OptionMap<'_, '_>,
    min: Option<Operand<T>>,
    max: Option<Operand<T>>,
    value: Option<Operand<T>>,
) -> Result<Option<DataValidationRule<Operand<T>>>, String> {
    let Some(criteria) = Criteria::parse(view)? else {
        if value.is_some() {
            return Err(format!(
                "{}: 'value' needs 'criteria', such as 'equal_to' or 'greater_than'",
                view.context()
            ));
        }
        return Ok(bounds_rule(min, max));
    };
    let ctx = view.context();
    let name = criteria.name();
    match criteria {
        Criteria::Between | Criteria::NotBetween => {
            if value.is_some() {
                return Err(format!(
                    "{}: criteria '{}' takes 'min' and 'max', not 'value'",
                    ctx, name
                ));
            }
            let (Some(min), Some(max)) = (min, max) else {
                return Err(format!(
                    "{}: criteria '{}' requires both 'min' and 'max'",
                    ctx, name
                ));
            };
            Ok(Some(match criteria {
                Criteria::Between => DataValidationRule::Between(min, max),
                _ => DataValidationRule::NotBetween(min, max),
            }))
        }
        _ => {
            if min.is_some() || max.is_some() {
                return Err(format!(
                    "{}: criteria '{}' takes 'value', not 'min' or 'max'",
                    ctx, name
                ));
            }
            let value =
                value.ok_or_else(|| format!("{}: criteria '{}' requires 'value'", ctx, name))?;
            Ok(Some(match criteria {
                Criteria::EqualTo => DataValidationRule::EqualTo(value),
                Criteria::NotEqualTo => DataValidationRule::NotEqualTo(value),
                Criteria::GreaterThan => DataValidationRule::GreaterThan(value),
                Criteria::LessThan => DataValidationRule::LessThan(value),
                Criteria::GreaterThanOrEqualTo => DataValidationRule::GreaterThanOrEqualTo(value),
                _ => DataValidationRule::LessThanOrEqualTo(value),
            }))
        }
    }
}

/// Apply `f` to every operand of `rule`.
fn map_rule<A, B>(rule: DataValidationRule<A>, f: impl Fn(A) -> B) -> DataValidationRule<B>
where
    A: IntoDataValidationValue,
    B: IntoDataValidationValue,
{
    match rule {
        DataValidationRule::EqualTo(v) => DataValidationRule::EqualTo(f(v)),
        DataValidationRule::NotEqualTo(v) => DataValidationRule::NotEqualTo(f(v)),
        DataValidationRule::GreaterThan(v) => DataValidationRule::GreaterThan(f(v)),
        DataValidationRule::GreaterThanOrEqualTo(v) => {
            DataValidationRule::GreaterThanOrEqualTo(f(v))
        }
        DataValidationRule::LessThan(v) => DataValidationRule::LessThan(f(v)),
        DataValidationRule::LessThanOrEqualTo(v) => DataValidationRule::LessThanOrEqualTo(f(v)),
        DataValidationRule::Between(a, b) => DataValidationRule::Between(f(a), f(b)),
        DataValidationRule::NotBetween(a, b) => DataValidationRule::NotBetween(f(a), f(b)),
    }
}

/// Whether any operand of `rule` is a formula.
fn has_formula<T: IntoDataValidationValue>(rule: &DataValidationRule<Operand<T>>) -> bool {
    let is_formula = |o: &Operand<T>| matches!(o, Operand::Formula(_));
    match rule {
        DataValidationRule::EqualTo(v)
        | DataValidationRule::NotEqualTo(v)
        | DataValidationRule::GreaterThan(v)
        | DataValidationRule::GreaterThanOrEqualTo(v)
        | DataValidationRule::LessThan(v)
        | DataValidationRule::LessThanOrEqualTo(v) => is_formula(v),
        DataValidationRule::Between(a, b) | DataValidationRule::NotBetween(a, b) => {
            is_formula(a) || is_formula(b)
        }
    }
}

/// Split a rule into its plain form, written exactly as before formulas were
/// accepted, or a formula form in which every plain value is written as the
/// same text the crate writes for it.
enum SplitRule<T: IntoDataValidationValue> {
    Plain(DataValidationRule<T>),
    Formula(DataValidationRule<Formula>),
}

fn split_rule<T: IntoDataValidationValue>(rule: DataValidationRule<Operand<T>>) -> SplitRule<T> {
    if has_formula(&rule) {
        SplitRule::Formula(map_rule(rule, |o| match o {
            Operand::Value(v) => Formula::new(v.to_string_value()),
            Operand::Formula(f) => f,
        }))
    } else {
        SplitRule::Plain(map_rule(rule, |o| match o {
            Operand::Value(v) => v,
            // Unreachable: `has_formula` was false.
            Operand::Formula(_) => unreachable!("rule without formulas holds a formula"),
        }))
    }
}

/// Read a `date` validation operand as an Excel serial: a `date` or a
/// `datetime` (a `datetime` keeps its time of day).
fn date_serial_field(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<f64>, String> {
    let Some(entry) = view.get(key) else {
        return Ok(None);
    };
    let bound = entry.bind(view.py());
    if bound.is_none() {
        return Ok(None);
    }
    if !bound.is_instance_of::<PyDate>() {
        return Err(format!(
            "{}: '{}' must be a date, a datetime or a formula starting with '=', got {}",
            view.context(),
            key,
            pytype_name(bound)
        ));
    }
    let part = |name: &str| -> Result<i64, String> {
        bound
            .getattr(name)
            .and_then(|v| v.extract::<i64>())
            .map_err(|_| format!("{}: '{}' has no usable {}", view.context(), key, name))
    };
    let (year, month, day) = (part("year")?, part("month")?, part("day")?);
    let invalid = || format!("{}: '{}' is not a valid date", view.context(), key);
    let date =
        NaiveDate::from_ymd_opt(year as i32, month as u32, day as u32).ok_or_else(invalid)?;
    let (h, m, s, us) = if bound.is_instance_of::<PyDateTime>() {
        (
            part("hour")?,
            part("minute")?,
            part("second")?,
            part("microsecond")?,
        )
    } else {
        (0, 0, 0, 0)
    };
    let time = NaiveTime::from_hms_nano_opt(h as u32, m as u32, s as u32, (us as u32) * 1_000)
        .ok_or_else(invalid)?;
    let serial = naive_datetime_to_excel(NaiveDateTime::new(date, time));
    if !is_excel_date_serial(serial) {
        return Err(format!(
            "{}: '{}' is outside Excel's date range (1900-03-01 to 9999-12-31)",
            view.context(),
            key
        ));
    }
    Ok(Some(serial))
}

/// Read a `time` validation operand as a fraction of a day: a `datetime.time`.
fn time_serial_field(view: &OptionMap<'_, '_>, key: &str) -> Result<Option<f64>, String> {
    let Some(entry) = view.get(key) else {
        return Ok(None);
    };
    let bound = entry.bind(view.py());
    if bound.is_none() {
        return Ok(None);
    }
    if !bound.is_instance_of::<PyTime>() {
        return Err(format!(
            "{}: '{}' must be a time or a formula starting with '=', got {}",
            view.context(),
            key,
            pytype_name(bound)
        ));
    }
    let part = |name: &str| -> Result<u64, String> {
        bound
            .getattr(name)
            .and_then(|v| v.extract::<u64>())
            .map_err(|_| format!("{}: '{}' has no usable {}", view.context(), key, name))
    };
    let micros = ((part("hour")? * 60 + part("minute")?) * 60 + part("second")?) * 1_000_000
        + part("microsecond")?;
    Ok(Some(micros as f64 / 86_400_000_000.0))
}

/// Parse `error_style`.
fn error_style(view: &OptionMap<'_, '_>) -> Result<Option<DataValidationErrorStyle>, String> {
    let Some(text) = view.string("error_style")? else {
        return Ok(None);
    };
    match text.to_lowercase().as_str() {
        "stop" => Ok(Some(DataValidationErrorStyle::Stop)),
        "warning" => Ok(Some(DataValidationErrorStyle::Warning)),
        "information" => Ok(Some(DataValidationErrorStyle::Information)),
        _ => Err(format!(
            "{}: 'error_style': Unknown error style '{}'. Valid: stop, warning, information",
            view.context(),
            text
        )),
    }
}

/// Build the `DataValidation` for a single validation config: rejects unknown
/// keys, dispatches by `type` to the type-specific rule, and layers on the
/// optional input/error message. Called once per `(col_pattern, config)`
/// pair — not once per matched column — since the built value is identical
/// for every column the pattern matches.
fn build_validation(view: &OptionMap<'_, '_>, col_pattern: &str) -> Result<DataValidation, String> {
    // Through the `OptionMap` accessor, not a hand-rolled `extract()`: a raw
    // `PyErr` flattened into this layer's `String` channel carries its own class
    // name into the message of whatever the boundary raises.
    let val_type: String = view.required_string("type")?;

    let validation = match val_type.to_lowercase().as_str() {
        "list" => {
            view.reject_unknown(&keys_with(&["values", "source", "show_dropdown"]))?;
            // An explicit None means "absent", as for every other key.
            if view
                .get("source")
                .is_some_and(|v| !v.bind(view.py()).is_none())
            {
                // A list read from cells or a defined name instead of literal
                // values. The two are one rule, so both together are refused.
                if view
                    .get("values")
                    .is_some_and(|v| !v.bind(view.py()).is_none())
                {
                    return Err(format!(
                        "{}: give either 'values' or 'source', not both",
                        view.context()
                    ));
                }
                let source = required_formula(view, "source", "list")?;
                DataValidation::new().allow_list_formula(source)
            } else {
                // List validation: dropdown with values
                let values_entry = view
                    .get("values")
                    .ok_or_else(|| {
                        format!(
                            "validations['{}']: list type requires 'values'",
                            col_pattern
                        )
                    })?
                    .bind(view.py());
                let values: Vec<String> = values_entry
                    .extract()
                    .map_err(|_| values_type_error(values_entry, view.context()))?;

                // An empty list writes `<formula1>""</formula1>`, which Excel opens
                // as a dropdown with no entries: a rule nothing can satisfy.
                if values.is_empty() {
                    return Err(format!("{}: 'values' must not be empty", view.context()));
                }
                // The values are written as one inline list, and Excel splits an
                // inline list at every comma: `["Smith, John", "c"]` would offer the
                // three entries `Smith`, ` John` and `c`. There is no escape for a
                // comma in that form, so refuse it rather than write other entries.
                if let Some(index) = values.iter().position(|v| v.contains(',')) {
                    return Err(format!(
                        "{}: 'values' item {} ({:?}) contains a comma, which Excel reads as \
                     a separator between dropdown entries",
                        view.context(),
                        index,
                        values[index]
                    ));
                }

                // Check Excel's 255 character limit for list validation.
                // Count characters, not bytes: Excel's limit is on characters.
                let total_chars: usize = values.iter().map(|s| s.chars().count()).sum::<usize>()
                    + values.len().saturating_sub(1); // commas between items
                if total_chars > 255 {
                    return Err(format!(
                    "validations['{}']: list values exceed Excel's 255 character limit ({} chars). \
                     Use fewer or shorter values.",
                    col_pattern, total_chars
                ));
                }

                let values_refs: Vec<&str> = values.iter().map(|s| s.as_str()).collect();
                DataValidation::new()
                    .allow_list_strings(&values_refs)
                    .map_err(|e| format!("Failed to create list validation: {}", e))?
            }
        }
        "whole_number" | "whole" | "integer" => {
            view.reject_unknown(&keys_with(&RULE_KEYS))?;
            let min = operand(view, "min", validation_i32_field)?;
            let max = operand(view, "max", validation_i32_field)?;
            let value = operand(view, "value", validation_i32_field)?;
            // With neither bound the rule spans the whole i32 range, which is
            // "any whole number": Excel opens it, and callers rely on it.
            match rule_from(view, min, max, value)?.map(split_rule) {
                None => DataValidation::new()
                    .allow_whole_number(DataValidationRule::Between(i32::MIN, i32::MAX)),
                Some(SplitRule::Plain(rule)) => DataValidation::new().allow_whole_number(rule),
                Some(SplitRule::Formula(rule)) => {
                    DataValidation::new().allow_whole_number_formula(rule)
                }
            }
        }
        "decimal" | "number" => {
            view.reject_unknown(&keys_with(&RULE_KEYS))?;
            let min = operand(view, "min", validation_decimal_field)?;
            let max = operand(view, "max", validation_decimal_field)?;
            let value = operand(view, "value", validation_decimal_field)?;
            // No full-range fallback here: `f64::MAX` is above Excel's largest
            // number (9.99999999999999E+307), and a workbook carrying it in a
            // validation formula is refused by Excel on open (measured for
            // min-only, max-only and no bounds alike).
            let rule = rule_from(view, min, max, value)?.ok_or_else(|| {
                format!(
                    "{}: decimal validation requires 'min', 'max' or both",
                    view.context()
                )
            })?;
            match split_rule(rule) {
                SplitRule::Plain(rule) => DataValidation::new().allow_decimal_number(rule),
                SplitRule::Formula(rule) => {
                    DataValidation::new().allow_decimal_number_formula(rule)
                }
            }
        }
        "text_length" | "textlength" | "length" => {
            view.reject_unknown(&keys_with(&RULE_KEYS))?;
            let u32_field = |v: &OptionMap<'_, '_>, k: &str| v.u32(k);
            let min = operand(view, "min", u32_field)?;
            let max = operand(view, "max", u32_field)?;
            let value = operand(view, "value", u32_field)?;
            // With neither bound, any length: kept as the rule written before,
            // which Excel opens.
            match rule_from(view, min, max, value)?.map(split_rule) {
                None => DataValidation::new()
                    .allow_text_length(DataValidationRule::Between(0, u32::MAX)),
                Some(SplitRule::Plain(rule)) => DataValidation::new().allow_text_length(rule),
                Some(SplitRule::Formula(rule)) => {
                    DataValidation::new().allow_text_length_formula(rule)
                }
            }
        }
        "date" | "time" => {
            view.reject_unknown(&keys_with(&RULE_KEYS))?;
            let is_date = val_type.eq_ignore_ascii_case("date");
            let serial_of = |v: &OptionMap<'_, '_>, k: &str| {
                if is_date {
                    date_serial_field(v, k)
                } else {
                    time_serial_field(v, k)
                }
            };
            let min = operand(view, "min", serial_of)?;
            let max = operand(view, "max", serial_of)?;
            let value = operand(view, "value", serial_of)?;
            // As for `decimal`, there is no whole-range rule to fall back to.
            let rule = rule_from(view, min, max, value)?.ok_or_else(|| {
                format!(
                    "{}: {} validation requires 'min', 'max' or both, or 'criteria' and 'value'",
                    view.context(),
                    if is_date { "date" } else { "time" }
                )
            })?;
            // Always the formula form: the serial number is the operand, and
            // the crate's own date form only takes its own date types.
            let rule = map_rule(rule, |o| match o {
                Operand::Value(serial) => Formula::new(serial.to_string()),
                Operand::Formula(f) => f,
            });
            if is_date {
                DataValidation::new().allow_date_formula(rule)
            } else {
                DataValidation::new().allow_time_formula(rule)
            }
        }
        "custom" => {
            view.reject_unknown(&keys_with(&["formula"]))?;
            DataValidation::new().allow_custom(required_formula(view, "formula", "custom")?)
        }
        "any" => {
            view.reject_unknown(&keys_with(&[]))?;
            // Excel, and the crate with it, drops an "any value" rule that
            // carries no title or message, so such a config would write nothing.
            // An empty string counts as none: the crate drops the rule for it too.
            let mut has_text = false;
            for key in [
                "input_title",
                "input_message",
                "error_title",
                "error_message",
            ] {
                if view.string(key)?.is_some_and(|text| !text.is_empty()) {
                    has_text = true;
                }
            }
            if !has_text {
                return Err(format!(
                    "{}: 'any' validation needs an input or error title or message; \
                     without one Excel ignores it",
                    view.context()
                ));
            }
            DataValidation::new().allow_any_value()
        }
        _ => {
            return Err(format!(
                "{}: 'type': Unknown validation type '{}'. \
                 Valid types: list, whole_number, decimal, text_length, date, time, custom, any",
                view.context(),
                val_type
            ));
        }
    };

    // Titles and messages are independently optional, and each supplied field
    // must be validated even when its companion is absent.
    let validation = if let Some(title) = view.string("input_title")? {
        validation
            .set_input_title(&title)
            .map_err(|e| format!("Failed to set input title: {}", e))?
    } else {
        validation
    };
    let validation = if let Some(msg) = view.string("input_message")? {
        validation
            .set_input_message(&msg)
            .map_err(|e| format!("Failed to set input message: {}", e))?
    } else {
        validation
    };

    let validation = if let Some(title) = view.string("error_title")? {
        validation
            .set_error_title(&title)
            .map_err(|e| format!("Failed to set error title: {}", e))?
    } else {
        validation
    };
    let validation = if let Some(msg) = view.string("error_message")? {
        validation
            .set_error_message(&msg)
            .map_err(|e| format!("Failed to set error message: {}", e))?
            .set_error_style(DataValidationErrorStyle::Stop)
    } else {
        validation
    };

    // The switches default to what the crate writes, so a config without them
    // produces the same XML as before they existed.
    let mut validation = validation;
    if let Some(style) = error_style(view)? {
        validation = validation.set_error_style(style);
    }
    if let Some(enable) = view.bool("ignore_blank")? {
        validation = validation.ignore_blank(enable);
    }
    if let Some(enable) = view.bool("show_input_message")? {
        validation = validation.show_input_message(enable);
    }
    if let Some(enable) = view.bool("show_error_message")? {
        validation = validation.show_error_message(enable);
    }
    if let Some(enable) = view.bool("show_dropdown")? {
        validation = validation.show_dropdown(enable);
    }

    Ok(validation)
}

/// Apply data validations to worksheet
///
/// `data_rows` is the inclusive `(first, last)` range of data rows, or `None`
/// for a frame without any: every config is then still matched against the
/// columns and checked, and only the write is skipped, so a typo does not pass
/// silently on an empty frame and fail on the first one with data.
pub(crate) fn apply_validations(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    columns: &[String],
    data_rows: Option<(u32, u32)>,
    validations: &IndexMap<String, ValidationConfig>,
) -> Result<(), String> {
    for (col_pattern, config) in validations {
        // Find matching columns
        let col_indices: Vec<u16> = columns
            .iter()
            .enumerate()
            .filter(|(_, name)| matches_pattern(name, col_pattern))
            .map(|(idx, _)| idx as u16) // safe: col_count already validated via u16::try_from
            .collect();

        if col_indices.is_empty() {
            return Err(format!(
                "validations['{}']: pattern matched no columns",
                col_pattern
            ));
        }

        // Unknown-key rejection, type dispatch, and message construction all
        // run exactly once per (col_pattern, config) pair here — not once per
        // matched column — since the resulting DataValidation is identical
        // for every column the pattern matches; only the worksheet write
        // below repeats per column.
        let view = OptionMap::new(py, config, format!("validations['{}']", col_pattern));
        let validation = build_validation(&view, col_pattern)?;

        let Some((data_start_row, data_end_row)) = data_rows else {
            continue;
        };
        for col_idx in col_indices {
            worksheet
                .add_data_validation(data_start_row, col_idx, data_end_row, col_idx, &validation)
                .map_err(|e| format!("Failed to add validation: {}", e))?;
        }
    }

    Ok(())
}
