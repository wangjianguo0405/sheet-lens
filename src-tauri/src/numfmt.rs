//! Renders a formatted cell the way Excel would.
//!
//! Cells hold a raw value plus a format code. A date code turns a serial into
//! `2025年05月30日`; a number code turns it into `1,234.50` or `0 件`. A code
//! this cannot read returns `None`, so the caller falls back to a plain
//! rendering instead of showing something wrong.

use calamine::{Data, ExcelDateTime};
use chrono::{Datelike, NaiveDateTime, Timelike, Weekday};
use std::sync::OnceLock;

/// A rendered cell: its text, and where a `*x` fill goes. The fill is not part
/// of the text — how many times it repeats depends on the cell's width, which
/// is the caller's to know.
#[derive(Clone, Debug, PartialEq)]
pub struct Rendered {
    pub text: String,
    /// Character index in `text`, and the character to repeat there.
    pub fills: Vec<(usize, char)>,
}

/// Renders `value` with `code`, or `None` when the code is one this cannot read.
pub fn apply(value: &Data, code: &str) -> Option<String> {
    rendered(value, code).map(|rendered| rendered.text)
}

/// The text and the fills, for a caller that knows the cell's width.
pub fn rendered(value: &Data, code: &str) -> Option<Rendered> {
    match value {
        Data::DateTime(datetime) => {
            if let Some(text) = date(datetime, code) {
                return Some(Rendered {
                    text,
                    fills: Vec::new(),
                });
            }
            // A date-typed cell with a number code shows the serial number.
            render_number_value(datetime.as_f64(), code)
        }
        Data::Float(value) => render_plain_value(*value, code),
        Data::Int(value) => render_plain_value(*value as f64, code),
        _ => None,
    }
}

/// A plain number under a date code is a serial: Excel shows the date it
/// names. The workbook's locale-dependent built-in date ids reach here as
/// numbers, because calamine only recognises the portable ones.
fn render_plain_value(value: f64, code: &str) -> Option<Rendered> {
    if !is_date_code(code) {
        return render_number_value(value, code);
    }
    let datetime = ExcelDateTime::new(value, calamine::ExcelDateTimeType::DateTime, false);
    date(&datetime, code).map(|text| Rendered {
        text,
        fills: Vec::new(),
    })
}

/// Whether a code renders a date or a time, so a caller can tell the two
/// kinds of formatted cell apart.
pub fn is_date_code(code: &str) -> bool {
    has_date_field(first_section(code))
}

/// The language an untagged `e`, `g` and `aaa` are read in: a code that names
/// `[$-411]` and its like says so itself; the rest follow the reader's
/// language, recorded once at startup (`set_reader_locale` in `layout`).
static READER_LOCALE: OnceLock<crate::layout::ReaderLocale> = OnceLock::new();

pub fn set_reader_locale(locale: crate::layout::ReaderLocale) {
    let _ = READER_LOCALE.set(locale);
}

fn reader_locale() -> crate::layout::ReaderLocale {
    use crate::layout::ReaderLocale;
    READER_LOCALE.get().copied().unwrap_or(ReaderLocale::Japanese)
}

mod date;
mod number;

#[cfg(test)]
mod tests;

pub use date::*;
pub use number::*;
