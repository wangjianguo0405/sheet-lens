use super::*;
use calamine::ExcelDateTimeType;
use chrono::NaiveDate;

fn serial(year: i32, month: u32, day: u32) -> f64 {
    let epoch = NaiveDate::from_ymd_opt(1899, 12, 30).unwrap();
    NaiveDate::from_ymd_opt(year, month, day)
        .unwrap()
        .signed_duration_since(epoch)
        .num_days() as f64
}

fn at(value: f64) -> Data {
    Data::DateTime(ExcelDateTime::new(value, ExcelDateTimeType::DateTime, false))
}

#[test]
fn renders_the_format_this_workbook_actually_uses() {
    // `<numFmt numFmtId="177" formatCode="yyyy&quot;年&quot;mm&quot;月&quot;dd&quot;日&quot;;@"/>`
    assert_eq!(
        apply(&at(serial(2025, 5, 30)), r#"yyyy"年"mm"月"dd"日";@"#).as_deref(),
        Some("2025年05月30日")
    );
}

#[test]
fn splits_month_from_minute_by_position() {
    // Half a day past midnight is noon.
    let value = at(serial(2025, 5, 30) + 0.5);
    assert_eq!(apply(&value, "mm").as_deref(), Some("05"));
    assert_eq!(apply(&value, "hh:mm").as_deref(), Some("12:00"));
    assert_eq!(apply(&value, "h:mm:ss").as_deref(), Some("12:00:00"));
}

/// Measured from Excel (`probe-numfmt.ps1`); the `*` fill it pads with is
/// not part of the text this renders.
#[test]
fn renders_numbers_the_way_excel_does() {
    let render = |value: f64, code: &str| number(value, code);
    assert_eq!(render(1234.5, "#,##0;-#,##0;\"-\"").as_deref(), Some("1,235"));
    assert_eq!(render(-1234.5, "#,##0;-#,##0;\"-\"").as_deref(), Some("-1,235"));
    assert_eq!(render(0.0, "#,##0;-#,##0;\"-\"").as_deref(), Some("-"));
    assert_eq!(render(1234.5, "0.000000000").as_deref(), Some("1234.500000000"));
    assert_eq!(render(1234.5, "0_ ").as_deref(), Some("1235 "));
    assert_eq!(render(-1234.5, "0_);(0)").as_deref(), Some("(1235)"));
    assert_eq!(render(1234.5, "0\" 件\"").as_deref(), Some("1235 件"));
    assert_eq!(
        render(1234.5, "\"￡\"#,##0.00;-\"￡\"#,##0.00").as_deref(),
        Some("￡1,234.50")
    );
    assert_eq!(
        render(-1234.5, "\"￡\"#,##0.00;-\"￡\"#,##0.00").as_deref(),
        Some("-￡1,234.50")
    );
    assert_eq!(render(1234.5, "0.00_)").as_deref(), Some("1234.50 "));
    assert_eq!(render(1234.5, "\"$\"#,##0_);(\"$\"#,##0)").as_deref(), Some("$1,235 "));
    assert_eq!(
        render(-1234.5, "\"$\"#,##0_);(\"$\"#,##0)").as_deref(),
        Some("($1,235)")
    );
    assert_eq!(render(1234.5, "#,##0.0\"人月\"").as_deref(), Some("1,234.5人月"));
    assert_eq!(render(0.0, "####").as_deref(), Some(""));
    assert_eq!(render(12.0, "####").as_deref(), Some("12"));
    assert_eq!(render(-0.5, "####").as_deref(), Some("-1"));
    assert_eq!(render(1234.5, "\"c× \"0%").as_deref(), Some("c× 123450%"));
    assert_eq!(render(-1234.5, "\"c× \"0%").as_deref(), Some("-c× 123450%"));
    assert_eq!(render(1234.5, "0.0\" 件\"").as_deref(), Some("1234.5 件"));
    assert_eq!(render(1234.5, "\"¥\"#,##0;-\"¥\"#,##0").as_deref(), Some("¥1,235"));
    assert_eq!(render(-1234.5, "#,##0;(#,##0)").as_deref(), Some("(1,235)"));
    assert_eq!(render(-1234.5, "0_ ;-0 ").as_deref(), Some("-1235 "));
    assert_eq!(render(1.005, "0.00").as_deref(), Some("1.01"));
    assert_eq!(render(0.4567, "0.00").as_deref(), Some("0.46"));
    assert_eq!(render(1234.5, "0").as_deref(), Some("1235"));
    assert_eq!(render(-0.5, "0").as_deref(), Some("-1"));
    assert_eq!(render(1234.5, "\"(\"General\")\"").as_deref(), Some("(1234.5)"));
    assert_eq!(render(0.0, "[=0]\"\";General").as_deref(), Some(""));
    assert_eq!(render(5.0, "[=0]\"\";General").as_deref(), Some("5"));
    assert_eq!(render(0.0, "[=0]\"\";0").as_deref(), Some(""));
    assert_eq!(render(5.0, "[Red]0").as_deref(), Some("5"));
    // Serial zero is Excel's day zero, 1900-01-00, not the epoch.
    assert_eq!(apply(&at(0.0), "mm/dd").as_deref(), Some("01/00"));
}

/// Measured from Excel (`probe-numfmt.ps1`).
#[test]
fn renders_scientific_fractions_and_elapsed_time() {
    let render = |value: f64, code: &str| number(value, code);
    assert_eq!(render(12345.0, "0.00E+00").as_deref(), Some("1.23E+04"));
    assert_eq!(render(0.000123, "0.00E+00").as_deref(), Some("1.23E-04"));
    assert_eq!(render(-12345.0, "0.00E+00").as_deref(), Some("-1.23E+04"));
    assert_eq!(render(0.0, "0.00E+00").as_deref(), Some("0.00E+00"));
    assert_eq!(render(1.5, "0.00E+00").as_deref(), Some("1.50E+00"));
    assert_eq!(render(12345.0, "##0.0E+0").as_deref(), Some("12.3E+3"));
    assert_eq!(render(0.000123, "##0.0E+0").as_deref(), Some("123.0E-6"));
    assert_eq!(render(0.0, "##0.0E+0").as_deref(), Some("000.0E+0"));
    assert_eq!(render(12345.0, "0.0E-00").as_deref(), Some("1.2E04"));

    assert_eq!(render(1.5, "# ?/?").as_deref(), Some("1 1/2"));
    assert_eq!(render(0.25, "# ?/?").as_deref(), Some(" 1/4"));
    assert_eq!(render(0.333, "# ?/?").as_deref(), Some(" 1/3"));
    assert_eq!(render(0.0, "# ?/?").as_deref(), Some("0    "));
    assert_eq!(render(0.95, "# ?/?").as_deref(), Some("1    "));
    assert_eq!(render(0.333, "# ??/??").as_deref(), Some("  1/3 "));
    assert_eq!(render(0.123, "# ??/??").as_deref(), Some("  8/65"));
    assert_eq!(render(0.0123, "# ??/??").as_deref(), Some("  1/81"));
    assert_eq!(render(1.5, "?/??").as_deref(), Some("3/2 "));
    assert_eq!(render(0.0, "?/??").as_deref(), Some("0/1 "));
    assert_eq!(render(1.5, "# ?/8").as_deref(), Some("1 4/8"));
    assert_eq!(render(0.333, "# ?/8").as_deref(), Some(" 3/8"));
    assert_eq!(render(0.1, "# ?/8").as_deref(), Some(" 1/8"));

    let elapsed = |value: f64, code: &str| apply(&at(value), code);
    assert_eq!(elapsed(1.5, "[h]:mm:ss").as_deref(), Some("36:00:00"));
    assert_eq!(elapsed(0.25, "[h]:mm:ss").as_deref(), Some("6:00:00"));
    assert_eq!(elapsed(2.75, "[h]:mm:ss").as_deref(), Some("66:00:00"));
    assert_eq!(elapsed(1.5, "[m]:ss").as_deref(), Some("2160:00"));
    assert_eq!(elapsed(0.5, "[s]").as_deref(), Some("43200"));
    assert_eq!(elapsed(1.5, "[hh]:mm").as_deref(), Some("36:00"));
    assert_eq!(elapsed(0.25, "[hh]:mm").as_deref(), Some("06:00"));
    assert_eq!(elapsed(0.0001, "[h]:mm:ss").as_deref(), Some("0:00:09"));
    assert_eq!(elapsed(0.99999, "[h]:mm:ss").as_deref(), Some("23:59:59"));
}

/// Measured from Excel (`probe-numfmt.ps1`).
#[test]
fn keeps_where_a_fill_belongs() {
    let first = rendered(&Data::Float(1234.5), "_(\"$\"* #,##0.00_)").expect("render");
    assert_eq!(first.text, " $1,234.50 ");
    assert_eq!(first.fills, vec![(2, ' ')]);
    // A format without `*` has nowhere to fill.
    assert!(rendered(&Data::Float(1.0), "0.00").expect("render").fills.is_empty());
}

/// A date-typed cell carrying a number format shows the serial.
#[test]
fn reads_a_number_format_on_a_date_cell() {
    assert_eq!(
        apply(&at(serial(2025, 5, 30)), "#,##0.00").as_deref(),
        Some("45,807.00")
    );
}

/// A plain number under a date code is a serial: the locale-dependent
/// built-in date ids arrive as numbers, and Excel still shows a date.
#[test]
fn reads_a_date_format_on_a_number_cell() {
    let serial = serial(2026, 11, 20);
    assert_eq!(
        apply(&Data::Float(serial), r#"m"月"d"日""#).as_deref(),
        Some("11月20日")
    );
    assert_eq!(
        apply(&Data::Int(serial as i64), r#"yyyy"年"m"月"d"日""#).as_deref(),
        Some("2026年11月20日")
    );
    assert_eq!(apply(&Data::Float(serial), "#,##0.00").as_deref(), Some("46,346.00"));
}

/// Measured from Excel: the Japanese era fields, including both sides of
/// the 2019-05-01 boundary.
#[test]
fn renders_the_japanese_era() {
    let format = r#"[$-411]ggge"年"m"月"d"日""#;
    assert_eq!(
        apply(&at(serial(2026, 11, 20)), format).as_deref(),
        Some("令和8年11月20日")
    );
    assert_eq!(apply(&at(serial(2019, 5, 1)), format).as_deref(), Some("令和1年5月1日"));
    assert_eq!(
        apply(&at(serial(2019, 4, 30)), format).as_deref(),
        Some("平成31年4月30日")
    );
    assert_eq!(apply(&at(serial(1989, 1, 8)), format).as_deref(), Some("平成1年1月8日"));
    assert_eq!(
        apply(&at(serial(1989, 1, 7)), format).as_deref(),
        Some("昭和64年1月7日")
    );
    assert_eq!(apply(&at(serial(2026, 11, 20)), r#"[$-411]g"#).as_deref(), Some("R"));
    assert_eq!(apply(&at(serial(2026, 11, 20)), r#"[$-411]gg"#).as_deref(), Some("令"));
    assert_eq!(apply(&at(serial(2026, 11, 20)), r#"[$-411]ge"#).as_deref(), Some("R8"));
    assert_eq!(apply(&at(serial(2026, 11, 20)), r#"[$-411]e"#).as_deref(), Some("8"));
    assert_eq!(apply(&at(serial(2026, 11, 20)), r#"[$-411]ee"#).as_deref(), Some("08"));
}

/// A code naming another language keeps that language's reading: under the
/// Taiwan tag `e` is the Gregorian year, and `g` prints nothing (measured).
#[test]
fn a_foreign_locale_tag_drops_the_era() {
    assert_eq!(
        apply(&at(serial(2026, 11, 20)), r#"[$-404]e/m/d"#).as_deref(),
        Some("2026/11/20")
    );
    assert_eq!(
        apply(&at(serial(2026, 11, 20)), r#"[$-404]ge.m.d"#).as_deref(),
        Some("2026.11.20")
    );
}

/// Measured from Excel: `上午/下午` is one token, and it puts the hour on a
/// 12-hour clock the way `AM/PM` does.
#[test]
fn renders_the_chinese_am_pm_pair() {
    let format = r#"上午/下午h"时"mm"分""#;
    let day = serial(2026, 11, 20);
    assert_eq!(apply(&at(day), format).as_deref(), Some("上午12时00分"));
    assert_eq!(apply(&at(day + 0.5), format).as_deref(), Some("下午12时00分"));
    assert_eq!(apply(&at(day + 0.875), format).as_deref(), Some("下午9时00分"));
}

/// Measured from Excel: `aaa`/`aaaa` are the weekday in the field's
/// language, and `ddd`/`dddd` stay English in every language.
#[test]
fn renders_weekday_names_in_the_fields_language() {
    let day = at(serial(2026, 11, 20));
    assert_eq!(apply(&day, r#"[$-411]aaa"#).as_deref(), Some("金"));
    assert_eq!(apply(&day, r#"[$-411]aaaa"#).as_deref(), Some("金曜日"));
    assert_eq!(apply(&day, r#"[$-804]aaa"#).as_deref(), Some("周五"));
    assert_eq!(apply(&day, r#"[$-804]aaaa"#).as_deref(), Some("星期五"));
    assert_eq!(apply(&day, r#"[$-404]aaa"#).as_deref(), Some("週五"));
    assert_eq!(apply(&day, r#"[$-404]aaaa"#).as_deref(), Some("星期五"));
    assert_eq!(apply(&day, r#"[$-412]aaa"#).as_deref(), Some("금"));
    assert_eq!(apply(&day, r#"[$-412]aaaa"#).as_deref(), Some("금요일"));
    assert_eq!(apply(&day, r#"[$-409]aaa"#).as_deref(), Some("Fri"));
    assert_eq!(apply(&day, r#"[$-409]aaaa"#).as_deref(), Some("Friday"));
    // No tag: the reader's language (Japanese here).
    assert_eq!(apply(&day, "aaa").as_deref(), Some("金"));
    // `a` and `aa` are literal, and the English day names never move.
    assert_eq!(apply(&day, r#"[$-411]a"#).as_deref(), Some("a"));
    assert_eq!(apply(&day, r#"[$-411]aa"#).as_deref(), Some("aa"));
    assert_eq!(apply(&day, "dddd").as_deref(), Some("Friday"));
    // A weekday-only code is still a date format.
    assert_eq!(apply(&Data::Float(serial(2026, 11, 20)), "aaa").as_deref(), Some("金"));
}
