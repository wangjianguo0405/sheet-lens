use super::*;

pub fn call(name: &str, args: &[Formula], context: &dyn Context) -> Option<Value> {
    let arg = |index: usize| -> Option<Value> { args.get(index)?.eval(context) };
    let count = |index: usize| -> Option<f64> { number(&arg(index)?) };
    match name {
        "AND" | "OR" => {
            let all = name == "AND";
            let mut answer = all;
            let mut any = false;
            for arg in args {
                any = true;
                let value = truth(&arg.eval(context)?)?;
                if all && !value {
                    answer = false;
                }
                if !all && value {
                    answer = true;
                }
            }
            any.then_some(Value::Bool(answer))
        }
        "NOT" => Some(Value::Bool(!truth(&arg(0)?)?)),
        // The branch not taken is never evaluated, so `IF(A1=0,0,1/A1)` is safe.
        "IF" => {
            if truth(&arg(0)?)? {
                Some(arg(1)?)
            } else if args.len() > 2 {
                Some(arg(2)?)
            } else {
                Some(Value::Bool(false))
            }
        }
        "ISBLANK" => Some(Value::Bool(arg(0)? == Value::Blank)),
        "ISNUMBER" => Some(Value::Bool(matches!(arg(0)?, Value::Number(_)))),
        "ISTEXT" => Some(Value::Bool(matches!(arg(0)?, Value::Text(_)))),
        "ISERROR" => Some(Value::Bool(matches!(arg(0)?, Value::Error(_)))),
        // `TYPE` answers what kind of value it was given. A blank cell counts
        // as a number, and a range is refused as Excel refuses one.
        "TYPE" => {
            if matches!(args.first(), Some(Formula::Area(..))) {
                return Some(Value::Number(16.0));
            }
            Some(Value::Number(match arg(0)? {
                Value::Number(_) | Value::Blank => 1.0,
                Value::Text(_) => 2.0,
                Value::Bool(_) => 4.0,
                Value::Error(_) => 16.0,
            }))
        }
        // `OFFSET` answers a reference rather than a value: the cell it names
        // is read here, so arithmetic sees what is in it and `TYPE` sees its
        // kind. A rectangle (height or width beyond one) has no value to carry
        // here and is left unanswered.
        "OFFSET" => {
            let (sheet, base) = match args.first()? {
                Formula::Cell(sheet, reference) => {
                    let Some(base) = locate(reference, context) else {
                        return Some(Value::Error("#REF!"));
                    };
                    (sheet.as_deref(), base)
                }
                Formula::Area(..) => return None,
                _ => return Some(Value::Error("#VALUE!")),
            };
            let down = count(1)?.trunc() as i64;
            let right = count(2)?.trunc() as i64;
            if args.len() > 3 {
                let height = count(3)?.trunc() as i64;
                let width = if args.len() > 4 { count(4)?.trunc() as i64 } else { 1 };
                if height < 1 || width < 1 {
                    return Some(Value::Error("#REF!"));
                }
                if height != 1 || width != 1 {
                    return None;
                }
            }
            let row = i64::from(base.0) + down;
            let col = i64::from(base.1) + right;
            if !(0..SHEET_ROWS).contains(&row) || !(0..SHEET_COLS).contains(&col) {
                return Some(Value::Error("#REF!"));
            }
            Some(context.value_in(sheet, row as u32, col as u32))
        }
        // `VLOOKUP` reads one column of a rectangle by finding the lookup
        // value in its first one. The correlation sheets ask only for exact
        // matches; approximate matching is modelled as the last row that is
        // not greater than the value, which is what Excel answers on the
        // sorted columns it is meant for.
        "VLOOKUP" => {
            let wanted = arg(0)?;
            let (sheet, from, to) = match args.get(1)? {
                Formula::Area(sheet, from, to) => {
                    let (Some(from), Some(to)) = (locate(from, context), locate(to, context)) else {
                        return Some(Value::Error("#REF!"));
                    };
                    (sheet.as_deref(), from, to)
                }
                Formula::Cell(sheet, at) => {
                    let Some(at) = locate(at, context) else {
                        return Some(Value::Error("#REF!"));
                    };
                    (sheet.as_deref(), at, at)
                }
                _ => return Some(Value::Error("#VALUE!")),
            };
            let (r0, r1) = (from.0.min(to.0), from.0.max(to.0));
            let (c0, c1) = (from.1.min(to.1), from.1.max(to.1));
            // A whole-column table reaches as far as the sheet does, not as
            // far as the reference says.
            let bounds = context.used_bounds(sheet);
            let (r1, c1) = match bounds {
                Some((rows, cols)) => (r1.min(rows.saturating_sub(1)), c1.min(cols.saturating_sub(1))),
                None => (r1, c1),
            };
            // With no sheet to measure, a whole-column table would be a walk
            // over a million empty cells; leave it unanswered instead.
            if bounds.is_none() && u64::from(r1 - r0 + 1) > 200_000 {
                return None;
            }
            if r0 > r1 || c0 > c1 {
                return Some(Value::Error("#N/A"));
            }
            let index = count(2)?.trunc();
            let columns = f64::from(c1 - c0 + 1);
            if index < 1.0 {
                return Some(Value::Error("#VALUE!"));
            }
            if index > columns {
                return Some(Value::Error("#REF!"));
            }
            let exact = if args.len() > 3 { !truth(&arg(3)?)? } else { false };
            let target = c0 + index as u32 - 1;
            let mut best: Option<u32> = None;
            for row in r0..=r1 {
                let key = context.value_in(sheet, row, c0);
                if exact {
                    if lookup_matches(&key, &wanted) {
                        return Some(context.value_in(sheet, row, target));
                    }
                } else if compare(&key, &wanted).is_some_and(|order| !order.is_gt()) {
                    best = Some(row);
                }
            }
            Some(match best {
                Some(row) => context.value_in(sheet, row, target),
                None => Value::Error("#N/A"),
            })
        }
        // `IFERROR` answers its value, or the second argument when that value
        // is an error. A function this cannot answer leaves nothing to catch.
        "IFERROR" => match args.first().and_then(|value| value.eval(context)) {
            Some(Value::Error(_)) => arg(1),
            Some(value) => Some(value),
            None => None,
        },
        // `CHAR` spells one character by its code — the documents use it to put
        // a line break inside a concatenation.
        "CHAR" => {
            let code = count(0)?.trunc();
            if !(1.0..=255.0).contains(&code) {
                return Some(Value::Error("#VALUE!"));
            }
            Some(match char::from_u32(code as u32) {
                Some(ch) => Value::Text(ch.to_string()),
                None => Value::Error("#VALUE!"),
            })
        }
        // `COUNTIFS` counts the rows where every range's own criterion holds.
        // The ranges have to be the same size; Excel refuses the call when
        // they are not.
        "COUNTIFS" => {
            if args.is_empty() || args.len() % 2 != 0 {
                return None;
            }
            let mut columns: Vec<Vec<Value>> = Vec::new();
            let mut criteria: Vec<Value> = Vec::new();
            for pair in args.chunks(2) {
                let index = columns.len() * 2;
                columns.push(spread(args, index, context)?);
                criteria.push(pair[1].eval(context)?);
            }
            if columns.iter().any(|column| column.len() != columns[0].len()) {
                return Some(Value::Error("#VALUE!"));
            }
            let hits = (0..columns[0].len())
                .filter(|&row| {
                    columns
                        .iter()
                        .zip(&criteria)
                        .all(|(column, rule)| criteria_holds(&column[row], rule))
                })
                .count();
            Some(Value::Number(hits as f64))
        }
        // `COUNTBLANK` counts what shows nothing: an empty cell, or text that
        // spells nothing.
        "COUNTBLANK" => {
            let blanks = spread(args, 0, context)?
                .iter()
                .filter(|value| match value {
                    Value::Blank => true,
                    Value::Text(text) => text.is_empty(),
                    _ => false,
                })
                .count();
            Some(Value::Number(blanks as f64))
        }
        // `SUBSTITUTE` replaces text exactly: every occurrence, or the one at
        // the given position counting from one.
        "SUBSTITUTE" => {
            let source = text(&arg(0)?);
            let old = text(&arg(1)?);
            let new = text(&arg(2)?);
            if old.is_empty() {
                return Some(Value::Text(source));
            }
            if args.len() > 3 {
                let wanted = count(3)?.trunc();
                if wanted < 1.0 {
                    return Some(Value::Error("#VALUE!"));
                }
                let mut out = String::new();
                let mut rest = source.as_str();
                let mut seen = 1i64;
                while let Some(at) = rest.find(&old) {
                    if seen == wanted as i64 {
                        out.push_str(&rest[..at]);
                        out.push_str(&new);
                        out.push_str(&rest[at + old.len()..]);
                        return Some(Value::Text(out));
                    }
                    out.push_str(&rest[..at + old.len()]);
                    rest = &rest[at + old.len()..];
                    seen += 1;
                }
                Some(Value::Text(source))
            } else {
                Some(Value::Text(source.replace(&old, &new)))
            }
        }
        "MOD" => {
            let (a, b) = (count(0)?, count(1)?);
            (b != 0.0).then(|| Value::Number(a - b * (a / b).floor()))
        }
        "ROW" => Some(Value::Number(context.here().0 as f64 + 1.0)),
        "COLUMN" => Some(Value::Number(context.here().1 as f64 + 1.0)),
        "ABS" => Some(Value::Number(count(0)?.abs())),
        "INT" => Some(Value::Number(count(0)?.floor())),
        "ROUND" => {
            let digits = if args.len() > 1 { count(1)? } else { 0.0 };
            let scale = 10f64.powf(digits);
            Some(Value::Number((count(0)? * scale).round() / scale))
        }
        "LEN" => Some(Value::Number(text(&arg(0)?).chars().count() as f64)),
        "TRIM" => Some(Value::Text(text(&arg(0)?).trim().to_owned())),
        "UPPER" => Some(Value::Text(text(&arg(0)?).to_uppercase())),
        "LOWER" => Some(Value::Text(text(&arg(0)?).to_lowercase())),
        "LEFT" | "RIGHT" => {
            let length = if args.len() > 1 { count(1)? } else { 1.0 };
            let want = length.max(0.0) as usize;
            let value = text(&arg(0)?);
            let taken: String = if name == "LEFT" {
                value.chars().take(want).collect()
            } else {
                let skip = value.chars().count().saturating_sub(want);
                value.chars().skip(skip).collect()
            };
            Some(Value::Text(taken))
        }
        "MID" => {
            let value = text(&arg(0)?);
            let start = count(1)?.max(1.0) as usize - 1;
            let want = count(2)?.max(0.0) as usize;
            Some(Value::Text(value.chars().skip(start).take(want).collect()))
        }
        // `SEARCH` looks for text without caring about case and with Excel's
        // wildcards; `FIND` matches the text exactly. Both answer a 1-based
        // position, and `#VALUE!` when there is none.
        "SEARCH" | "FIND" => {
            let needle: Vec<char> = text(&arg(0)?).chars().collect();
            let haystack: Vec<char> = text(&arg(1)?).chars().collect();
            let start = if args.len() > 2 { count(2)? } else { 1.0 };
            let start = start.trunc();
            if !start.is_finite() || start < 1.0 {
                return Some(Value::Error("#VALUE!"));
            }
            let from = start as usize - 1;
            let found = (from..=haystack.len()).find(|&at| {
                if name == "SEARCH" {
                    search_at(&needle, &haystack[at..])
                } else {
                    haystack[at..].starts_with(&needle)
                }
            });
            Some(match found {
                Some(at) => Value::Number(at as f64 + 1.0),
                None => Value::Error("#VALUE!"),
            })
        }
        "DATE" => {
            let serial = date_serial(count(0)?.trunc(), count(1)?.trunc(), count(2)?.trunc());
            Some(match serial {
                Some(serial) => Value::Number(serial),
                None => Value::Error("#NUM!"),
            })
        }
        // The documents use `CELL` only to learn where the workbook lives, so
        // the other info types stay unanswered rather than guessed at.
        "CELL" => {
            if !text(&arg(0)?).eq_ignore_ascii_case("filename") {
                return None;
            }
            let sheet = match args.get(1) {
                Some(Formula::Cell(sheet, _)) => sheet.as_deref(),
                _ => None,
            };
            Some(Value::Text(context.filename(sheet)?))
        }
        "CONCATENATE" => {
            let mut out = String::new();
            for arg in args {
                out.push_str(&text(&arg.eval(context)?));
            }
            Some(Value::Text(out))
        }
        "SUM" | "MAX" | "MIN" => {
            let numbers = numbers_in(args, context)?;
            // Excel answers zero for a maximum or minimum over nothing, but a
            // session of positive numbers must not be folded from zero or the
            // smallest would always be that zero.
            let value = if numbers.is_empty() {
                0.0
            } else {
                match name {
                    "SUM" => numbers.iter().sum(),
                    "MAX" => numbers.iter().copied().fold(f64::NEG_INFINITY, f64::max),
                    _ => numbers.iter().copied().fold(f64::INFINITY, f64::min),
                }
            };
            Some(Value::Number(value))
        }
        "COUNTA" => {
            let mut count = 0.0;
            for index in 0..args.len() {
                for value in spread(args, index, context)? {
                    if value != Value::Blank {
                        count += 1.0;
                    }
                }
            }
            Some(Value::Number(count))
        }
        "COUNTIF" => {
            let values = spread(args, 0, context)?;
            let criteria = arg(1)?;
            let hits = values.iter().filter(|value| criteria_holds(value, &criteria)).count();
            Some(Value::Number(hits as f64))
        }
        "TEXT" => {
            let value = arg(0)?;
            let code = text(&arg(1)?);
            Some(Value::Text(format_as(&value, &code)?))
        }
        "INDIRECT" => {
            // The address is built at run time — `"A"&ROW()-1` is how a
            // generated sheet walks up its own column — so it is parsed here
            // rather than with the rest of the formula.
            match Formula::parse(&text(&arg(0)?))? {
                Formula::Cell(sheet, at) => {
                    let (row, col) = locate(&at, context)?;
                    Some(context.value_in(sheet.as_deref(), row, col))
                }
                _ => None,
            }
        }
        // A function this cannot answer is one it must not guess at.
        _ => None,
    }
}

/// The numbers a set of arguments holds: a rectangle contributes the numbers
/// among its cells, anything else its own value. Text is skipped rather than
/// refused, which is what Excel does inside SUM and MAX.
pub fn numbers_in(args: &[Formula], context: &dyn Context) -> Option<Vec<f64>> {
    let mut out = Vec::new();
    for index in 0..args.len() {
        for value in spread(args, index, context)? {
            if let Value::Number(number) = value {
                out.push(number);
            }
        }
    }
    Some(out)
}

/// Whether a value answers `COUNTIF`'s criterion: a value, `">=5"`, or text with
/// Excel's `*` and `?` wildcards in it.
///
/// COUNTIF does not count blanks the way a formula compares them: a numeric
/// criterion skips an empty cell even though `A1=0` is true for one, while
/// `""` counts it and an explicit `"="` does not. A criterion cell that is
/// itself empty is read as zero.
pub fn criteria_holds(value: &Value, criteria: &Value) -> bool {
    let zero = Value::Number(0.0);
    let criteria = match criteria {
        Value::Blank => &zero,
        other => other,
    };
    let Value::Text(rule) = criteria else {
        return match (value, criteria) {
            (Value::Blank, Value::Number(_)) => false,
            _ => compare(value, criteria).is_some_and(|order| order.is_eq()),
        };
    };
    const SIGNS: [&str; 6] = [">=", "<=", "<>", ">", "<", "="];
    let found = SIGNS
        .iter()
        .find_map(|sign| rule.strip_prefix(sign).map(|rest| (*sign, rest)));
    let (test, rest) = found.unwrap_or(("=", rule.as_str()));
    let wanted = match number_text(rest) {
        Some(wanted) => Value::Number(wanted),
        None => Value::Text(rest.to_owned()),
    };
    if matches!(value, Value::Blank) {
        return match (&wanted, test) {
            // An order or an equality against a number leaves an empty cell
            // out; "not equal" is the one criterion that counts it.
            (Value::Number(_), "<>") => true,
            (Value::Number(_), _) => false,
            // `""` counts empty cells; an explicit `"="` counts only text
            // that spells nothing.
            (Value::Text(text), "=") if text.is_empty() => found.is_none(),
            _ => compare(value, &wanted).is_some_and(|order| matches_order(test, order)),
        };
    }
    if test == "=" && matches!(&wanted, Value::Text(text) if text.contains(['*', '?'])) {
        let Value::Text(have) = value else {
            return false;
        };
        return wildcard(&text_string(&wanted), have);
    }
    match compare(value, &wanted) {
        Some(order) => matches_order(test, order),
        // Across kinds there is no order; only "not equal" can be answered.
        None => test == "<>",
    }
}

pub fn matches_order(test: &str, order: std::cmp::Ordering) -> bool {
    match test {
        "=" => order.is_eq(),
        "<>" => !order.is_eq(),
        ">" => order.is_gt(),
        ">=" => order.is_ge(),
        "<" => order.is_lt(),
        _ => order.is_le(),
    }
}

pub fn text_string(value: &Value) -> String {
    match value {
        Value::Text(text) => text.clone(),
        other => text(other),
    }
}

/// A number written out in the criterion, or `None` when it is text.
pub fn number_text(text: &str) -> Option<f64> {
    let trimmed = text.trim();
    (!trimmed.is_empty()).then(|| trimmed.parse().ok()).flatten()
}

/// Excel's own wildcards: `*` for a run of characters, `?` for one, both
/// ignoring case.
pub fn wildcard(pattern: &str, text: &str) -> bool {
    let pattern: Vec<char> = pattern.to_uppercase().chars().collect();
    let text: Vec<char> = text.to_uppercase().chars().collect();
    fn go(pattern: &[char], text: &[char]) -> bool {
        match pattern.first() {
            None => text.is_empty(),
            Some('*') => (0..=text.len()).any(|skip| go(&pattern[1..], &text[skip..])),
            Some('?') => !text.is_empty() && go(&pattern[1..], &text[1..]),
            Some(wanted) => text.first() == Some(wanted) && go(&pattern[1..], &text[1..]),
        }
    }
    go(&pattern, &text)
}

/// Exact `VLOOKUP` matching: text against text ignores case and honors the
/// same wildcards `COUNTIF` does; everything else compares by value.
pub fn lookup_matches(key: &Value, wanted: &Value) -> bool {
    if let (Value::Text(key), Value::Text(wanted)) = (key, wanted) {
        if wanted.contains(['*', '?']) {
            return wildcard(wanted, key);
        }
    }
    compare(key, wanted).is_some_and(|order| order.is_eq())
}

/// Whether `SEARCH`'s pattern matches at the start of this text: `*` for a run
/// of characters, `?` for one, `~` for the next character itself, and no case
/// to any of it. The rest of the text may be anything — the caller is looking
/// for a position, not for the whole string to match.
pub fn search_at(pattern: &[char], text: &[char]) -> bool {
    match pattern.first() {
        None => true,
        Some('~') => match pattern.get(1) {
            Some(literal) => {
                text.first().is_some_and(|ch| ch.eq_ignore_ascii_case(literal)) && search_at(&pattern[2..], &text[1..])
            }
            None => text.first().is_some_and(|ch| *ch == '~') && search_at(&pattern[1..], &text[1..]),
        },
        Some('*') => (0..=text.len()).any(|skip| search_at(&pattern[1..], &text[skip..])),
        Some('?') => !text.is_empty() && search_at(&pattern[1..], &text[1..]),
        Some(wanted) => {
            text.first().is_some_and(|ch| ch.eq_ignore_ascii_case(wanted)) && search_at(&pattern[1..], &text[1..])
        }
    }
}

/// The serial number Excel gives a date, measured against the 1900 system it
/// ships: month and day run past their own bounds into the next month or year,
/// years below 1900 count inside it, and everything before 1900-03-01 is one
/// serial lower than the calendar says, because Excel keeps a 1900-02-29 that
/// never happened.
pub fn date_serial(year: f64, month: f64, day: f64) -> Option<f64> {
    if !year.is_finite() || !month.is_finite() || !day.is_finite() {
        return None;
    }
    let mut year = year as i64;
    if (0..1900).contains(&year) {
        year += 1900;
    }
    let month = month as i64;
    let day = day as i64;
    if !(1900..=9999).contains(&year) || !(-1_200_000..=1_200_000).contains(&month) {
        return None;
    }
    if !(-4_000_000..=4_000_000).contains(&day) {
        return None;
    }
    let months = year.checked_mul(12)?.checked_add(month - 1)?;
    let first = NaiveDate::from_ymd_opt(
        i32::try_from(months.div_euclid(12)).ok()?,
        months.rem_euclid(12) as u32 + 1,
        1,
    )?;
    let date = first.checked_add_signed(chrono::TimeDelta::days(day - 1))?;
    let epoch = NaiveDate::from_ymd_opt(1899, 12, 30)?;
    let mut serial = i64::from(date.num_days_from_ce()) - i64::from(epoch.num_days_from_ce());
    if date < NaiveDate::from_ymd_opt(1900, 3, 1)? {
        serial -= 1;
    }
    (serial >= 1).then_some(serial as f64)
}

/// `TEXT(value, "yyyy/mm/dd")`: a number rendered through a format code. The
/// codes are the number formats the rest of the app already reads, so a date is
/// the same serial turned the same way.
pub fn format_as(value: &Value, code: &str) -> Option<String> {
    let serial = number(value)?;
    let when = calamine::ExcelDateTime::new(serial, calamine::ExcelDateTimeType::DateTime, false);
    crate::numfmt::apply(&calamine::Data::DateTime(when), code)
}

pub fn truth(value: &Value) -> Option<bool> {
    match value {
        Value::Bool(value) => Some(*value),
        Value::Number(value) => Some(*value != 0.0),
        Value::Blank => Some(false),
        Value::Text(text) => match text.to_uppercase().as_str() {
            "TRUE" => Some(true),
            "FALSE" => Some(false),
            _ => None,
        },
        // A value that is not there at all cannot be true or false.
        Value::Error(_) => None,
    }
}

/// Excel's comparison looks at the two values' kinds before their contents: text
/// is never equal to a number, and an empty cell counts as `""` against text and
/// as zero against a number.
pub fn compare(a: &Value, b: &Value) -> Option<std::cmp::Ordering> {
    match (a, b) {
        (Value::Text(a), Value::Text(b)) => Some(a.to_uppercase().cmp(&b.to_uppercase())),
        (Value::Bool(a), Value::Bool(b)) => Some(a.cmp(b)),
        (Value::Bool(a), Value::Number(b)) | (Value::Number(b), Value::Bool(a)) => (*a as u8 as f64).partial_cmp(b),
        (Value::Number(a), Value::Number(b)) => a.partial_cmp(b),
        (Value::Blank, Value::Blank) => Some(std::cmp::Ordering::Equal),
        (Value::Blank, Value::Text(b)) => Some("".cmp(b.as_str())),
        (Value::Text(a), Value::Blank) => Some(a.as_str().cmp("")),
        (Value::Blank, Value::Number(b)) => 0f64.partial_cmp(b),
        (Value::Number(a), Value::Blank) => a.partial_cmp(&0f64),
        // Text against a number or a boolean has no equality and no order; an
        // empty cell against a boolean is not `FALSE` either.
        _ => None,
    }
}

/// A value as text would spell it. Excel writes a whole number without a
/// trailing `.0`, and that is what `&` and `CONCATENATE` produce.
pub fn text(value: &Value) -> String {
    match value {
        Value::Text(text) => text.clone(),
        Value::Number(value) => {
            if value.fract() == 0.0 && value.abs() < 1e15 {
                format!("{}", *value as i64)
            } else {
                format!("{value}")
            }
        }
        Value::Bool(value) => value.to_string().to_uppercase(),
        Value::Blank => String::new(),
        // Excel carries the code through a concatenation as its text.
        Value::Error(code) => (*code).to_owned(),
    }
}

pub fn number(value: &Value) -> Option<f64> {
    match value {
        Value::Number(value) => Some(*value),
        Value::Bool(value) => Some(if *value { 1.0 } else { 0.0 }),
        Value::Blank => Some(0.0),
        // Excel refuses a text-to-number coercion outright where it matters, and
        // inventing one would invent an answer with it.
        Value::Text(_) | Value::Error(_) => None,
    }
}

// ---------------------------------------------------------------------------
// Tokenizer and parser
// ---------------------------------------------------------------------------
