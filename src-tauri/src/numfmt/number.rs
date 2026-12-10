use super::*;

/// Renders a number through a format code, or `None` when the code is a date
/// or a construct this does not model. The tests read numbers this way; the
/// grid itself renders through `render_number_value`, which keeps the fill
/// list beside the text.
#[cfg(test)]
pub fn number(value: f64, code: &str) -> Option<String> {
    render_number_value(value, code).map(|rendered| rendered.text)
}

pub fn render_number_value(value: f64, code: &str) -> Option<Rendered> {
    if !value.is_finite() {
        return None;
    }
    let sections = split_sections(code);
    if sections.is_empty() || sections.iter().any(|section| has_date_field(section)) {
        return None;
    }
    let (section, auto_minus) = choose(&sections, value)?;
    let mut fills = Vec::new();
    let text = render_number(value, section, auto_minus, &mut fills)?;
    Some(Rendered { text, fills })
}

/// The sections separated by an unquoted `;`.
pub fn split_sections(code: &str) -> Vec<&str> {
    let mut out = Vec::new();
    let mut start = 0;
    let mut chars = code.char_indices().peekable();
    while let Some((index, ch)) = chars.next() {
        match ch {
            '"' => {
                while let Some((_, inside)) = chars.next() {
                    if inside == '"' {
                        if chars.peek().is_some_and(|(_, next)| *next == '"') {
                            chars.next();
                        } else {
                            break;
                        }
                    }
                }
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            ';' => {
                out.push(&code[start..index]);
                start = index + 1;
            }
            _ => {}
        }
    }
    out.push(&code[start..]);
    out
}

/// The section a value belongs in, and whether a minus sign is still owed.
pub fn choose<'a>(sections: &'a [&'a str], value: f64) -> Option<(&'a str, bool)> {
    let conditions: Vec<Option<(&'static str, f64)>> = sections.iter().map(|section| condition(section)).collect();
    if conditions.iter().any(Option::is_some) {
        for (index, test) in conditions.iter().enumerate() {
            if let Some((op, number)) = test {
                if holds(op, value, *number) {
                    return Some((sections[index], value < 0.0));
                }
            }
        }
        // The last section without a test is the one that catches the rest.
        for (index, test) in conditions.iter().enumerate().rev() {
            if test.is_none() {
                return Some((sections[index], value < 0.0));
            }
        }
        return Some(("", false));
    }
    let mut chosen = 0;
    let mut auto_minus = value < 0.0;
    match sections.len() {
        0 => return None,
        1 => {}
        2 => {
            if value < 0.0 {
                chosen = 1;
                auto_minus = false;
            }
        }
        _ => {
            if value < 0.0 {
                chosen = 1;
                auto_minus = false;
            } else if value == 0.0 {
                chosen = 2;
            }
        }
    }
    Some((sections[chosen], auto_minus))
}

/// A `[=0]`-style test at the front of a section.
pub fn condition(section: &str) -> Option<(&'static str, f64)> {
    let rest = section.trim_start().strip_prefix('[')?;
    let end = rest.find(']')?;
    let inside = &rest[..end];
    for op in ["<=", ">=", "<>", "=", "<", ">"] {
        if let Some(number) = inside.strip_prefix(op) {
            if let Ok(number) = number.trim().parse::<f64>() {
                return Some((op, number));
            }
        }
    }
    None
}

pub fn holds(op: &str, value: f64, number: f64) -> bool {
    match op {
        "<=" => value <= number,
        ">=" => value >= number,
        "<>" => value != number,
        "=" => value == number,
        "<" => value < number,
        _ => value > number,
    }
}

/// Splits a section into the pieces that are written out and the digits that
/// are filled in.
pub fn tokens(section: &str) -> Vec<Token> {
    let chars: Vec<char> = section.chars().collect();
    let mut out = Vec::new();
    let mut index = 0;
    while index < chars.len() {
        match chars[index] {
            '"' => {
                index += 1;
                let mut text = String::new();
                while index < chars.len() {
                    if chars[index] == '"' {
                        if chars.get(index + 1) == Some(&'"') {
                            text.push('"');
                            index += 2;
                            continue;
                        }
                        index += 1;
                        break;
                    }
                    text.push(chars[index]);
                    index += 1;
                }
                out.push(Token::Text(text));
            }
            '\\' => {
                if let Some(ch) = chars.get(index + 1) {
                    out.push(Token::Text(ch.to_string()));
                }
                index += 2;
            }
            // `_x` reserves the width of x: a space is the closest this can get.
            '_' => {
                out.push(Token::Text(" ".to_owned()));
                index += 2;
            }
            // `*x` is the fill: the caller repeats x to the cell's edge once
            // it knows the width.
            '*' => {
                if let Some(ch) = chars.get(index + 1) {
                    out.push(Token::Fill(*ch));
                }
                index += 2;
            }
            '[' => {
                let start = index + 1;
                let mut end = start;
                while end < chars.len() && chars[end] != ']' {
                    end += 1;
                }
                let inside: String = chars[start..end].iter().collect();
                if let Some(symbol) = currency_symbol(&inside) {
                    if !symbol.is_empty() {
                        out.push(Token::Text(symbol));
                    }
                }
                index = end + 1;
            }
            '0' | '#' | '?' => {
                out.push(Token::Digit(chars[index]));
                index += 1;
            }
            '.' => {
                out.push(Token::Dot);
                index += 1;
            }
            ',' => {
                out.push(Token::Comma);
                index += 1;
            }
            '%' => {
                out.push(Token::Percent);
                index += 1;
            }
            '/' => {
                out.push(Token::Slash);
                index += 1;
            }
            'E' | 'e' => match chars.get(index + 1) {
                Some('+') | Some('-') => {
                    let plus = chars[index + 1] == '+';
                    let start = index + 2;
                    let mut end = start;
                    while chars.get(end) == Some(&'0') {
                        end += 1;
                    }
                    if end > start {
                        out.push(Token::Exponent {
                            plus,
                            digits: end - start,
                        });
                        index = end;
                    } else {
                        out.push(Token::Text(chars[index].to_string()));
                        index += 1;
                    }
                }
                _ => {
                    out.push(Token::Text(chars[index].to_string()));
                    index += 1;
                }
            },
            ch if ch.eq_ignore_ascii_case(&'g') => {
                let rest: String = chars[index..].iter().collect();
                if rest.to_ascii_lowercase().starts_with("general") {
                    out.push(Token::General);
                    index += 7;
                } else {
                    out.push(Token::Text(ch.to_string()));
                    index += 1;
                }
            }
            other => {
                out.push(Token::Text(other.to_string()));
                index += 1;
            }
        }
    }
    out
}

/// `[$¥-411]` names a currency symbol; `[$-411]` and `[Red]` name none.
pub fn currency_symbol(inside: &str) -> Option<String> {
    let rest = inside.strip_prefix('$')?;
    let symbol = match rest.rfind('-') {
        Some(at) => &rest[..at],
        None => rest,
    };
    Some(symbol.to_owned())
}

pub fn render_number(value: f64, section: &str, auto_minus: bool, fills: &mut Vec<(usize, char)>) -> Option<String> {
    let items = tokens(section);
    let percents = items.iter().filter(|item| matches!(item, Token::Percent)).count();
    let scaled = value * 100f64.powi(percents as i32);
    // "General" is the number's own spelling, with whatever text surrounds it.
    if items.iter().any(|item| matches!(item, Token::General)) {
        let mut out = String::new();
        if auto_minus {
            out.push('-');
        }
        for item in &items {
            match item {
                Token::Text(text) => out.push_str(text),
                Token::Percent => out.push('%'),
                Token::General => out.push_str(&general_text(scaled)),
                Token::Fill(ch) => fills.push((out.chars().count(), *ch)),
                _ => {}
            }
        }
        return Some(out);
    }
    if let Some(at) = items.iter().position(|item| matches!(item, Token::Exponent { .. })) {
        return render_scientific(scaled, &items, at, auto_minus, fills);
    }
    if let Some(at) = items.iter().position(|item| matches!(item, Token::Slash)) {
        return render_fraction(scaled, &items, at, auto_minus, fills);
    }
    let has_region = items
        .iter()
        .any(|item| matches!(item, Token::Digit(_) | Token::Dot | Token::Comma));
    let has_digit = items.iter().any(|item| matches!(item, Token::Digit(_)));
    if !has_region || !has_digit {
        // No digits: the section is text alone, such as the "-" of a zero
        // section.
        let mut out = String::new();
        for item in &items {
            match item {
                Token::Text(text) => out.push_str(text),
                Token::Percent => out.push('%'),
                Token::Fill(ch) => fills.push((out.chars().count(), *ch)),
                _ => {}
            }
        }
        return Some(out);
    }
    let first = items
        .iter()
        .position(|item| matches!(item, Token::Digit(_) | Token::Dot | Token::Comma))?;
    let last = items
        .iter()
        .rposition(|item| matches!(item, Token::Digit(_) | Token::Dot | Token::Comma))?;

    let prefix = &items[..first];
    let pattern = &items[first..=last];
    let suffix = &items[last + 1..];

    let mut integer: Vec<char> = Vec::new();
    let mut fraction: Vec<char> = Vec::new();
    let mut after_dot = false;
    let mut grouping = false;
    let mut scale = 0usize;
    let last_digit = pattern.iter().rposition(|item| matches!(item, Token::Digit(_)))?;
    for (index, item) in pattern.iter().enumerate() {
        match item {
            Token::Digit(ch) => {
                if after_dot {
                    fraction.push(*ch);
                } else {
                    integer.push(*ch);
                }
            }
            Token::Dot => after_dot = true,
            Token::Comma => {
                if after_dot {
                    continue;
                }
                // A comma between digits groups them; one after the last digit
                // scales the value by a thousand.
                if index > last_digit {
                    scale += 1;
                } else {
                    grouping = true;
                }
            }
            _ => {}
        }
    }

    let magnitude = (scaled / 1000f64.powi(scale as i32)).abs();
    let places = fraction.len();
    let digits = round_scaled(magnitude, places);
    let split = digits.len() - places;
    let (integer_digits, fraction_digits) = (digits[..split].to_owned(), digits[split..].to_owned());

    let mandatory = integer.iter().filter(|ch| **ch == '0').count();
    let optional = integer.iter().filter(|ch| **ch == '?').count();
    let mut integer_text = integer_digits;
    if integer_text == "0" && mandatory == 0 {
        integer_text.clear();
    }
    while integer_text.len() < mandatory {
        integer_text.insert(0, '0');
    }
    if grouping && !integer_text.is_empty() {
        integer_text = group(&integer_text);
    }
    if optional > 0 {
        let wanted = mandatory + optional;
        let present = integer_text.chars().filter(|ch| ch.is_ascii_digit()).count();
        for _ in present..wanted {
            integer_text.insert(0, ' ');
        }
    }

    let fraction_text = if places > 0 {
        fraction_from(&fraction_digits, &fraction)
    } else {
        String::new()
    };

    let mut out = String::new();
    if auto_minus {
        out.push('-');
    }
    emit(prefix, &mut out, fills);
    out.push_str(&integer_text);
    if places > 0 {
        out.push('.');
        out.push_str(&fraction_text);
    }
    emit(suffix, &mut out, fills);
    Some(out)
}

/// `0.00E+00` and `##0.0E+0`: a mantissa and an exponent. The exponent is a
/// multiple of the integer placeholder count, which is what makes `##0.0` an
/// engineering format.
pub fn render_scientific(
    value: f64,
    items: &[Token],
    at: usize,
    auto_minus: bool,
    fills: &mut Vec<(usize, char)>,
) -> Option<String> {
    let Token::Exponent { plus, digits } = items[at] else {
        return None;
    };
    let before = &items[..at];
    let after = &items[at + 1..];
    let first = before.iter().position(|item| matches!(item, Token::Digit(_)))?;
    let prefix = &before[..first];
    let pattern = &before[first..];
    let mut integer = Vec::new();
    let mut fraction = Vec::new();
    let mut after_dot = false;
    for item in pattern {
        match item {
            Token::Digit(ch) => {
                if after_dot {
                    fraction.push(*ch);
                } else {
                    integer.push(*ch);
                }
            }
            Token::Dot => after_dot = true,
            _ => {}
        }
    }
    let slots = integer.len().max(1);
    let places = fraction.len();
    let magnitude = value.abs();
    let exponent = if magnitude == 0.0 {
        0
    } else {
        let floor = magnitude.log10().floor() as i64;
        floor.div_euclid(slots as i64) * slots as i64
    };
    let mantissa = magnitude / 10f64.powi(exponent as i32);
    let digits_text = round_scaled(mantissa, places);
    let split = digits_text.len() - places;
    let mut integer_text = digits_text[..split].to_owned();
    let mandatory = integer.iter().filter(|ch| **ch == '0').count();
    // Zero is written out to the full integer width: `000.0E+0`.
    let wanted = if magnitude == 0.0 { slots } else { mandatory };
    while integer_text.len() < wanted {
        integer_text.insert(0, '0');
    }
    let fraction_text = if places > 0 {
        fraction_from(&digits_text[split..], &fraction)
    } else {
        String::new()
    };
    let mut out = String::new();
    if auto_minus {
        out.push('-');
    }
    emit(prefix, &mut out, fills);
    out.push_str(&integer_text);
    if places > 0 {
        out.push('.');
        out.push_str(&fraction_text);
    }
    out.push('E');
    if exponent < 0 {
        out.push('-');
    } else if plus {
        out.push('+');
    }
    let exponent_text = exponent.abs().to_string();
    for _ in exponent_text.len()..digits.max(1) {
        out.push('0');
    }
    out.push_str(&exponent_text);
    emit(after, &mut out, fills);
    Some(out)
}

/// `# ?/?`, `# ??/??`, `?/??` or `# ?/8`: a best fraction with the
/// denominator the placeholders allow, or the one written out.
pub fn render_fraction(
    value: f64,
    items: &[Token],
    slash: usize,
    auto_minus: bool,
    fills: &mut Vec<(usize, char)>,
) -> Option<String> {
    let mut num_start = slash;
    while num_start > 0 && matches!(items[num_start - 1], Token::Digit(_)) {
        num_start -= 1;
    }
    if num_start == slash {
        return None;
    }
    let numerator_pattern: Vec<char> = items[num_start..slash]
        .iter()
        .filter_map(|item| match item {
            Token::Digit(ch) => Some(*ch),
            _ => None,
        })
        .collect();
    let mut den_end = slash + 1;
    let mut fixed: Option<u64> = None;
    let denominator_pattern: Vec<char>;
    match items.get(den_end) {
        Some(Token::Digit(_)) => {
            while matches!(items.get(den_end), Some(Token::Digit(_))) {
                den_end += 1;
            }
            denominator_pattern = items[slash + 1..den_end]
                .iter()
                .filter_map(|item| match item {
                    Token::Digit(ch) => Some(*ch),
                    _ => None,
                })
                .collect();
        }
        Some(Token::Text(text)) => {
            let digits: String = text.chars().filter(|ch| ch.is_ascii_digit()).collect();
            if digits.is_empty() || digits.len() != text.len() {
                return None;
            }
            fixed = digits.parse().ok().filter(|q| *q > 0);
            denominator_pattern = vec!['0'; digits.len()];
            den_end += 1;
        }
        _ => return None,
    }
    let integer_digits: Vec<(usize, char)> = items[..num_start]
        .iter()
        .enumerate()
        .filter_map(|(index, item)| match item {
            Token::Digit(ch) => Some((index, *ch)),
            _ => None,
        })
        .collect();
    let mixed = !integer_digits.is_empty();
    let first_numeric = if mixed { integer_digits[0].0 } else { num_start };
    let int_end = if mixed {
        integer_digits.last().map_or(num_start, |(index, _)| index + 1)
    } else {
        num_start
    };
    let prefix = &items[..first_numeric];
    let integer_pattern: Vec<char> = integer_digits.iter().map(|(_, ch)| *ch).collect();
    let between = &items[int_end..num_start];
    let suffix = &items[den_end..];

    let magnitude = value.abs();
    let mut whole = if mixed { magnitude.floor() } else { 0.0 };
    let remainder = if mixed { magnitude - whole } else { magnitude };
    let (mut p, q) = match fixed {
        Some(q) => (((remainder * q as f64).round() as u64), q),
        None => {
            let max_q = 10u64
                .saturating_pow(denominator_pattern.len() as u32)
                .saturating_sub(1)
                .max(1);
            let mut best = (0u64, 1u64, f64::INFINITY);
            for q in 1..=max_q {
                let p = (remainder * q as f64).round() as u64;
                let error = (remainder - p as f64 / q as f64).abs();
                if error < best.2 {
                    best = (p, q, error);
                }
            }
            (best.0, best.1)
        }
    };
    if mixed && p == q {
        // The fraction rounded up to a whole one: show it as the next integer.
        whole += 1.0;
        p = 0;
    }
    let blank = mixed && p == 0;

    let mut out = String::new();
    if auto_minus {
        out.push('-');
    }
    emit(prefix, &mut out, fills);
    if mixed {
        let whole_text = format!("{}", whole as u64);
        let text = if whole == 0.0 && !blank {
            if integer_pattern.iter().any(|ch| *ch == '0') {
                "0".to_owned()
            } else if integer_pattern.iter().any(|ch| *ch == '?') {
                " ".repeat(integer_pattern.len())
            } else {
                String::new()
            }
        } else {
            pad_number(&whole_text, &integer_pattern, true)
        };
        out.push_str(&text);
    }
    if blank {
        let mut spacing = String::new();
        let mut ignored = Vec::new();
        emit(between, &mut spacing, &mut ignored);
        let width = spacing.chars().count() + numerator_pattern.len() + 1 + denominator_pattern.len();
        for _ in 0..width {
            out.push(' ');
        }
    } else {
        emit(between, &mut out, fills);
        out.push_str(&pad_number(&p.to_string(), &numerator_pattern, true));
        out.push('/');
        out.push_str(&pad_number(&q.to_string(), &denominator_pattern, false));
    }
    emit(suffix, &mut out, fills);
    Some(out)
}

/// The fractional digits a `0/#/?` pattern keeps: optional zeros fall away
/// from the right, `?` leaves a space where one would have been, `0` keeps it.
pub fn fraction_from(digits: &str, pattern: &[char]) -> String {
    let places = pattern.len();
    let bytes = digits.as_bytes();
    let mut keep = vec![true; places];
    let mut trimming = true;
    for index in (0..places).rev() {
        let digit = bytes[index] as char;
        if trimming && digit == '0' {
            match pattern[index] {
                '#' | '?' => keep[index] = false,
                _ => trimming = false,
            }
        } else {
            trimming = false;
        }
    }
    let mut out = String::new();
    for index in 0..places {
        if keep[index] {
            out.push(bytes[index] as char);
        } else if pattern[index] == '?' {
            out.push(' ');
        }
    }
    out
}

/// A number set to the width of a placeholder run: `0` pads with zeros, `?`
/// with spaces, `#` not at all.
pub fn pad_number(text: &str, pattern: &[char], right_align: bool) -> String {
    let width = pattern.len();
    let pad = if pattern.iter().any(|ch| *ch == '0') {
        '0'
    } else if pattern.iter().any(|ch| *ch == '?') {
        ' '
    } else {
        return text.to_owned();
    };
    let fill = width.saturating_sub(text.chars().count());
    let mut out = String::new();
    if right_align {
        for _ in 0..fill {
            out.push(pad);
        }
        out.push_str(text);
    } else {
        out.push_str(text);
        for _ in 0..fill {
            out.push(pad);
        }
    }
    out
}

pub fn emit(items: &[Token], out: &mut String, fills: &mut Vec<(usize, char)>) {
    for item in items {
        match item {
            Token::Text(text) => out.push_str(text),
            Token::Percent => out.push('%'),
            Token::Comma => out.push(','),
            Token::Dot => out.push('.'),
            Token::Fill(ch) => fills.push((out.chars().count(), *ch)),
            _ => {}
        }
    }
}

/// The number rounded half away from zero at `places` decimals, as a string of
/// digits with the decimal point moved `places` to the right. The rounding
/// reads the number as its fifteen-decimal spelling — Excel rounds `1.005` up
/// to `1.01`, where the binary value alone is just under the half.
pub fn round_scaled(value: f64, places: usize) -> String {
    let text = format!("{:.15}", value.abs());
    let (int, frac) = text.split_once('.').unwrap_or((text.as_str(), ""));
    let mut digits: Vec<u8> = int.bytes().chain(frac.bytes().take(15)).collect();
    let cut = int.len() + places;
    while digits.len() <= cut {
        digits.push(b'0');
    }
    let round_up = digits[cut] >= b'5';
    let mut kept: Vec<u8> = digits[..cut].to_vec();
    if round_up {
        let mut index = kept.len();
        loop {
            if index == 0 {
                kept.insert(0, b'1');
                break;
            }
            index -= 1;
            if kept[index] == b'9' {
                kept[index] = b'0';
            } else {
                kept[index] += 1;
                break;
            }
        }
    }
    String::from_utf8(kept).unwrap_or_default()
}

pub fn group(digits: &str) -> String {
    let mut out = String::with_capacity(digits.len() + digits.len() / 3);
    for (index, ch) in digits.chars().enumerate() {
        if index > 0 && (digits.len() - index) % 3 == 0 {
            out.push(',');
        }
        out.push(ch);
    }
    out
}

pub fn general_text(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        format!("{value}")
    }
}
