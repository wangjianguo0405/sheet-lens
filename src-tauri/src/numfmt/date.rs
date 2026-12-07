use super::*;

/// The language this section's fields are read in: a locale tag wins, and a
/// section without one follows the reader.
pub fn date_locale(section: &str) -> crate::layout::ReaderLocale {
    use crate::layout::ReaderLocale;
    let chars: Vec<char> = section.chars().collect();
    let mut index = 0;
    while index < chars.len() {
        match chars[index] {
            '"' => {
                index += 1;
                while index < chars.len() && chars[index] != '"' {
                    index += 1;
                }
                index += 1;
            }
            '\\' | '_' | '*' => index += 2,
            '[' => {
                let start = index + 1;
                let mut end = start;
                while end < chars.len() && chars[end] != ']' {
                    end += 1;
                }
                let inside: String = chars[start..end].iter().collect();
                if let Some(tag) = inside.strip_prefix("$-") {
                    // `[$-xxx]` names a locale; its last three hex digits are
                    // the language when the id lays them out that way.
                    let digits: String = tag.chars().take_while(|c| c.is_ascii_hexdigit()).collect();
                    // `[$-F800]` is "the system's long date", not a language.
                    if digits.eq_ignore_ascii_case("F800") {
                        return reader_locale();
                    }
                    let language = &digits[digits.len().saturating_sub(3)..];
                    return match language {
                        "411" => ReaderLocale::Japanese,
                        "404" => ReaderLocale::TraditionalChinese,
                        "804" => ReaderLocale::SimplifiedChinese,
                        "412" => ReaderLocale::Korean,
                        _ => ReaderLocale::English,
                    };
                }
                index = end + 1;
            }
            _ => index += 1,
        }
    }
    reader_locale()
}

pub fn date(datetime: &ExcelDateTime, code: &str) -> Option<String> {
    let section = first_section(code);
    if !has_date_field(section) {
        return None;
    }
    let serial = datetime.as_f64();
    // Excel has no date before 1900; it shows an error, not a serial.
    if serial < 0.0 {
        return None;
    }
    // Serial zero is Excel's 1900-01-00, a day before the calendar starts.
    if serial < 1.0 {
        return Some(render_day_zero(serial, section));
    }
    let naive = datetime.as_datetime()?;
    Some(render(&naive, section, serial))
}

/// The part before the first unquoted `;`, which is the one dates use.
pub fn first_section(code: &str) -> &str {
    let mut quoted = false;
    for (index, ch) in code.char_indices() {
        match ch {
            '"' => quoted = !quoted,
            ';' if !quoted => return &code[..index],
            _ => {}
        }
    }
    code
}

/// Whether a section names a date or time field. Quoted text, escapes and
/// brackets say nothing about the kind of format.
pub fn has_date_field(section: &str) -> bool {
    let chars: Vec<char> = section.chars().collect();
    let mut index = 0;
    while index < chars.len() {
        // `General` is the one word whose letters are not fields.
        if matches!(chars[index], 'g' | 'G') {
            let word: String = chars[index..].iter().take(7).collect();
            if word.eq_ignore_ascii_case("general") {
                index += 7;
                continue;
            }
        }
        match chars[index] {
            '"' => {
                index += 1;
                while index < chars.len() && chars[index] != '"' {
                    index += 1;
                }
                index += 1;
            }
            '\\' | '_' | '*' => index += 2,
            '[' => {
                let start = index + 1;
                let mut end = start;
                while end < chars.len() && chars[end] != ']' {
                    end += 1;
                }
                let inside: String = chars[start..end].iter().collect();
                if elapsed_spec(&inside).is_some() {
                    return true;
                }
                index = end + 1;
            }
            ch if "ymdhs".contains(ch.to_ascii_lowercase()) => return true,
            // The era fields: `g` names the era, `e` its year. `E+`/`e-` is
            // scientific notation, not an era year.
            'g' => return true,
            'e' => {
                if matches!(chars.get(index + 1), Some('+') | Some('-')) {
                    index += 1;
                } else {
                    return true;
                }
            }
            // `aaa`/`aaaa` name the weekday; `a`, `aa` and `A/P` do not.
            'a' | 'A' => {
                let width = run_length(&chars, index, chars[index]);
                if width >= 3 {
                    return true;
                }
                index += width;
            }
            _ => index += 1,
        }
    }
    false
}

/// The Japanese era a date falls in, for the `g` and `e` fields.
#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Era {
    Meiji,
    Taisho,
    Showa,
    Heisei,
    Reiwa,
}

impl Era {
    /// The era whose first day is the latest one not after this date. Excel's
    /// calendar starts in 1900, so Meiji is the earliest a cell can name.
    pub fn at(year: i32, month: u32, day: u32) -> Era {
        let date = (year, month, day);
        if date >= (2019, 5, 1) {
            Era::Reiwa
        } else if date >= (1989, 1, 8) {
            Era::Heisei
        } else if date >= (1926, 12, 25) {
            Era::Showa
        } else if date >= (1912, 7, 30) {
            Era::Taisho
        } else {
            Era::Meiji
        }
    }

    pub fn first_year(self) -> i32 {
        match self {
            Era::Meiji => 1868,
            Era::Taisho => 1912,
            Era::Showa => 1926,
            Era::Heisei => 1989,
            Era::Reiwa => 2019,
        }
    }

    /// The era's initial, which `g` prints on its own: `R` for 令和.
    pub fn letter(self) -> char {
        match self {
            Era::Meiji => 'M',
            Era::Taisho => 'T',
            Era::Showa => 'S',
            Era::Heisei => 'H',
            Era::Reiwa => 'R',
        }
    }

    pub fn name(self) -> &'static str {
        match self {
            Era::Meiji => "明治",
            Era::Taisho => "大正",
            Era::Showa => "昭和",
            Era::Heisei => "平成",
            Era::Reiwa => "令和",
        }
    }
}

/// The fields a date format can print.
pub struct Parts {
    pub year: i32,
    pub month: u32,
    pub day: u32,
    pub hour: u32,
    pub minute: u32,
    pub second: u32,
    pub weekday: Weekday,
    pub era: Era,
    /// Whole seconds since serial zero, which `[h]`, `[m]` and `[s]` count.
    pub elapsed: u64,
}

pub fn parts_of(value: &NaiveDateTime, serial: f64) -> Parts {
    Parts {
        year: value.year(),
        month: value.month(),
        day: value.day(),
        hour: value.hour(),
        minute: value.minute(),
        second: value.second(),
        weekday: value.weekday(),
        era: Era::at(value.year(), value.month(), value.day()),
        elapsed: elapsed_seconds(serial),
    }
}

pub fn elapsed_seconds(serial: f64) -> u64 {
    (serial * 86_400.0 + 0.5).max(0.0) as u64
}

pub fn render_day_zero(serial: f64, section: &str) -> String {
    let seconds = elapsed_seconds(serial);
    render_parts(
        &Parts {
            year: 1900,
            month: 1,
            day: 0,
            hour: ((seconds / 3_600) % 24) as u32,
            minute: ((seconds / 60) % 60) as u32,
            second: (seconds % 60) as u32,
            // Excel's serial zero falls on the Sunday before its day one.
            weekday: Weekday::Sun,
            era: Era::at(1900, 1, 1),
            elapsed: seconds,
        },
        section,
    )
}

pub fn render(value: &NaiveDateTime, section: &str, serial: f64) -> String {
    render_parts(&parts_of(value, serial), section)
}

pub fn render_parts(value: &Parts, section: &str) -> String {
    let chars: Vec<char> = section.chars().collect();
    // `上午/下午` is Excel's Chinese AM/PM pair, written as one unquoted token,
    // and it puts the hour on a 12-hour clock the same way `AM/PM` does.
    let chinese_am_pm = contains_str(&chars, "上午/下午");
    let twelve_hour = chinese_am_pm || contains_ignore_case(&chars, "AM/PM") || contains_ignore_case(&chars, "A/P");
    let locale = date_locale(section);
    let japanese_era = locale == crate::layout::ReaderLocale::Japanese;
    let mut out = String::new();
    let mut index = 0;
    let mut seen_hour = false;
    const CHINESE_PAIR: [char; 5] = ['上', '午', '/', '下', '午'];

    while index < chars.len() {
        if chars[index..].starts_with(&CHINESE_PAIR) {
            out.push_str(if value.hour < 12 { "上午" } else { "下午" });
            index += CHINESE_PAIR.len();
            continue;
        }
        let ch = chars[index];
        match ch {
            '"' => {
                index += 1;
                while index < chars.len() && chars[index] != '"' {
                    out.push(chars[index]);
                    index += 1;
                }
                index += 1;
            }
            '\\' => {
                if index + 1 < chars.len() {
                    out.push(chars[index + 1]);
                }
                index += 2;
            }
            // `_x` reserves a space and `*x` repeats a fill; neither matters here.
            '_' | '*' => index += 2,
            '[' => {
                let before = index;
                while index < chars.len() && chars[index] != ']' {
                    index += 1;
                }
                let inside: String = chars[before + 1..index].iter().collect();
                if let Some((letter, width)) = elapsed_spec(&inside) {
                    let total = value.elapsed;
                    let unit = match letter {
                        'h' => total / 3_600,
                        'm' => total / 60,
                        _ => total,
                    };
                    if width >= 2 {
                        out.push_str(&format!("{unit:02}"));
                    } else {
                        out.push_str(&unit.to_string());
                    }
                    // An `m` after an elapsed hour counts minutes, as it does
                    // after a clock hour.
                    if letter == 'h' {
                        seen_hour = true;
                    }
                }
                index += 1;
            }
            'y' | 'd' | 'h' | 's' | 'm' => {
                let width = run_length(&chars, index, ch);
                // `m` is minutes when an hour came before it or seconds follow,
                // and months otherwise.
                let minutes = ch == 'm' && (seen_hour || seconds_follow(&chars, index + width));
                out.push_str(&field(value, ch, width, minutes, twelve_hour));
                if ch == 'h' {
                    seen_hour = true;
                }
                index += width;
            }
            // The era fields, measured from Excel (2026-12): `g` is `R`, `令`
            // and `令和` at widths 1, 2 and 3; `e` is the era year, padded at
            // width 2. Without the Japanese era both print nothing and the
            // plain year, which is what `[$-404]e/m/d` shows.
            'g' => {
                let width = run_length(&chars, index, ch);
                if japanese_era {
                    match width {
                        1 => out.push(value.era.letter()),
                        2 => out.extend(value.era.name().chars().take(1)),
                        _ => out.push_str(value.era.name()),
                    }
                }
                index += width;
            }
            'e' => {
                let width = run_length(&chars, index, ch);
                if japanese_era {
                    let year = value.year - value.era.first_year() + 1;
                    if width >= 2 {
                        out.push_str(&format!("{year:02}"));
                    } else {
                        out.push_str(&year.to_string());
                    }
                } else {
                    out.push_str(&value.year.to_string());
                }
                index += width;
            }
            'A' | 'a' => {
                let width = run_length(&chars, index, ch);
                let rest: String = chars[index..].iter().collect();
                let upper = rest.to_uppercase();
                if width >= 3 {
                    // `aaa` and `aaaa`: the weekday in the field's language.
                    out.push_str(weekday_name(locale, width >= 4, value.weekday));
                    index += width;
                } else if upper.starts_with("AM/PM") {
                    out.push_str(if value.hour < 12 { "AM" } else { "PM" });
                    index += 5;
                } else if upper.starts_with("A/P") {
                    out.push_str(if value.hour < 12 { "A" } else { "P" });
                    index += 3;
                } else {
                    out.push(ch);
                    index += 1;
                }
            }
            other => {
                out.push(other);
                index += 1;
            }
        }
    }
    out
}

pub fn run_length(chars: &[char], start: usize, ch: char) -> usize {
    let mut width = 0;
    while start + width < chars.len() && chars[start + width] == ch {
        width += 1;
    }
    width
}

/// `[h]`, `[mm]`, `[ss]`: a total rather than a clock field. Only an all-letter
/// bracket is one; `[Red]` and `[Magenta]` name colours.
pub fn elapsed_spec(inside: &str) -> Option<(char, usize)> {
    let lower = inside.to_ascii_lowercase();
    let mut chars = lower.chars();
    let letter = chars.next()?;
    if !"hms".contains(letter) || !chars.all(|ch| ch == letter) {
        return None;
    }
    Some((letter, inside.chars().count()))
}

pub fn seconds_follow(chars: &[char], mut index: usize) -> bool {
    while index < chars.len() {
        match chars[index] {
            's' => return true,
            'h' | 'd' | 'y' | 'm' => return false,
            _ => index += 1,
        }
    }
    false
}

pub fn contains_ignore_case(chars: &[char], needle: &str) -> bool {
    let text: String = chars.iter().collect::<String>().to_uppercase();
    text.contains(needle)
}

/// Whether `needle` appears as a run of characters in `chars`.
pub fn contains_str(chars: &[char], needle: &str) -> bool {
    let needle: Vec<char> = needle.chars().collect();
    needle.len() <= chars.len() && chars.windows(needle.len()).any(|window| window == needle.as_slice())
}

pub fn field(value: &Parts, letter: char, width: usize, minutes: bool, twelve_hour: bool) -> String {
    match letter {
        'y' => {
            if width <= 2 {
                format!("{:02}", value.year.rem_euclid(100))
            } else {
                format!("{:04}", value.year)
            }
        }
        'd' => match width {
            1 => value.day.to_string(),
            2 => format!("{:02}", value.day),
            3 => weekday(value.weekday, true),
            _ => weekday(value.weekday, false),
        },
        'h' => {
            let hour = if twelve_hour {
                let hour = value.hour % 12;
                if hour == 0 {
                    12
                } else {
                    hour
                }
            } else {
                value.hour
            };
            if width >= 2 {
                format!("{hour:02}")
            } else {
                hour.to_string()
            }
        }
        's' => {
            if width >= 2 {
                format!("{:02}", value.second)
            } else {
                value.second.to_string()
            }
        }
        'm' if minutes => {
            if width >= 2 {
                format!("{:02}", value.minute)
            } else {
                value.minute.to_string()
            }
        }
        'm' => match width {
            1 => value.month.to_string(),
            2 => format!("{:02}", value.month),
            3 => month(value.month, true),
            _ => month(value.month, false),
        },
        _ => String::new(),
    }
}

pub fn month(month: u32, short: bool) -> String {
    const FULL: [&str; 12] = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ];
    let name = FULL[(month.clamp(1, 12) - 1) as usize];
    if short {
        name.chars().take(3).collect()
    } else {
        name.to_owned()
    }
}

pub fn weekday(day: Weekday, short: bool) -> String {
    const NAMES: [&str; 7] = [
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
        "Sunday",
    ];
    let name = NAMES[day.num_days_from_monday() as usize];
    if short {
        name.chars().take(3).collect()
    } else {
        name.to_owned()
    }
}

/// `aaa` and `aaaa`: the weekday in the field's language, measured from Excel
/// (2026-12) — `金`/`金曜日`, `周五`/`星期五`, `週五`/`星期五`, `금`/`금요일`,
/// `Fri`/`Friday`. Note that `ddd`/`dddd` are English in every language.
pub fn weekday_name(locale: crate::layout::ReaderLocale, full: bool, day: Weekday) -> &'static str {
    use crate::layout::ReaderLocale;
    const EN_SHORT: [&str; 7] = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
    const EN_FULL: [&str; 7] = [
        "Sunday",
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
    ];
    const JA_SHORT: [&str; 7] = ["日", "月", "火", "水", "木", "金", "土"];
    const JA_FULL: [&str; 7] = ["日曜日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日"];
    const ZH_CN_SHORT: [&str; 7] = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];
    const ZH_FULL: [&str; 7] = ["星期日", "星期一", "星期二", "星期三", "星期四", "星期五", "星期六"];
    const ZH_TW_SHORT: [&str; 7] = ["週日", "週一", "週二", "週三", "週四", "週五", "週六"];
    const KO_SHORT: [&str; 7] = ["일", "월", "화", "수", "목", "금", "토"];
    const KO_FULL: [&str; 7] = ["일요일", "월요일", "화요일", "수요일", "목요일", "금요일", "토요일"];
    let index = day.num_days_from_sunday() as usize;
    match (locale, full) {
        (ReaderLocale::SimplifiedChinese, false) => ZH_CN_SHORT[index],
        (ReaderLocale::SimplifiedChinese, true) => ZH_FULL[index],
        (ReaderLocale::TraditionalChinese, false) => ZH_TW_SHORT[index],
        (ReaderLocale::TraditionalChinese, true) => ZH_FULL[index],
        (ReaderLocale::Korean, false) => KO_SHORT[index],
        (ReaderLocale::Korean, true) => KO_FULL[index],
        (ReaderLocale::English, false) => EN_SHORT[index],
        (ReaderLocale::English, true) => EN_FULL[index],
        (ReaderLocale::Japanese, false) => JA_SHORT[index],
        (ReaderLocale::Japanese, true) => JA_FULL[index],
    }
}

// ---------------------------------------------------------------------------
// Number formats
// ---------------------------------------------------------------------------

/// A piece of a number format, in the order it is written.
#[derive(Clone, Debug)]
pub enum Token {
    Text(String),
    Digit(char),
    Dot,
    Comma,
    Slash,
    Percent,
    General,
    /// `*x`: repeat x across whatever room the cell has left.
    Fill(char),
    /// `E+00` or `E-0`: the sign to write, and how many exponent digits.
    Exponent {
        plus: bool,
        digits: usize,
    },
}
