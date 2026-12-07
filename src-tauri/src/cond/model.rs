use super::*;

/// What a `dxf` changes about a cell. Every field is optional and a `None` one
/// leaves whatever the cell already had — that is what "differential" means, and
/// why these are merged onto a style rather than replacing it.
#[derive(Clone, Default, PartialEq, Debug)]
pub struct Patch {
    pub fill: Option<String>,
    pub color: Option<String>,
    pub bold: Option<bool>,
    pub border: Option<CellBorder>,
}

/// One conditional-format rule, reduced to what this viewer can act on.
pub struct Rule {
    /// Lower runs first, and wins a property that two rules both set.
    pub priority: u32,
    /// A rule that fires with this set is the last one looked at for that cell.
    pub stop_if_true: bool,
    /// What the rule paints, when it fires.
    pub paint: Paint,
    /// The cells the rule covers. Each range is its own anchor: a rule's formula
    /// is written relative to the top-left of the range it sits on.
    pub ranges: Vec<MergeRect>,
    pub matcher: Matcher,
    /// The `x14:id` a base rule names, which ties it to the extension block's
    /// settings (a data bar's axis and negative colour live there).
    pub x14_id: Option<String>,
}

/// What a firing rule puts on the cell. A `dxf` is the same for every cell it
/// covers; a colour scale and a data bar are computed from the cell's own value
/// against the values in the rule's range.
pub enum Paint {
    Dxf(usize),
    ColorScale(ColorScale),
    DataBar(DataBar),
    IconSet(IconSet),
}

/// A colour scale: two or three stops, each a position in the range and the
/// colour the cell takes there.
pub struct ColorScale {
    pub points: Vec<ScalePoint>,
    pub colors: Vec<String>,
}

/// A data bar: the bar's colour, and the two points its length runs between.
pub struct DataBar {
    pub color: String,
    /// What a bar below the axis is drawn in, when that differs.
    pub negative_color: Option<String>,
    pub points: [ScalePoint; 2],
    pub axis: Axis,
    pub axis_color: Option<String>,
}

/// Where zero sits across the cell, which is what decides the direction a
/// negative bar runs in.
#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Axis {
    /// No axis: bars scale from the left edge over the range.
    None,
    /// Zero at the middle of the cell.
    Middle,
    /// Zero where the range's own split puts it.
    Auto,
}

/// An icon set: a family of marks, one per level, drawn at the left of the
/// cell. The points are the levels' lower ends, the first being the floor.
pub struct IconSet {
    pub family: String,
    pub points: Vec<ScalePoint>,
    pub reverse: bool,
}

/// Where a stop sits. Excel writes the first and last as `min`/`max`, and a
/// middle stop as a `formula` — which for a fixed position is just the number.
#[derive(Clone, Debug)]
pub enum ScalePoint {
    Min,
    Max,
    Number(f64),
    Percent(f64),
    Percentile(f64),
}

/// What makes a rule fire for a cell.
///
/// The types that paint through a `dxf` are here, together with the drawing
/// types a cell's position decides. Icon sets are left out: their marks are
/// assets rather than a colour, and a rule this cannot read paints nothing
/// rather than something wrong.
pub enum Matcher {
    /// `expression`: the formula has to evaluate to TRUE.
    Expression(Formula),
    /// `cellIs`: the cell's own value against one or two operands. Excel writes
    /// the operands as `<formula>` too — usually a constant, sometimes a cell.
    CellIs {
        op: CellOp,
        first: Formula,
        second: Option<Formula>,
    },
    /// `containsText` and its relatives, against the cell's own text. Excel
    /// matches them without regard to case.
    Text { test: TextTest, needle: String },
    /// `duplicateValues` / `uniqueValues`: whether the value repeats among the
    /// rule's own ranges. Blanks never count either way.
    Duplicate { keep_duplicates: bool },
    /// `top10`: whether the cell's value is among the highest or lowest `rank`
    /// in the rule's range. `percent` makes `rank` a share of the count instead.
    Top { bottom: bool, rank: u32, percent: bool },
    /// `aboveAverage` and its below/equal variants, optionally shifted by a
    /// number of standard deviations.
    Average { above: bool, equal: bool, deviations: u32 },
    /// A colour scale or a data bar covers its whole range.
    Always,
    /// `timePeriod`: the cell's date falls inside one of Excel's named windows,
    /// measured against the current date.
    TimePeriod(TimePeriod),
}

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum CellOp {
    Equal,
    NotEqual,
    Greater,
    GreaterOrEqual,
    Less,
    LessOrEqual,
    Between,
    NotBetween,
}

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum TextTest {
    Contains,
    NotContains,
    Begins,
    Ends,
}

pub fn cell_op(name: &str) -> Option<CellOp> {
    Some(match name {
        "equal" => CellOp::Equal,
        "notEqual" => CellOp::NotEqual,
        "greaterThan" => CellOp::Greater,
        "greaterThanOrEqual" => CellOp::GreaterOrEqual,
        "lessThan" => CellOp::Less,
        "lessThanOrEqual" => CellOp::LessOrEqual,
        "between" => CellOp::Between,
        "notBetween" => CellOp::NotBetween,
        _ => return None,
    })
}

/// The named date windows a `timePeriod` rule tests.
#[derive(Clone, Copy, PartialEq, Debug)]
pub enum TimePeriod {
    Yesterday,
    Today,
    Tomorrow,
    Last7Days,
    LastWeek,
    ThisWeek,
    NextWeek,
    LastMonth,
    ThisMonth,
    NextMonth,
}

impl TimePeriod {
    pub fn parse(value: &str) -> Option<Self> {
        Some(match value {
            "yesterday" => Self::Yesterday,
            "today" => Self::Today,
            "tomorrow" => Self::Tomorrow,
            "last7Days" => Self::Last7Days,
            "lastWeek" => Self::LastWeek,
            "thisWeek" => Self::ThisWeek,
            "nextWeek" => Self::NextWeek,
            "lastMonth" => Self::LastMonth,
            "thisMonth" => Self::ThisMonth,
            "nextMonth" => Self::NextMonth,
            _ => return None,
        })
    }

    /// Measured against Excel (2026-10-22): it compares the value's **date
    /// part** — a time of day does not matter, and neither does the cell's
    /// number format — and its weeks run Sunday to Saturday.
    pub fn matches(self, date: NaiveDate, today: NaiveDate) -> bool {
        let week = |start: NaiveDate| date >= start && date < start + Duration::days(7);
        let this_week = today - Duration::days(today.weekday().num_days_from_sunday() as i64);
        let first_of_month = NaiveDate::from_ymd_opt(today.year(), today.month(), 1).unwrap();
        let before = first_of_month - Duration::days(1);
        let last_month = NaiveDate::from_ymd_opt(before.year(), before.month(), 1).unwrap();
        let after = first_of_month + Duration::days(32);
        let next_month = NaiveDate::from_ymd_opt(after.year(), after.month(), 1).unwrap();
        let month = |first: NaiveDate| date.year() == first.year() && date.month() == first.month();
        match self {
            Self::Yesterday => date == today - Duration::days(1),
            Self::Today => date == today,
            Self::Tomorrow => date == today + Duration::days(1),
            // "Last 7 Days" includes today and the six before it.
            Self::Last7Days => date >= today - Duration::days(6) && date <= today,
            Self::LastWeek => week(this_week - Duration::days(7)),
            Self::ThisWeek => week(this_week),
            Self::NextWeek => week(this_week + Duration::days(7)),
            Self::LastMonth => month(last_month),
            Self::ThisMonth => month(first_of_month),
            Self::NextMonth => month(next_month),
        }
    }
}

/// An Excel date serial as a calendar date. Serial 60 is the 1900 leap-year
/// bug's nonexistent 29 February and is rejected; the 1904 system is not
/// handled.
pub fn date_of_serial(serial: f64) -> Option<NaiveDate> {
    if !serial.is_finite() {
        return None;
    }
    let serial = serial.floor();
    if serial < 1.0 || serial == 60.0 {
        return None;
    }
    let days = if serial < 61.0 {
        serial - 25568.0
    } else {
        serial - 25569.0
    };
    NaiveDate::from_ymd_opt(1970, 1, 1)?.checked_add_signed(Duration::days(days as i64))
}

impl Rule {
    /// Every column the rule can read, so the value pass knows which ones to
    /// keep. A formula's relative reference reaches a column for every cell of
    /// its range, which is the range's own width either side of where it is
    /// written; a rule that compares the cell's own value needs the range's
    /// columns as well.
    pub fn columns(&self, out: &mut HashSet<u32>) {
        match &self.matcher {
            Matcher::Expression(formula) => {
                for rect in &self.ranges {
                    formula.columns(rect.cols.max(1), out);
                }
            }
            Matcher::CellIs { first, second, .. } => {
                for rect in &self.ranges {
                    first.columns(rect.cols.max(1), out);
                    if let Some(second) = second {
                        second.columns(rect.cols.max(1), out);
                    }
                }
                self.range_columns(out);
            }
            Matcher::Text { .. }
            | Matcher::Duplicate { .. }
            | Matcher::Top { .. }
            | Matcher::Average { .. }
            | Matcher::TimePeriod(_)
            | Matcher::Always => self.range_columns(out),
        }
    }

    /// The columns its own ranges cover.
    pub fn range_columns(&self, out: &mut HashSet<u32>) {
        for rect in &self.ranges {
            for col in rect.col..rect.col.saturating_add(rect.cols) {
                out.insert(col);
            }
        }
    }

    /// How often each value appears across the rule's own ranges, for the
    /// duplicate and unique rules. Blank cells are left out: Excel counts
    /// neither, and an empty cell is in neither set.
    pub fn value_counts(&self, values: &HashMap<(u32, u32), Value>, rows: u32, cols: u32) -> HashMap<ValueKey, usize> {
        let mut out: HashMap<ValueKey, usize> = HashMap::new();
        for rect in &self.ranges {
            let end_row = rect.row.saturating_add(rect.rows).min(rows);
            let end_col = rect.col.saturating_add(rect.cols).min(cols);
            for row in rect.row..end_row {
                for col in rect.col..end_col {
                    let Some(value) = values.get(&(row, col)) else {
                        continue;
                    };
                    if let Some(key) = ValueKey::of(value) {
                        *out.entry(key).or_default() += 1;
                    }
                }
            }
        }
        out
    }

    /// The numbers in the rule's own ranges, ascending. A colour scale and a
    /// data bar both measure a cell against this: the ends of the range, a
    /// percentile of it, or a fixed position in it.
    pub fn numbers(&self, values: &HashMap<(u32, u32), Value>, rows: u32, cols: u32) -> Vec<f64> {
        let mut out = Vec::new();
        for rect in &self.ranges {
            let end_row = rect.row.saturating_add(rect.rows).min(rows);
            let end_col = rect.col.saturating_add(rect.cols).min(cols);
            for row in rect.row..end_row {
                for col in rect.col..end_col {
                    if let Some(Value::Number(number)) = values.get(&(row, col)) {
                        out.push(*number);
                    }
                }
            }
        }
        out.sort_by(|a, b| a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal));
        out
    }
}

impl ColorScale {
    /// The colour a value takes on this scale. A value outside the stops takes
    /// the end colour, which is what Excel does with a clipped scale.
    pub fn color(&self, context: &Context, numbers: &[f64]) -> Option<String> {
        let stops: Vec<f64> = self
            .points
            .iter()
            .map(|point| point.value(numbers))
            .collect::<Option<Vec<f64>>>()?;
        let value = number(&context.value())?;
        for index in 1..stops.len() {
            if value <= stops[index] || index == stops.len() - 1 {
                let span = stops[index] - stops[index - 1];
                let t = if span == 0.0 {
                    0.0
                } else {
                    ((value - stops[index - 1]) / span).clamp(0.0, 1.0)
                };
                return Some(mix(&self.colors[index - 1], &self.colors[index], t));
            }
        }
        self.colors.first().cloned()
    }
}

/// One cell's bar, measured across the cell. `from` is where the bar starts
/// and `to` where it ends, both as shares of the cell's width.
pub struct Bar {
    pub from: f64,
    pub to: f64,
    pub negative: bool,
    pub color: String,
    pub axis: Option<f64>,
    pub axis_color: Option<String>,
}

impl DataBar {
    /// The bar a value draws, or None when the value is not a number or the
    /// range has no width.
    ///
    /// Excel's own geometry: with no axis the bars scale from the left edge
    /// over the whole range; with an axis, a positive value runs right from it
    /// and a negative one runs left, each side scaled to its own extreme. The
    /// automatic axis sits where the range's two sides meet —
    /// `-min / (max - min)` — and the middle one at half the cell.
    pub fn cell(&self, context: &Context, numbers: &[f64]) -> Option<Bar> {
        let min = self.points[0].value(numbers)?;
        let max = self.points[1].value(numbers)?;
        if max <= min {
            return None;
        }
        let value = number(&context.value())?;
        let axis = match self.axis {
            Axis::None => 0.0,
            Axis::Middle => 0.5,
            Axis::Auto => {
                if min < 0.0 && max > 0.0 {
                    -min / (max - min)
                } else {
                    0.0
                }
            }
        };
        let (from, to, negative) = if self.axis == Axis::None || min >= 0.0 {
            (0.0, ((value - min) / (max - min)).clamp(0.0, 1.0), false)
        } else if value >= 0.0 {
            (axis, axis + (value / max) * (1.0 - axis), false)
        } else {
            (axis - (-value / -min) * axis, axis, true)
        };
        let color = if negative {
            // `negativeBarColorSameAsPositive="0"` with no `negativeFillColor`
            // draws the bar black — measured off `CopyPicture` of
            // `cond-negdefault.xlsx`, whose negative bar fades from #D8D8D8 to
            // #000000 at the axis. Falling back to the positive colour, as this
            // used to, painted a blue bar on the wrong side.
            self.negative_color.clone().unwrap_or_else(|| "#000000".to_owned())
        } else {
            self.color.clone()
        };
        Some(Bar {
            from,
            to,
            negative,
            color,
            axis: (self.axis != Axis::None && min < 0.0 && max > 0.0).then_some(axis),
            axis_color: self.axis_color.clone(),
        })
    }
}

impl IconSet {
    /// Which of the family's marks a value takes. A value below the floor still
    /// takes the lowest mark, and `reverse` flips the family end for end.
    pub fn level(&self, context: &Context, numbers: &[f64]) -> Option<u8> {
        let value = number(&context.value())?;
        let mut level = 0;
        for (index, point) in self.points.iter().enumerate() {
            if value >= point.value(numbers)? {
                level = index;
            }
        }
        let level = level.min(self.points.len() - 1);
        let level = if self.reverse {
            self.points.len() - 1 - level
        } else {
            level
        };
        Some(level as u8)
    }
}

impl ScalePoint {
    pub fn value(&self, numbers: &[f64]) -> Option<f64> {
        match self {
            ScalePoint::Min => numbers.first().copied(),
            ScalePoint::Max => numbers.last().copied(),
            ScalePoint::Number(value) => Some(*value),
            ScalePoint::Percent(percent) => {
                let (min, max) = (numbers.first()?, numbers.last()?);
                Some(min + (max - min) * percent / 100.0)
            }
            // The nearest value at or above the percentile — Excel's own reading
            // of a percentile stop, measured against a colour scale: with ten
            // values the 50th lands on the fifth.
            ScalePoint::Percentile(percent) => {
                let count = numbers.len();
                if count == 0 {
                    return None;
                }
                let rank = (percent / 100.0 * count as f64).ceil() as usize;
                let index = rank.saturating_sub(1).min(count - 1);
                numbers.get(index).copied()
            }
        }
    }
}

/// Interpolates two `#RRGGBB` colours channel by channel, which is how Excel
/// moves between a scale's stops.
pub fn mix(from: &str, to: &str, t: f64) -> String {
    let channel = |hex: &str, range: std::ops::Range<usize>| -> f64 {
        if hex.len() != 7 {
            return 0.0;
        }
        u8::from_str_radix(&hex[range], 16).unwrap_or(0) as f64
    };
    let blend = |range: std::ops::Range<usize>| -> u8 {
        let a = channel(from, range.clone());
        let b = channel(to, range);
        (a + (b - a) * t).round().clamp(0.0, 255.0) as u8
    };
    format!("#{:02X}{:02X}{:02X}", blend(1..3), blend(3..5), blend(5..7))
}
