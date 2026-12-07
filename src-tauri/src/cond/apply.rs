use super::*;

/// Pulls the values the rules' formulas refer to out of the sheet.
///
/// Only the columns a formula can reach are kept, so this costs the sheet's rows
/// times a handful of columns rather than a map of every cell in it.
pub fn values(xml: &str, columns: &HashSet<u32>, shared: &[String]) -> HashMap<(u32, u32), Value> {
    let mut out = HashMap::new();
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();

    let mut cell: Option<(u32, u32, Option<String>)> = None;
    let mut in_value = false;
    let mut in_inline = false;
    let mut in_phonetic = false;
    let mut cached = String::new();
    let mut inline = String::new();

    loop {
        buf.clear();
        let event = reader.read_event_into(&mut buf);
        let empty = matches!(event, Ok(Event::Empty(_)));
        match event {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    // A cell with no children holds nothing, and leaving it open
                    // would hand its neighbours' values to it.
                    b"c" if cell.is_none() && !empty => {
                        cell = attr(&element, b"r")
                            .and_then(|reference| parse_cell(&reference))
                            .map(|(row, col)| (row, col, attr(&element, b"t")));
                        cached.clear();
                        inline.clear();
                    }
                    b"is" if !empty => in_inline = true,
                    b"v" if cell.is_some() && !empty => in_value = true,
                    // A phonetic reading is written with the same `<t>` as the
                    // text itself and is no part of the cell's value.
                    b"rPh" if !empty => in_phonetic = true,
                    _ => {}
                }
            }
            Ok(Event::Text(text)) if cell.is_some() && (in_value || in_inline) && !in_phonetic => {
                if let Ok(text) = text.xml_content(XmlVersion::default()) {
                    if in_value {
                        cached.push_str(&text);
                    } else {
                        inline.push_str(&text);
                    }
                }
            }
            Ok(Event::GeneralRef(reference)) if cell.is_some() && (in_value || in_inline) && !in_phonetic => {
                if let Some(ch) = entity_text(&reference) {
                    if in_value {
                        cached.push(ch);
                    } else {
                        inline.push(ch);
                    }
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"is" => in_inline = false,
                b"rPh" => in_phonetic = false,
                b"v" => in_value = false,
                b"c" => {
                    if let Some((row, col, kind)) = cell.take() {
                        if columns.contains(&col) {
                            let text = match kind.as_deref() {
                                Some("inlineStr") => &inline,
                                _ => &cached,
                            };
                            if let Some(value) = cell_value(kind.as_deref(), text, shared) {
                                out.insert((row, col), value);
                            }
                        }
                    }
                    in_value = false;
                    in_inline = false;
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

pub fn cell_value(kind: Option<&str>, text: &str, shared: &[String]) -> Option<Value> {
    match kind {
        // A shared string is an index into the workbook's own table.
        Some("s") => {
            let index = text.trim().parse::<usize>().ok()?;
            Some(Value::Text(shared.get(index)?.clone()))
        }
        // The cached result of a formula returning text, and an inline string,
        // are both just the text.
        Some("str" | "inlineStr") => Some(Value::Text(text.to_owned())),
        Some("b") => Some(Value::Bool(text.trim() != "0" && !text.trim().is_empty())),
        // An error has no value to compare against.
        Some("e") => None,
        _ => {
            let text = text.trim();
            if text.is_empty() {
                return None;
            }
            Some(
                text.parse::<f64>()
                    .map(Value::Number)
                    .unwrap_or_else(|_| Value::Text(text.to_owned())),
            )
        }
    }
}

/// Folds a sheet's conditional formats into the styles of the cells they match.
///
/// Everything the rules could read is gathered in one pass of its own, over the
/// columns their formulas actually name — so a sheet with no rules, which is
/// most of them, costs a substring search and nothing else.
pub fn apply(xml: &str, cache: &Cache, layout: &mut SheetLayout) {
    if !xml.contains("conditionalFormatting") {
        return;
    }
    let patches = cache.patches();
    let palette = cache.palette();
    let mut rules = rules(xml, palette);
    attach_x14(&mut rules, xml, palette);
    if rules.is_empty() {
        return;
    }
    let mut columns = HashSet::new();
    for rule in &rules {
        rule.columns(&mut columns);
    }
    // A rule that names no cell — `MOD(ROW(),43)=4`, which is how a document
    // keeps a stripe every so many rows — needs nothing looked up, and the walk
    // that would look it up is the expensive half of this.
    let values = if columns.is_empty() {
        HashMap::new()
    } else {
        values(xml, &columns, cache.shared_strings())
    };
    fold(layout, patches, &rules, &values);
}

/// Folds every rule's patch onto the cells it matches.
pub fn fold(layout: &mut SheetLayout, patches: &[Patch], rules: &[Rule], values: &HashMap<(u32, u32), Value>) {
    let mut ordered: Vec<&Rule> = rules
        .iter()
        .filter(|rule| match rule.paint {
            Paint::Dxf(index) => index < patches.len(),
            _ => true,
        })
        .collect();
    ordered.sort_by_key(|rule| rule.priority);
    if ordered.is_empty() {
        return;
    }
    let today = Local::now().date_naive();

    // The multiset a duplicate or unique rule needs, built once for its whole
    // range rather than once per cell it asks about.
    let counts: Vec<Option<HashMap<ValueKey, usize>>> = ordered
        .iter()
        .map(|rule| match &rule.matcher {
            Matcher::Duplicate { .. } => Some(rule.value_counts(values, layout.rows, layout.cols)),
            _ => None,
        })
        .collect();
    // The numbers a colour scale or data bar measures against, likewise once
    // per rule.
    let numbers: Vec<Option<Vec<f64>>> = ordered
        .iter()
        .map(|rule| match &rule.matcher {
            // The rules that measure a cell against its whole range.
            Matcher::Top { .. } | Matcher::Average { .. } => Some(rule.numbers(values, layout.rows, layout.cols)),
            _ => match &rule.paint {
                Paint::ColorScale(_) | Paint::DataBar(_) | Paint::IconSet(_) => {
                    Some(rule.numbers(values, layout.rows, layout.cols))
                }
                _ => None,
            },
        })
        .collect();

    // Which rules reach which row, in the order they are to be looked at. Built
    // up first so that a rule over a range the sheet never reaches costs nothing.
    let mut spans: BTreeMap<u32, Vec<Span<'_>>> = BTreeMap::new();
    let mut budget = MAX_CONDITIONAL_CELLS;
    'rules: for (index, rule) in ordered.iter().enumerate() {
        for rect in &rule.ranges {
            let first_row = rect.row;
            let last_row = rect.row.saturating_add(rect.rows).min(layout.rows);
            let first_col = rect.col;
            let last_col = rect.col.saturating_add(rect.cols).min(layout.cols);
            if first_col >= last_col || first_row >= last_row {
                continue;
            }
            let width = (last_col - first_col) as usize;
            if budget < width {
                break 'rules;
            }
            for row in first_row..last_row {
                budget -= width;
                spans.entry(row).or_default().push(Span {
                    rule,
                    index,
                    anchor_row: rect.row,
                    anchor_col: rect.col,
                    first_col,
                    last_col,
                });
            }
        }
    }

    let mut ids: HashMap<CellStyle, u32> = layout
        .styles
        .iter()
        .enumerate()
        .map(|(index, style)| (style.clone(), index as u32))
        .collect();
    let mut rebuilt: Vec<(u32, Vec<[u32; 3]>)> = Vec::new();
    let mut bars: Vec<crate::layout::DataBarCell> = Vec::new();
    let mut icons: Vec<crate::layout::IconCell> = Vec::new();

    for (&row, spans) in &spans {
        // Every cell a rule fires on. Properties accumulate in priority order,
        // keeping the first rule to set each one: Excel lets a lower-priority
        // rule supply the property a higher-priority one leaves alone. A rule
        // that stops when it fires ends the matter for that cell.
        let mut fired: BTreeMap<u32, Patch> = BTreeMap::new();
        let mut barred: BTreeMap<u32, Bar> = BTreeMap::new();
        let mut marked: BTreeMap<u32, (String, u8)> = BTreeMap::new();
        let mut stopped: BTreeSet<u32> = BTreeSet::new();
        for span in spans {
            for col in span.first_col..span.last_col {
                if stopped.contains(&col) {
                    continue;
                }
                let context = Context {
                    row,
                    col,
                    anchor_row: span.anchor_row,
                    anchor_col: span.anchor_col,
                    values,
                    today,
                };
                let numbers = numbers[span.index].as_deref().unwrap_or(&[]);
                if !span
                    .rule
                    .matcher
                    .matches(&context, counts[span.index].as_ref(), numbers)
                {
                    continue;
                }
                match &span.rule.paint {
                    Paint::Dxf(index) => {
                        merge(fired.entry(col).or_default(), &patches[*index]);
                    }
                    Paint::ColorScale(scale) => {
                        if let Some(fill) = scale.color(&context, numbers) {
                            merge(
                                fired.entry(col).or_default(),
                                &Patch {
                                    fill: Some(fill),
                                    ..Default::default()
                                },
                            );
                        }
                    }
                    Paint::DataBar(bar) => {
                        // Only the first bar to reach a cell is drawn; the rules
                        // are already in priority order.
                        if !barred.contains_key(&col) {
                            if let Some(cell) = bar.cell(&context, numbers) {
                                barred.insert(col, cell);
                            }
                        }
                    }
                    Paint::IconSet(set) => {
                        // Likewise, only the first icon set to reach a cell.
                        if !marked.contains_key(&col) {
                            if let Some(level) = set.level(&context, numbers) {
                                marked.insert(col, (set.family.clone(), level));
                            }
                        }
                    }
                }
                if span.rule.stop_if_true {
                    stopped.insert(col);
                }
            }
        }
        for (&col, bar) in &barred {
            bars.push(crate::layout::DataBarCell {
                row,
                col,
                color: bar.color.clone(),
                from: bar.from,
                to: bar.to,
                negative: bar.negative,
                axis: bar.axis,
                axis_color: bar.axis_color.clone(),
            });
        }
        for (&col, (family, level)) in &marked {
            icons.push(crate::layout::IconCell {
                row,
                col,
                family: family.clone(),
                level: *level,
            });
        }
        if fired.is_empty() {
            continue;
        }

        // Each firing cell's final style, resolved before the row's own runs are
        // touched — `style_index` reads them.
        let mut styles: Vec<(u32, u32)> = Vec::with_capacity(fired.len());
        for (&col, patch) in &fired {
            let base = layout
                .style_index(row, col)
                .and_then(|index| layout.styles.get(index as usize))
                .cloned()
                .unwrap_or_default();
            let patched = patched(&base, patch);
            if patched.is_empty() {
                continue;
            }
            styles.push((col, intern(&mut layout.styles, &mut ids, patched)));
        }
        if styles.is_empty() {
            continue;
        }

        let existing = layout.cell_runs.remove(&row).unwrap_or_default();
        rebuilt.push((row, rebuild_row(&existing, &styles)));
    }

    for (row, runs) in rebuilt {
        layout.cell_runs.insert(row, runs);
    }
    layout.data_bars = bars;
    layout.icons = icons;
}

/// One rule's range, as it applies to a single row.
pub struct Span<'a> {
    pub rule: &'a Rule,
    /// Where the rule sits in the priority-ordered list, for its own precomputed
    /// range values.
    pub index: usize,
    pub anchor_row: u32,
    pub anchor_col: u32,
    pub first_col: u32,
    pub last_col: u32,
}

/// Adds whatever the next rule sets and the running patch does not.
pub fn merge(into: &mut Patch, next: &Patch) {
    if into.fill.is_none() {
        into.fill = next.fill.clone();
    }
    if into.color.is_none() {
        into.color = next.color.clone();
    }
    if into.bold.is_none() {
        into.bold = next.bold;
    }
    if into.border.is_none() {
        into.border = next.border.clone();
    } else if let (Some(into), Some(next)) = (into.border.as_mut(), next.border.as_ref()) {
        if into.top.is_none() {
            into.top = next.top.clone();
        }
        if into.right.is_none() {
            into.right = next.right.clone();
        }
        if into.bottom.is_none() {
            into.bottom = next.bottom.clone();
        }
        if into.left.is_none() {
            into.left = next.left.clone();
        }
    }
}

/// The cell's own style with the patch laid over it.
pub fn patched(base: &CellStyle, patch: &Patch) -> CellStyle {
    let mut style = base.clone();
    if let Some(fill) = patch.fill.clone() {
        style.fill = Some(fill);
    }
    if let Some(color) = patch.color.clone() {
        style.color = Some(color);
    }
    if let Some(bold) = patch.bold {
        style.bold = bold;
    }
    if let Some(patch) = patch.border.as_ref() {
        let border = style.border.get_or_insert_with(CellBorder::default);
        if patch.top.is_some() {
            border.top = patch.top.clone();
        }
        if patch.right.is_some() {
            border.right = patch.right.clone();
        }
        if patch.bottom.is_some() {
            border.bottom = patch.bottom.clone();
        }
        if patch.left.is_some() {
            border.left = patch.left.clone();
        }
    }
    style
}

/// Rewrites one row's runs so the cells a rule fired on carry its style.
///
/// Runs are split around the changed cells rather than expanded one entry per
/// column: a row can be sixteen thousand columns wide and a style covering all
/// of it is still a single run.
pub fn rebuild_row(existing: &[[u32; 3]], fired: &[(u32, u32)]) -> Vec<[u32; 3]> {
    let changed: BTreeMap<u32, u32> = fired.iter().copied().collect();
    let mut pieces: Vec<[u32; 3]> = Vec::with_capacity(existing.len() + changed.len());

    for run in existing {
        let (from, to, style) = (run[0], run[1], run[2]);
        let mut cursor = from;
        for (&col, &patched) in changed.range(from..=to) {
            if col > cursor {
                pieces.push([cursor, col - 1, style]);
            }
            pieces.push([col, col, patched]);
            cursor = col + 1;
        }
        if cursor <= to {
            pieces.push([cursor, to, style]);
        }
    }
    for &(col, patched) in fired {
        if !existing.iter().any(|run| col >= run[0] && col <= run[1]) {
            pieces.push([col, col, patched]);
        }
    }

    pieces.sort_unstable();
    let mut runs: Vec<[u32; 3]> = Vec::with_capacity(pieces.len());
    for piece in pieces {
        match runs.last_mut() {
            Some(last) if last[2] == piece[2] && last[1] + 1 >= piece[0] => {
                last[1] = last[1].max(piece[1]);
            }
            _ => runs.push(piece),
        }
    }
    runs
}

/// Where a formula is being evaluated: the cell itself, the corner its relative
/// references are measured from, and the sheet's values.
pub struct Context<'a> {
    pub row: u32,
    pub col: u32,
    pub anchor_row: u32,
    pub anchor_col: u32,
    pub values: &'a HashMap<(u32, u32), Value>,
    /// The local date the sheet is being viewed on; `timePeriod` measures
    /// against it.
    pub today: NaiveDate,
}

impl Context<'_> {
    /// The value of the cell the rule is being asked about.
    pub fn value(&self) -> Value {
        self.values.get(&(self.row, self.col)).cloned().unwrap_or(Value::Blank)
    }
}

/// The rule's own reading of a formula: the cell being asked about, the
/// top-left corner every relative reference counts from, and the values the
/// rules look at.
impl crate::formula::Context for Context<'_> {
    fn here(&self) -> (u32, u32) {
        (self.row, self.col)
    }
    fn anchor(&self) -> (u32, u32) {
        (self.anchor_row, self.anchor_col)
    }
    fn value_in(&self, sheet: Option<&str>, row: u32, col: u32) -> Value {
        // A rule is asked about one sheet and cannot reach another; a reference
        // that names one is as unreadable as a missing cell.
        if sheet.is_some() {
            return Value::Blank;
        }
        self.values.get(&(row, col)).cloned().unwrap_or(Value::Blank)
    }
    fn area_in(&self, _sheet: Option<&str>, _from: (u32, u32), _to: (u32, u32)) -> Vec<Value> {
        // Only the columns a rule can reach are fetched, and a rule spanning a
        // rectangle has none of them here.
        Vec::new()
    }
}

/// A value as a multiset key. Text compares without regard to case, which is
/// how Excel counts duplicates; a blank has no key at all, since it counts as
/// no value rather than as an empty one.
#[derive(PartialEq, Eq, Hash)]
pub enum ValueKey {
    Number(u64),
    Text(String),
    Bool(bool),
}

impl ValueKey {
    pub fn of(value: &Value) -> Option<ValueKey> {
        Some(match value {
            Value::Blank => return None,
            // `-0` and `0` are the same value to a rule.
            Value::Number(number) => ValueKey::Number(if *number == 0.0 {
                0f64.to_bits()
            } else {
                number.to_bits()
            }),
            Value::Text(text) => ValueKey::Text(text.to_uppercase()),
            Value::Bool(flag) => ValueKey::Bool(*flag),
            // A value that is not there has no key either, like a blank.
            Value::Error(_) => return None,
        })
    }
}

impl Matcher {
    /// Whether the rule fires for the cell `context` names. `duplicates` is the
    /// multiset of the rule's own range, built once per rule.
    pub fn matches(&self, context: &Context, duplicates: Option<&HashMap<ValueKey, usize>>, numbers: &[f64]) -> bool {
        match self {
            Matcher::Expression(formula) => formula.eval(context) == Some(Value::Bool(true)),
            Matcher::CellIs { op, first, second } => {
                let Some(first) = first.eval(context) else {
                    return false;
                };
                let value = context.value();
                let order = |other: &Value| compare(&value, other);
                match op {
                    CellOp::Equal => order(&first).is_some_and(|order| order.is_eq()),
                    // Excel's `<>` is true for values of different kinds, which is
                    // the same reading its own formula language gives it.
                    CellOp::NotEqual => !order(&first).is_some_and(|order| order.is_eq()),
                    CellOp::Greater => order(&first).is_some_and(|order| order.is_gt()),
                    CellOp::GreaterOrEqual => order(&first).is_some_and(|order| order.is_ge()),
                    CellOp::Less => order(&first).is_some_and(|order| order.is_lt()),
                    CellOp::LessOrEqual => order(&first).is_some_and(|order| order.is_le()),
                    CellOp::Between | CellOp::NotBetween => {
                        let Some(second) = second.as_ref().and_then(|second| second.eval(context)) else {
                            return false;
                        };
                        let inside = order(&first).is_some_and(|order| order.is_ge())
                            && compare(&value, &second).is_some_and(|order| order.is_le());
                        if *op == CellOp::Between {
                            inside
                        } else {
                            !inside
                        }
                    }
                }
            }
            Matcher::Text { test, needle } => {
                let Value::Text(value) = context.value() else {
                    return false;
                };
                let (value, needle) = (value.to_uppercase(), needle.to_uppercase());
                match test {
                    TextTest::Contains => value.contains(&needle),
                    TextTest::NotContains => !value.contains(&needle),
                    TextTest::Begins => value.starts_with(&needle),
                    TextTest::Ends => value.ends_with(&needle),
                }
            }
            Matcher::Duplicate { keep_duplicates } => {
                let value = context.value();
                let Some(key) = ValueKey::of(&value) else {
                    return false;
                };
                let count = duplicates.and_then(|counts| counts.get(&key)).copied().unwrap_or(0);
                if *keep_duplicates {
                    count > 1
                } else {
                    count == 1
                }
            }
            Matcher::Top { bottom, rank, percent } => {
                let Value::Number(value) = context.value() else {
                    return false;
                };
                let count = numbers.len();
                if count == 0 {
                    return false;
                }
                let take = if *percent {
                    ((count as f64 * *rank as f64 / 100.0).ceil() as usize).max(1)
                } else {
                    (*rank as usize).max(1)
                }
                .min(count);
                // Ties at the cut are all in, which is how Excel highlights a
                // rank whose boundary value repeats.
                if *bottom {
                    value <= numbers[take - 1]
                } else {
                    value >= numbers[count - take]
                }
            }
            Matcher::Average {
                above,
                equal,
                deviations,
            } => {
                let Value::Number(value) = context.value() else {
                    return false;
                };
                if numbers.is_empty() {
                    return false;
                }
                let count = numbers.len() as f64;
                let mean = numbers.iter().sum::<f64>() / count;
                let variance = numbers
                    .iter()
                    .map(|number| (number - mean) * (number - mean))
                    .sum::<f64>()
                    / count;
                let spread = *deviations as f64 * variance.sqrt();
                let threshold = if *above { mean + spread } else { mean - spread };
                if *above {
                    if *equal {
                        value >= threshold
                    } else {
                        value > threshold
                    }
                } else if *equal {
                    value <= threshold
                } else {
                    value < threshold
                }
            }
            Matcher::TimePeriod(period) => {
                let Value::Number(serial) = context.value() else {
                    return false;
                };
                // Excel compares the date part only; a General-format serial
                // fires just as a date-formatted cell does.
                date_of_serial(serial).is_some_and(|date| period.matches(date, context.today))
            }
            Matcher::Always => true,
        }
    }
}
