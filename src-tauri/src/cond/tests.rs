use super::*;

#[test]
fn time_periods_match_excels_windows() {
    // 2026-10-22 is a Thursday; Excel's weeks run Sunday to Saturday.
    let today = NaiveDate::from_ymd_opt(2026, 10, 22).unwrap();
    let date = |month, day| NaiveDate::from_ymd_opt(2026, month, day).unwrap();

    assert!(TimePeriod::Yesterday.matches(date(10, 21), today));
    assert!(TimePeriod::Today.matches(date(10, 22), today));
    assert!(TimePeriod::Tomorrow.matches(date(10, 23), today));

    assert!(TimePeriod::Last7Days.matches(date(10, 16), today));
    assert!(!TimePeriod::Last7Days.matches(date(10, 15), today));

    assert!(TimePeriod::ThisWeek.matches(date(10, 18), today));
    assert!(TimePeriod::ThisWeek.matches(date(10, 24), today));
    assert!(!TimePeriod::ThisWeek.matches(date(10, 25), today));
    assert!(TimePeriod::LastWeek.matches(date(10, 11), today));
    assert!(TimePeriod::LastWeek.matches(date(10, 17), today));
    assert!(!TimePeriod::LastWeek.matches(date(10, 18), today));
    assert!(TimePeriod::NextWeek.matches(date(10, 25), today));
    assert!(TimePeriod::NextWeek.matches(date(10, 31), today));

    assert!(TimePeriod::LastMonth.matches(date(9, 1), today));
    assert!(TimePeriod::LastMonth.matches(date(9, 30), today));
    assert!(!TimePeriod::LastMonth.matches(date(10, 1), today));
    assert!(TimePeriod::ThisMonth.matches(date(10, 1), today));
    assert!(TimePeriod::ThisMonth.matches(date(10, 31), today));
    assert!(TimePeriod::NextMonth.matches(date(11, 1), today));
    assert!(TimePeriod::NextMonth.matches(date(11, 30), today));
}

#[test]
fn excel_serials_keep_the_date_part() {
    let today = NaiveDate::from_ymd_opt(2026, 10, 22).unwrap();
    assert_eq!(date_of_serial(46317.0), Some(today));
    assert_eq!(date_of_serial(46317.752), Some(today));
    assert_eq!(date_of_serial(60.0), None);
    assert_eq!(date_of_serial(0.0), None);
}

#[test]
fn time_period_rule_is_read() {
    let xml = r#"<worksheet><conditionalFormatting sqref="A1:A3"><cfRule type="timePeriod" timePeriod="thisWeek" dxfId="0" priority="1"/></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 1);
    assert!(matches!(rules[0].matcher, Matcher::TimePeriod(TimePeriod::ThisWeek)));
}

fn patch() -> Patch {
    Patch {
        fill: Some("#BFBFBF".to_owned()),
        ..Default::default()
    }
}

/// Evaluates a formula with the range's corner on the cell itself, which is
/// all a formula without references needs.
fn eval(formula: &str, row: u32, col: u32, cells: &[((u32, u32), Value)]) -> Option<Value> {
    eval_at(formula, row, col, 0, 0, cells)
}

fn eval_at(
    formula: &str,
    row: u32,
    col: u32,
    anchor_row: u32,
    anchor_col: u32,
    cells: &[((u32, u32), Value)],
) -> Option<Value> {
    let values: HashMap<(u32, u32), Value> = cells.iter().cloned().collect();
    let context = Context {
        row,
        col,
        anchor_row,
        anchor_col,
        values: &values,
        today: NaiveDate::from_ymd_opt(2026, 10, 22).unwrap(),
    };
    Formula::parse(formula)?.eval(&context)
}

fn text(value: &str) -> Value {
    Value::Text(value.to_owned())
}

/// Whether a rule fires for one cell, with the range's values laid out as a
/// small sheet would.
fn fires(rule: &Rule, row: u32, col: u32, cells: &[((u32, u32), Value)]) -> bool {
    fires_with(rule, row, col, cells, &[])
}

fn fires_with(rule: &Rule, row: u32, col: u32, cells: &[((u32, u32), Value)], numbers: &[f64]) -> bool {
    let values: HashMap<(u32, u32), Value> = cells.iter().cloned().collect();
    let context = Context {
        row,
        col,
        anchor_row: 0,
        anchor_col: 0,
        values: &values,
        today: NaiveDate::from_ymd_opt(2026, 10, 22).unwrap(),
    };
    let counts = match &rule.matcher {
        Matcher::Duplicate { .. } => Some(rule.value_counts(&values, 8, 8)),
        _ => None,
    };
    rule.matcher.matches(&context, counts.as_ref(), numbers)
}

/// The rule this whole feature was written for: a row greyed out because its
/// judgement column says the row is out of scope. `B8:N161`, so the corner a
/// relative reference is measured from is B8.
fn judgement_row(row: u32, cells: &[((u32, u32), Value)]) -> Option<Value> {
    eval_at(r#"OR(AND($G8="対象外",$H8<>"対象"),$H8="対象外")"#, row, 1, 7, 1, cells)
}

#[test]
fn reads_a_differential_fill() {
    // The first is how the review checklists write it: a `bgColor` with the
    // pattern type left out, which Excel still paints solid. The second is
    // the shape Excel itself writes for a named style.
    let xml = r#"<styleSheet><dxfs count="3">
            <dxf><fill><patternFill><bgColor theme="0" tint="-0.249946592608417"/></patternFill></fill></dxf>
            <dxf><font><color rgb="FF9C0006"/><b/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
            <dxf><fill><patternFill patternType="none"><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
        </dxfs></styleSheet>"#;

    let patches = dxfs(xml, Palette::EMPTY);
    assert_eq!(patches.len(), 3);
    // White darkened by a quarter, which is the grey Excel paints — and the
    // same number its object model reported for these cells. An empty theme
    // still lands on white, since that is what slot 0 means.
    assert_eq!(patches[0].fill.as_deref(), Some("#BFBFBF"));
    assert_eq!(patches[1].fill.as_deref(), Some("#FFC7CE"));
    assert_eq!(patches[1].color.as_deref(), Some("#9C0006"));
    assert_eq!(patches[1].bold, Some(true));
    // An explicit "no pattern" paints nothing at all.
    assert_eq!(patches[2].fill, None);
}

#[test]
fn reads_a_differential_border() {
    let xml = r#"<styleSheet><dxfs count="1"><dxf><border><top style="thin"><color indexed="64"/></top></border></dxf></dxfs></styleSheet>"#;
    let patches = dxfs(xml, Palette::EMPTY);
    let border = patches[0].border.as_ref().expect("a border");
    assert_eq!(border.top.as_ref().map(|edge| edge.line), Some("solid"));
    assert_eq!(
        border.top.as_ref().and_then(|edge| edge.color.as_deref()),
        Some("#000000")
    );
    assert!(border.bottom.is_none());
}

#[test]
fn reads_an_expression_rule() {
    let xml = r#"<worksheet><conditionalFormatting sqref="B8:N161"><cfRule type="expression" dxfId="0" priority="5" stopIfTrue="1"><formula>OR(AND($G8="対象外",$H8&lt;&gt;"対象"),$H8="対象外")</formula></cfRule></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 1);
    let rule = &rules[0];
    assert!(matches!(rule.paint, Paint::Dxf(0)));
    assert_eq!(rule.priority, 5);
    assert!(rule.stop_if_true);
    assert_eq!(rule.ranges.len(), 1);
    let range = &rule.ranges[0];
    assert_eq!((range.row, range.col, range.rows, range.cols), (7, 1, 154, 13));
    // `G` and `H`, which is what the value pass has to go and find.
    let mut columns = HashSet::new();
    rule.columns(&mut columns);
    assert_eq!(columns, HashSet::from([6, 7]));
}

#[test]
fn reads_a_cell_is_rule_and_compares_the_cell() {
    let xml = r#"<worksheet><conditionalFormatting sqref="B2:B9"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThanOrEqual"><formula>50</formula></cfRule></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 1);
    let rule = &rules[0];
    // B, the column the rule has to read to know the cell's own value.
    let mut columns = HashSet::new();
    rule.columns(&mut columns);
    assert_eq!(columns, HashSet::from([1]));
    assert!(fires(rule, 1, 1, &[((1, 1), Value::Number(60.0))]));
    assert!(fires(rule, 1, 1, &[((1, 1), Value::Number(50.0))]));
    assert!(!fires(rule, 1, 1, &[((1, 1), Value::Number(40.0))]));
    // An empty cell counts as zero, which is below the bound.
    assert!(!fires(rule, 1, 1, &[]));
}

#[test]
fn a_cell_is_rule_can_ask_for_a_between() {
    let xml = r#"<worksheet><conditionalFormatting sqref="A1:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula>10</formula><formula>20</formula></cfRule></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 1);
    assert!(fires(&rules[0], 0, 0, &[((0, 0), Value::Number(15.0))]));
    assert!(!fires(&rules[0], 0, 0, &[((0, 0), Value::Number(25.0))]));
}

/// Excel writes a `<formula>` for its text tests too, but the `text`
/// attribute says the same thing more directly, and the test is the one the
/// grid can evaluate without a whole formula language.
#[test]
fn reads_the_text_rules() {
    let xml = r#"<worksheet>
            <conditionalFormatting sqref="A1:A9"><cfRule type="containsText" dxfId="0" priority="1" operator="containsText" text="abc"><formula>NOT(ISERROR(SEARCH("abc",A1)))</formula></cfRule></conditionalFormatting>
            <conditionalFormatting sqref="B1:B9"><cfRule type="beginsWith" dxfId="0" priority="2" operator="beginsWith" text="x"><formula>LEFT(B1,1)="x"</formula></cfRule></conditionalFormatting>
            <conditionalFormatting sqref="C1:C9"><cfRule type="endsWith" dxfId="0" priority="3" operator="endsWith" text="z"><formula>RIGHT(C1,1)="z"</formula></cfRule></conditionalFormatting>
            <conditionalFormatting sqref="D1:D9"><cfRule type="notContainsText" dxfId="0" priority="4" operator="notContainsText" text="q"><formula>ISERROR(SEARCH("q",D1))</formula></cfRule></conditionalFormatting>
        </worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 4);
    // Excel's text tests ignore case.
    assert!(fires(&rules[0], 0, 0, &[((0, 0), text("xABCx"))]));
    assert!(!fires(&rules[0], 0, 0, &[((0, 0), text("xyz"))]));
    assert!(!fires(&rules[0], 0, 0, &[((0, 0), Value::Number(1.0))]));
    assert!(fires(&rules[1], 0, 1, &[((0, 1), text("Xylophone"))]));
    assert!(fires(&rules[2], 0, 2, &[((0, 2), text("fizz"))]));
    assert!(fires(&rules[3], 0, 3, &[((0, 3), text("abc"))]));
    assert!(!fires(&rules[3], 0, 3, &[((0, 3), text("aqb"))]));
}

#[test]
fn reads_the_duplicate_and_unique_rules() {
    let xml = r#"<worksheet>
            <conditionalFormatting sqref="A1:A5"><cfRule type="duplicateValues" dxfId="0" priority="1"/></conditionalFormatting>
            <conditionalFormatting sqref="A1:A5"><cfRule type="uniqueValues" dxfId="0" priority="2"/></conditionalFormatting>
        </worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 2, "a rule with no children is complete on its own");
    let cells = [
        ((0, 0), Value::Number(1.0)),
        ((1, 0), Value::Number(2.0)),
        ((2, 0), text("b")),
        ((3, 0), Value::Number(2.0)),
        ((4, 0), text("B")),
    ];
    // 1 is unique, 2 repeats, and "b"/"B" repeat regardless of case.
    assert!(!fires(&rules[0], 0, 0, &cells));
    assert!(fires(&rules[0], 1, 0, &cells));
    assert!(fires(&rules[0], 2, 0, &cells));
    assert!(fires(&rules[0], 4, 0, &cells));
    // The blank A6 is in neither set.
    assert!(!fires(&rules[0], 5, 0, &cells));
    assert!(fires(&rules[1], 0, 0, &cells));
    assert!(!fires(&rules[1], 1, 0, &cells));
    assert!(!fires(&rules[1], 5, 0, &cells));
}

#[test]
fn reads_a_colour_scale_and_mixes_between_its_stops() {
    let xml = r#"<worksheet><conditionalFormatting sqref="B2:B11"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF0000FF"/><color rgb="FFFF0000"/></colorScale></cfRule></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 1);
    let Paint::ColorScale(scale) = &rules[0].paint else {
        panic!("a colour scale");
    };
    let numbers = [10.0, 20.0, 30.0, 100.0];
    let color = |value: f64| {
        let values = HashMap::from([((0u32, 0u32), Value::Number(value))]);
        let context = Context {
            row: 0,
            col: 0,
            anchor_row: 0,
            anchor_col: 0,
            values: &values,
            today: NaiveDate::from_ymd_opt(2026, 10, 22).unwrap(),
        };
        scale.color(&context, &numbers)
    };
    assert_eq!(color(10.0).as_deref(), Some("#0000FF"));
    assert_eq!(color(100.0).as_deref(), Some("#FF0000"));
    assert_eq!(color(55.0).as_deref(), Some("#800080"));
    // Outside the stops the end colour stands, as Excel's clipped scale does.
    assert_eq!(color(0.0).as_deref(), Some("#0000FF"));
}

#[test]
fn reads_a_data_bar_and_measures_the_cell() {
    let xml = r#"<worksheet><conditionalFormatting sqref="D2:D11"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF0000FF"/></dataBar></cfRule></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 1);
    let Paint::DataBar(bar) = &rules[0].paint else {
        panic!("a data bar");
    };
    assert_eq!(bar.color, "#0000FF");
    let numbers = [10.0, 100.0];
    let ends = |value: f64| {
        let values = HashMap::from([((0u32, 0u32), Value::Number(value))]);
        let context = Context {
            row: 0,
            col: 0,
            anchor_row: 0,
            anchor_col: 0,
            values: &values,
            today: NaiveDate::from_ymd_opt(2026, 10, 22).unwrap(),
        };
        bar.cell(&context, &numbers).map(|bar| (bar.from, bar.to))
    };
    assert_eq!(ends(10.0), Some((0.0, 0.0)));
    assert_eq!(ends(55.0), Some((0.0, 0.5)));
    assert_eq!(ends(100.0), Some((0.0, 1.0)));
    // A value below the range is clamped, not drawn backwards.
    assert_eq!(ends(5.0), Some((0.0, 0.0)));
    assert_eq!(ends(150.0), Some((0.0, 1.0)));
}

/// With an axis, a negative value runs left of it and a positive one right,
/// each side scaled to its own extreme; the automatic axis sits where the
/// range's two sides meet.
#[test]
fn a_data_bar_with_an_axis_runs_both_ways() {
    let numbers = [-20.0, 0.0, 50.0, 100.0];
    let bar = DataBar {
        color: "#0000FF".to_owned(),
        negative_color: None,
        points: [ScalePoint::Min, ScalePoint::Max],
        axis: Axis::Auto,
        axis_color: None,
    };
    let cell = |value: f64| {
        let values = HashMap::from([((0u32, 0u32), Value::Number(value))]);
        let context = Context {
            row: 0,
            col: 0,
            anchor_row: 0,
            anchor_col: 0,
            values: &values,
            today: NaiveDate::from_ymd_opt(2026, 10, 22).unwrap(),
        };
        bar.cell(&context, &numbers)
    };
    // The axis is at 20/120 of the cell.
    let axis = 20.0 / 120.0;
    let low = cell(-20.0).expect("a bar");
    assert!(low.negative);
    assert!((low.from - 0.0).abs() < 1e-9);
    assert!((low.to - axis).abs() < 1e-9);
    let high = cell(100.0).expect("a bar");
    assert!(!high.negative);
    assert!((high.from - axis).abs() < 1e-9);
    assert!((high.to - 1.0).abs() < 1e-9);
    // Zero draws no length but still marks the axis.
    let zero = cell(0.0).expect("a bar");
    assert!((zero.from - axis).abs() < 1e-9);
    assert!((zero.to - axis).abs() < 1e-9);
    assert_eq!(zero.axis, Some(axis));
}

#[test]
fn reads_the_top_rank_rules() {
    let xml = r#"<worksheet>
            <conditionalFormatting sqref="A1:A10"><cfRule type="top10" dxfId="0" priority="1" rank="3"/></conditionalFormatting>
            <conditionalFormatting sqref="B1:B10"><cfRule type="top10" dxfId="0" priority="2" rank="2" bottom="1"/></conditionalFormatting>
            <conditionalFormatting sqref="C1:C10"><cfRule type="top10" dxfId="0" priority="3" rank="20" percent="1"/></conditionalFormatting>
        </worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 3);
    let numbers: Vec<f64> = (1..=10).map(|n| n as f64 * 10.0).collect();
    let top3 = |value: f64| fires_with(&rules[0], 0, 0, &[((0, 0), Value::Number(value))], &numbers);
    assert!(top3(100.0));
    assert!(top3(80.0));
    assert!(!top3(70.0));
    assert!(fires_with(&rules[1], 0, 1, &[((0, 1), Value::Number(20.0))], &numbers));
    assert!(!fires_with(&rules[1], 0, 1, &[((0, 1), Value::Number(30.0))], &numbers));
    // Twenty per cent of ten values is the top two.
    assert!(fires_with(&rules[2], 0, 2, &[((0, 2), Value::Number(90.0))], &numbers));
    assert!(!fires_with(&rules[2], 0, 2, &[((0, 2), Value::Number(80.0))], &numbers));
}

#[test]
fn reads_the_average_rules() {
    let xml = r#"<worksheet>
            <conditionalFormatting sqref="A1:A10"><cfRule type="aboveAverage" dxfId="0" priority="1"/></conditionalFormatting>
            <conditionalFormatting sqref="B1:B10"><cfRule type="aboveAverage" dxfId="0" priority="2" aboveAverage="0" equalAverage="1"/></conditionalFormatting>
        </worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 2);
    // 10 through 100: the mean is 55.
    let numbers: Vec<f64> = (1..=10).map(|n| n as f64 * 10.0).collect();
    let above = |value: f64| fires_with(&rules[0], 0, 0, &[((0, 0), Value::Number(value))], &numbers);
    assert!(above(60.0));
    // Strictly above, unless `equalAverage` says otherwise.
    assert!(!above(55.0));
    assert!(fires_with(&rules[1], 0, 1, &[((0, 1), Value::Number(55.0))], &numbers));
    assert!(!fires_with(&rules[1], 0, 1, &[((0, 1), Value::Number(60.0))], &numbers));
}

#[test]
fn reads_an_icon_set_and_picks_a_level() {
    let xml = r#"<worksheet>
            <conditionalFormatting sqref="A2:A11"><cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>
            <conditionalFormatting sqref="B2:B11"><cfRule type="iconSet" priority="2"><iconSet iconSet="3TrafficLights1" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>
        </worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules.len(), 2);
    let Paint::IconSet(set) = &rules[0].paint else {
        panic!("an icon set");
    };
    assert_eq!(set.family, "3Arrows");
    let numbers = [10.0, 100.0];
    let level = |rule: &Rule, value: f64| {
        let Paint::IconSet(set) = &rule.paint else {
            panic!("an icon set");
        };
        let values = HashMap::from([((0u32, 0u32), Value::Number(value))]);
        let context = Context {
            row: 0,
            col: 0,
            anchor_row: 0,
            anchor_col: 0,
            values: &values,
            today: NaiveDate::from_ymd_opt(2026, 10, 22).unwrap(),
        };
        set.level(&context, &numbers)
    };
    assert_eq!(level(&rules[0], 10.0), Some(0));
    assert_eq!(level(&rules[0], 50.0), Some(1));
    assert_eq!(level(&rules[0], 100.0), Some(2));
    // The reversed family counts from the other end.
    assert_eq!(level(&rules[1], 100.0), Some(0));
    assert_eq!(level(&rules[1], 10.0), Some(2));
}

#[test]
fn keeps_several_ranges_on_one_rule() {
    let xml = r#"<worksheet><conditionalFormatting sqref="A1:A5 C1:C5"><cfRule type="expression" dxfId="2" priority="1"><formula>$A1&gt;0</formula></cfRule></conditionalFormatting></worksheet>"#;
    let rules = rules(xml, Palette::EMPTY);
    assert_eq!(rules[0].ranges.len(), 2);
    assert_eq!(rules[0].ranges[1].col, 2);
}

/// A rule this cannot evaluate must not be guessed at: a colour scale is a
/// drawing, and is dropped. A rule that names another sheet is read now —
/// it parses — but a rule can only see its own sheet, so it answers
/// nothing and never fires. A whole-column reference parses too since the
/// formula grew one; what it reads is up to the context's used range.
#[test]
fn drops_rules_it_cannot_read() {
    let xml = r#"<worksheet><conditionalFormatting sqref="A1:A5">
            <cfRule type="colorScale" priority="1"><colorScale/></cfRule>
            <cfRule type="expression" dxfId="0" priority="2"><formula>Sheet2!A1&gt;0</formula></cfRule>
            <cfRule type="expression" dxfId="7" priority="3"><formula>COUNTIF($A:$A,$A1)&gt;1</formula></cfRule>
        </conditionalFormatting></worksheet>"#;
    // Only the colour scale goes; the other two stay, and answer what
    // their context can see.
    assert_eq!(rules(xml, Palette::EMPTY).len(), 2);
}

#[test]
fn relative_references_follow_the_cell_they_are_evaluated_for() {
    // `$G8` is written at the range's corner, B8, so every row below reads
    // its own G — and the column stays put.
    let row = [((7u32, 6u32), text("対象")), ((9, 6), text("対象外"))];
    assert_eq!(judgement_row(7, &row), Some(Value::Bool(false)));
    assert_eq!(judgement_row(9, &row), Some(Value::Bool(true)));
    // A blank H is not "対象", which is what the second half of the rule
    // leans on.
    assert_eq!(eval_at(r#"$H8<>"対象""#, 7, 1, 7, 1, &row), Some(Value::Bool(true)));
    // A reference that lands off the sheet has no answer, so the rule does
    // not fire rather than matching a cell that is not there.
    assert_eq!(eval_at("$A1", 3, 1, 7, 1, &row), None);
}

#[test]
fn an_out_of_scope_row_fires_and_an_in_scope_one_does_not() {
    assert_eq!(judgement_row(7, &[((7, 6), text("対象外"))]), Some(Value::Bool(true)));
    assert_eq!(judgement_row(7, &[((7, 6), text("対象"))]), Some(Value::Bool(false)));
    // H can name the row out of scope on its own.
    assert_eq!(
        judgement_row(7, &[((7, 6), text("対象")), ((7, 7), text("対象外"))]),
        Some(Value::Bool(true))
    );
}

#[test]
fn arithmetic_functions_and_concatenation() {
    assert_eq!(eval("MOD(ROW(),43)=5", 47, 1, &[]), Some(Value::Bool(true)));
    assert_eq!(eval("ROW()", 46, 1, &[]), Some(Value::Number(47.0)));
    assert_eq!(eval(r#""a"&1"#, 0, 0, &[]), Some(text("a1")));
    assert_eq!(eval(r#"UPPER("abc")&"-2""#, 0, 0, &[]), Some(text("ABC-2")));
    assert_eq!(eval("ISBLANK($A1)", 3, 0, &[]), Some(Value::Bool(true)));
    assert_eq!(eval("-1+2*3", 0, 0, &[]), Some(Value::Number(5.0)));
    assert_eq!(eval("2^3^2", 0, 0, &[]), Some(Value::Number(512.0)));
    // An unknown function is undecidable rather than false.
    assert_eq!(eval("RAND()", 3, 0, &[]), None);
}

#[test]
fn splits_a_run_around_the_cells_a_rule_fires_on() {
    // One run of five columns, with two cells of it repainted.
    assert_eq!(
        rebuild_row(&[[0, 5, 7]], &[(1, 9), (3, 9)]),
        vec![[0, 0, 7], [1, 1, 9], [2, 2, 7], [3, 3, 9], [4, 5, 7]]
    );
    // A cell that had no style of its own still becomes a run, and two
    // neighbours that end up alike stay one.
    assert_eq!(rebuild_row(&[], &[(4, 9), (5, 9), (7, 8)]), vec![[4, 5, 9], [7, 7, 8]]);
}

#[test]
fn folds_a_fill_onto_the_rows_a_rule_matches() {
    let mut layout = SheetLayout::empty();
    layout.rows = 4;
    layout.cols = 3;

    let rules = rules(
        r#"<conditionalFormatting sqref="A1:C4"><cfRule type="expression" dxfId="0" priority="1"><formula>$A1&gt;=2</formula></cfRule></conditionalFormatting>"#,
        Palette::EMPTY,
    );
    let values: HashMap<(u32, u32), Value> = (0..4).map(|row| ((row, 0), Value::Number(row as f64 + 1.0))).collect();
    fold(&mut layout, &[patch()], &rules, &values);

    let fill = |row: u32| {
        layout
            .style_index(row, 2)
            .and_then(|index| layout.styles.get(index as usize))
            .and_then(|style| style.fill.clone())
    };
    // The first row's value is below the threshold, so it keeps no style at
    // all rather than an empty one.
    assert_eq!(fill(0), None);
    assert_eq!(fill(1).as_deref(), Some("#BFBFBF"));
    assert_eq!(fill(3).as_deref(), Some("#BFBFBF"));
}

#[test]
fn a_higher_priority_rule_keeps_the_property_it_sets() {
    let mut layout = SheetLayout::empty();
    layout.rows = 1;
    layout.cols = 1;

    // Both rules match. The later one is the lower priority, so the fill is
    // the one it never sets... and the font colour it does.
    let rules = rules(
        r#"<conditionalFormatting sqref="A1:A1">
                <cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule>
                <cfRule type="expression" dxfId="1" priority="2"><formula>TRUE</formula></cfRule>
            </conditionalFormatting>"#,
        Palette::EMPTY,
    );
    let patches = vec![
        Patch {
            fill: Some("#BFBFBF".to_owned()),
            ..Default::default()
        },
        Patch {
            fill: Some("#FFC7CE".to_owned()),
            color: Some("#9C0006".to_owned()),
            ..Default::default()
        },
    ];
    fold(&mut layout, &patches, &rules, &HashMap::new());

    let style = layout
        .style_index(0, 0)
        .and_then(|index| layout.styles.get(index as usize))
        .expect("a style");
    assert_eq!(style.fill.as_deref(), Some("#BFBFBF"));
    assert_eq!(style.color.as_deref(), Some("#9C0006"));
}

#[test]
fn a_rule_that_stops_leaves_no_room_for_the_next_one() {
    let mut layout = SheetLayout::empty();
    layout.rows = 1;
    layout.cols = 1;

    let rules = rules(
        r#"<conditionalFormatting sqref="A1:A1">
                <cfRule type="expression" dxfId="0" priority="1" stopIfTrue="1"><formula>TRUE</formula></cfRule>
                <cfRule type="expression" dxfId="1" priority="2"><formula>TRUE</formula></cfRule>
            </conditionalFormatting>"#,
        Palette::EMPTY,
    );
    let patches = vec![
        Patch {
            fill: Some("#BFBFBF".to_owned()),
            ..Default::default()
        },
        Patch {
            color: Some("#9C0006".to_owned()),
            ..Default::default()
        },
    ];
    fold(&mut layout, &patches, &rules, &HashMap::new());

    let style = layout
        .style_index(0, 0)
        .and_then(|index| layout.styles.get(index as usize))
        .expect("a style");
    assert_eq!(style.fill.as_deref(), Some("#BFBFBF"));
    assert_eq!(style.color, None);
}

/// The workbook comes from `SHEETLENS_XLSX` rather than a literal: a dump
/// that hardcodes a path ends up reading a different file than the one
/// anyone is looking at.
#[test]
#[ignore = "reads a workbook from the developer's machine"]
fn dump_conditional_formatting() {
    let Some(path) = std::env::var("SHEETLENS_XLSX").ok() else {
        return;
    };
    let book = crate::excel::load(&path).expect("open");
    let mut cache = crate::layout::Cache::default();
    for sheet in &book.info.sheets {
        let Ok(layout) = crate::layout::read_cached(&mut cache, &path, &sheet.name) else {
            continue;
        };
        // The fill of one column, as runs — the rows a rule covers read as
        // a handful of lines rather than one per row.
        let mut runs: Vec<(u32, u32, Option<String>)> = Vec::new();
        for row in 0..layout.rows {
            let fill = layout
                .style_index(row, 1)
                .and_then(|index| layout.styles.get(index as usize))
                .and_then(|style| style.fill.clone());
            match runs.last_mut() {
                Some(last) if last.2 == fill => last.1 = row,
                _ => runs.push((row, row, fill)),
            }
        }
        if runs.iter().all(|run| run.2.is_none()) {
            continue;
        }
        println!("--- {} : {} runs in column B", sheet.name, runs.len());
        for (from, to, fill) in runs {
            println!(
                "  rows {from}..{to}  fill {}",
                fill.unwrap_or_else(|| "none".to_owned())
            );
        }
    }
}
