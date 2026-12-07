use super::*;

fn number(value: f64) -> Value {
    Value::Number(value)
}

fn string(value: &str) -> Value {
    Value::Text(value.to_owned())
}

#[test]
fn compares_the_way_excel_does() {
    assert_eq!(binary(Op::Equal, number(1.0), number(1.0)), Some(Value::Bool(true)));
    // Text is never equal to a number, but it does have an order against
    // another string, and that order ignores case.
    assert_eq!(binary(Op::Equal, string("A"), number(1.0)), Some(Value::Bool(false)));
    assert_eq!(binary(Op::Equal, string("a"), string("A")), Some(Value::Bool(true)));
    assert_eq!(binary(Op::NotEqual, Value::Blank, string("x")), Some(Value::Bool(true)));
    // Undecidable is not false: an ordering across kinds cannot be answered.
    assert_eq!(binary(Op::Greater, string("a"), number(1.0)), None);
}

#[test]
fn minimums_and_maximums_do_not_start_from_zero() {
    assert_eq!(answer("MIN(5,3)"), Some(number(3.0)));
    assert_eq!(answer("MIN(5)"), Some(number(5.0)));
    assert_eq!(answer("MAX(-1,-2)"), Some(number(-1.0)));
    // Over nothing Excel answers zero.
    assert_eq!(answer("MIN(A1:A2)"), Some(number(0.0)));
}

/// Measured from Excel (`probe-char.ps1`).
#[test]
fn reads_characters_by_code_the_way_excel_does() {
    assert_eq!(answer("CHAR(10)"), Some(string("\n")));
    assert_eq!(answer("CHAR(65)"), Some(string("A")));
    assert_eq!(answer("CHAR(13)"), Some(string("\r")));
    assert_eq!(answer("CHAR(10.9)"), Some(string("\n")));
    assert_eq!(answer("CHAR(0)"), Some(Value::Error("#VALUE!")));
    assert_eq!(answer("CHAR(256)"), Some(Value::Error("#VALUE!")));
}

/// What a formula answers with nothing around it to read.
fn answer(source: &str) -> Option<Value> {
    Formula::parse(source)?.eval(&At { row: 0, col: 0 })
}

/// These answers were measured from Excel: `probe-functions.ps1` writes the
/// formulas into a workbook, recalculates it and reads back `.Value2`.
#[test]
fn searches_and_finds_the_way_excel_does() {
    assert_eq!(answer(r#"SEARCH("b","abc")"#), Some(number(2.0)));
    assert_eq!(answer(r#"SEARCH("B","abc")"#), Some(number(2.0)));
    assert_eq!(answer(r#"SEARCH("z","abc")"#), Some(Value::Error("#VALUE!")));
    assert_eq!(answer(r#"SEARCH("","abc")"#), Some(number(1.0)));
    assert_eq!(answer(r#"SEARCH("","abc",2)"#), Some(number(2.0)));
    assert_eq!(answer(r#"SEARCH("?b","abc")"#), Some(number(1.0)));
    assert_eq!(answer(r#"SEARCH("~?","a?b")"#), Some(number(2.0)));
    assert_eq!(answer(r#"SEARCH("*","abc")"#), Some(number(1.0)));
    assert_eq!(answer(r#"SEARCH("b","abc",4)"#), Some(Value::Error("#VALUE!")));
    assert_eq!(answer(r#"SEARCH("*b","abc")"#), Some(number(1.0)));
    assert_eq!(answer(r#"SEARCH("b*","abc")"#), Some(number(2.0)));
    // A fractional start counts from its whole part.
    assert_eq!(answer(r#"SEARCH("b","abc",2.9)"#), Some(number(2.0)));

    assert_eq!(answer(r#"FIND("b","abc")"#), Some(number(2.0)));
    assert_eq!(answer(r#"FIND("B","abc")"#), Some(Value::Error("#VALUE!")));
    assert_eq!(answer(r#"FIND("b","abc",4)"#), Some(Value::Error("#VALUE!")));
    assert_eq!(answer(r#"FIND("","abc")"#), Some(number(1.0)));
    // An empty needle may start one past the end.
    assert_eq!(answer(r#"FIND("","abc",4)"#), Some(number(4.0)));
    assert_eq!(answer(r#"FIND("b","abc",2.9)"#), Some(number(2.0)));
}

#[test]
fn recognises_an_error_as_an_error() {
    assert_eq!(answer(r#"ISERROR(SEARCH("z","abc"))"#), Some(Value::Bool(true)));
    assert_eq!(answer(r#"ISERROR("abc")"#), Some(Value::Bool(false)));
    assert_eq!(answer("ISERROR(1/0)"), Some(Value::Bool(true)));
}

#[test]
fn dates_become_the_serials_excel_shows() {
    let date = |y: f64, m: f64, d: f64| answer(&format!("DATE({y},{m},{d})"));
    assert_eq!(date(2026.0, 11.0, 25.0), Some(number(46351.0)));
    assert_eq!(date(2020.0, 13.0, 1.0), Some(number(44197.0)));
    assert_eq!(date(2020.0, 1.0, 0.0), Some(number(43830.0)));
    assert_eq!(date(119.0, 1.0, 1.0), Some(number(43466.0)));
    assert_eq!(date(1900.0, 1.0, 1.0), Some(number(1.0)));
    assert_eq!(date(1900.0, 2.0, 28.0), Some(number(59.0)));
    assert_eq!(date(1900.0, 3.0, 1.0), Some(number(61.0)));
    assert_eq!(date(1970.0, 1.0, 1.0), Some(number(25569.0)));
    // The arguments are cut to whole numbers, as Excel cuts them.
    assert_eq!(date(2020.9, 1.9, 1.9), Some(number(43831.0)));
}

#[test]
fn cell_filename_reports_the_workbook_and_sheet() {
    // Excel writes `C:\dir\[book.xlsx]Sheet1`, measured on a saved file.
    struct Named;
    impl Context for Named {
        fn here(&self) -> (u32, u32) {
            (0, 0)
        }
        fn anchor(&self) -> (u32, u32) {
            (0, 0)
        }
        fn value_in(&self, _sheet: Option<&str>, _row: u32, _col: u32) -> Value {
            Value::Blank
        }
        fn area_in(&self, _sheet: Option<&str>, _from: (u32, u32), _to: (u32, u32)) -> Vec<Value> {
            Vec::new()
        }
        fn filename(&self, sheet: Option<&str>) -> Option<String> {
            Some(format!(r"C:\work\[book.xlsx]{}", sheet.unwrap_or("Sheet1")))
        }
    }
    let formula = Formula::parse(r#"CELL("filename",A1)"#).expect("parse");
    assert_eq!(formula.eval(&Named), Some(string(r"C:\work\[book.xlsx]Sheet1")));
    let formula = Formula::parse(r#"FIND("]",CELL("filename",A1))"#).expect("parse");
    assert_eq!(formula.eval(&Named), Some(number(19.0)));
}

/// A handful of cells a formula can read, on the formula's own sheet or on
/// one it names.
struct Grid {
    here: (u32, u32),
    cells: Vec<(Option<&'static str>, u32, u32, Value)>,
}

impl Context for Grid {
    fn here(&self) -> (u32, u32) {
        self.here
    }
    fn anchor(&self) -> (u32, u32) {
        self.here
    }
    fn value_in(&self, sheet: Option<&str>, row: u32, col: u32) -> Value {
        self.cells
            .iter()
            .find(|(at, r, c, _)| *at == sheet && *r == row && *c == col)
            .map(|(_, _, _, value)| value.clone())
            .unwrap_or(Value::Blank)
    }
    fn area_in(&self, sheet: Option<&str>, from: (u32, u32), to: (u32, u32)) -> Vec<Value> {
        let to = match self.used_bounds(sheet) {
            Some((rows, cols)) => (to.0.min(rows.saturating_sub(1)), to.1.min(cols.saturating_sub(1))),
            None => to,
        };
        if from.0 > to.0 || from.1 > to.1 {
            return Vec::new();
        }
        let mut out = Vec::new();
        for row in from.0..=to.0 {
            for col in from.1..=to.1 {
                out.push(self.value_in(sheet, row, col));
            }
        }
        out
    }
    fn used_bounds(&self, _sheet: Option<&str>) -> Option<(u32, u32)> {
        let rows = self.cells.iter().map(|(_, row, _, _)| *row + 1).max().unwrap_or(0);
        let cols = self.cells.iter().map(|(_, _, col, _)| *col + 1).max().unwrap_or(0);
        Some((rows, cols))
    }
}

/// Measured from Excel (`probe-offset.ps1`): A1=10, A2=20, B1="x", the
/// formula sits at B9 with 5 in B8, and Sheet2!A2 holds 6.
#[test]
fn offsets_and_types_the_way_excel_does() {
    let grid = Grid {
        here: (8, 1),
        cells: vec![
            (None, 0, 0, number(10.0)),
            (None, 1, 0, number(20.0)),
            (None, 0, 1, string("x")),
            (None, 7, 1, number(5.0)),
            (Some("Sheet2"), 1, 0, number(6.0)),
        ],
    };
    let eval = |source: &str| Formula::parse(source).and_then(|formula| formula.eval(&grid));

    assert_eq!(eval("TYPE(1)"), Some(number(1.0)));
    assert_eq!(eval("TYPE(\"5\")"), Some(number(2.0)));
    assert_eq!(eval("TYPE(TRUE)"), Some(number(4.0)));
    assert_eq!(eval("TYPE(1/0)"), Some(number(16.0)));
    assert_eq!(eval("TYPE($A$3)"), Some(number(1.0)), "an empty cell is a number");

    assert_eq!(eval("OFFSET($A$1,1,0)"), Some(number(20.0)));
    assert_eq!(
        eval("OFFSET($A$1,1.9,0)"),
        Some(number(20.0)),
        "a fractional offset is cut to its whole part"
    );
    assert_eq!(eval("OFFSET($A$1,0,1)"), Some(string("x")));
    assert_eq!(eval("OFFSET(Sheet2!$A$1,1,0)"), Some(number(6.0)));
    assert_eq!(eval("OFFSET($A$1,-1,0)"), Some(Value::Error("#REF!")));
    assert_eq!(eval("TYPE(OFFSET($A$1,-1,0))"), Some(number(16.0)));
    // The corpus's counting pattern: the cell above, plus one.
    assert_eq!(
        eval("IF(TYPE(OFFSET(B9,-1,0))=1,OFFSET(B9,-1,0)+1,0)"),
        Some(number(6.0))
    );
    assert_eq!(eval("TYPE(OFFSET(B9,0,0))"), Some(number(1.0)));
    assert_eq!(eval("TYPE(A1:A2)"), Some(number(16.0)), "a range is refused");
}

/// Measured from Excel (`probe-vlookup.ps1`): A1:B3 is a/b/c against
/// 10/20/30, D1:E3 is 1/2/3 against 100/200/300.
#[test]
fn looks_up_and_catches_errors_the_way_excel_does() {
    let grid = Grid {
        here: (0, 0),
        cells: vec![
            (None, 0, 0, string("a")),
            (None, 0, 1, number(10.0)),
            (None, 1, 0, string("b")),
            (None, 1, 1, number(20.0)),
            (None, 2, 0, string("c")),
            (None, 2, 1, number(30.0)),
            (None, 0, 3, number(1.0)),
            (None, 0, 4, number(100.0)),
            (None, 1, 3, number(2.0)),
            (None, 1, 4, number(200.0)),
            (None, 2, 3, number(3.0)),
            (None, 2, 4, number(300.0)),
        ],
    };
    let eval = |source: &str| Formula::parse(source).and_then(|formula| formula.eval(&grid));

    assert_eq!(eval(r#"VLOOKUP("b",$A$1:$B$3,2,FALSE)"#), Some(number(20.0)));
    assert_eq!(eval(r#"VLOOKUP("B",$A$1:$B$3,2,FALSE)"#), Some(number(20.0)));
    assert_eq!(eval(r#"VLOOKUP("z",$A$1:$B$3,2,FALSE)"#), Some(Value::Error("#N/A")));
    assert_eq!(eval(r#"VLOOKUP("b",$A$1:$B$3,0,FALSE)"#), Some(Value::Error("#VALUE!")));
    assert_eq!(eval(r#"VLOOKUP("b",$A$1:$B$3,3,FALSE)"#), Some(Value::Error("#REF!")));
    assert_eq!(eval(r#"VLOOKUP("b*",$A$1:$B$3,2,FALSE)"#), Some(number(20.0)));
    // A whole-column table reaches only as far as the sheet uses.
    assert_eq!(eval(r#"VLOOKUP("b",$A:$B,2,FALSE)"#), Some(number(20.0)));
    assert_eq!(eval(r#"VLOOKUP("a"&"",$A$1:$B$3,2,FALSE)"#), Some(number(10.0)));
    assert_eq!(eval(r#"VLOOKUP(2,$D$1:$E$3,2,FALSE)"#), Some(number(200.0)));
    assert_eq!(
        eval(r#"VLOOKUP("b",$A$1:$B$3,2.9,FALSE)"#),
        Some(number(20.0)),
        "a fractional column is cut to its whole part"
    );
    // Sorted columns answer the last value at or below the key.
    assert_eq!(eval(r#"VLOOKUP("bb",$A$1:$B$3,2,TRUE)"#), Some(number(20.0)));
    assert_eq!(eval(r#"VLOOKUP("b",$A$1:$B$3,2)"#), Some(number(20.0)));

    assert_eq!(
        eval(r#"IFERROR(VLOOKUP("z",$A$1:$B$3,2,FALSE),"none")"#),
        Some(string("none"))
    );
    assert_eq!(eval(r#"IFERROR(1/0,"x")"#), Some(string("x")));
    assert_eq!(eval(r#"IFERROR("ok","x")"#), Some(string("ok")));

    // A whole column in a range function reaches the used cells only.
    assert_eq!(eval("MAX($E:$E)"), Some(number(300.0)));
}

/// Measured from Excel (`probe-countifs.ps1`): A is 1/2/3, B is x/y/x,
/// C is a/b/a, D1 is empty, D2 is 1, D3 is `=""`.
#[test]
fn counts_conditionally_and_substitutes_the_way_excel_does() {
    let grid = Grid {
        here: (0, 0),
        cells: vec![
            (None, 0, 0, number(1.0)),
            (None, 1, 0, number(2.0)),
            (None, 2, 0, number(3.0)),
            (None, 0, 1, string("x")),
            (None, 1, 1, string("y")),
            (None, 2, 1, string("x")),
            (None, 0, 2, string("a")),
            (None, 1, 2, string("b")),
            (None, 2, 2, string("a")),
            (None, 1, 3, number(1.0)),
            (None, 2, 3, string("")),
        ],
    };
    let eval = |source: &str| Formula::parse(source).and_then(|formula| formula.eval(&grid));

    assert_eq!(eval(r#"COUNTIFS($A$1:$A$3,">1")"#), Some(number(2.0)));
    assert_eq!(eval(r#"COUNTIFS($A$1:$A$3,">1",$B$1:$B$3,"x")"#), Some(number(1.0)));
    assert_eq!(eval(r#"COUNTIFS($A$1:$A$3,">=2",$B$1:$B$3,"<>y")"#), Some(number(1.0)));
    assert_eq!(eval(r#"COUNTIFS($B$1:$B$3,"x*")"#), Some(number(2.0)));
    assert_eq!(
        eval(r#"COUNTIFS($A$1:$A$2,">0",$B$1:$B$3,"x")"#),
        Some(Value::Error("#VALUE!"))
    );
    assert_eq!(eval(r#"COUNTIFS($A:$A,">0")"#), Some(number(3.0)));
    assert_eq!(eval(r#"COUNTIFS($B:$B,"x",$C:$C,"a")"#), Some(number(2.0)));
    assert_eq!(
        eval(r#"COUNTIFS($A$1:$A$3,">1",$B$1:$B$3,"x",$C$1:$C$3,"a")"#),
        Some(number(1.0))
    );
    assert_eq!(eval(r#"COUNTIFS($A$1:$A$3,">1",$B$1:$B$3,"")"#), Some(number(0.0)));

    assert_eq!(eval(r#"SUBSTITUTE("abcabc","b","X")"#), Some(string("aXcaXc")));
    assert_eq!(eval(r#"SUBSTITUTE("abcabc","b","X",2)"#), Some(string("abcaXc")));
    assert_eq!(eval(r#"SUBSTITUTE("abc","","X")"#), Some(string("abc")));
    assert_eq!(eval(r#"SUBSTITUTE("abc","d","X")"#), Some(string("abc")));
    assert_eq!(eval(r#"SUBSTITUTE("abcabc","b","X",3)"#), Some(string("abcabc")));
    assert_eq!(eval(r#"SUBSTITUTE("abc","a","X",0)"#), Some(Value::Error("#VALUE!")));
    assert_eq!(eval(r#"SUBSTITUTE("ABCabc","A","x")"#), Some(string("xBCabc")));
    assert_eq!(eval(r#"SUBSTITUTE(12345,3,9)"#), Some(string("12945")));
    assert_eq!(eval(r#"SUBSTITUTE("a-b-c","-","")"#), Some(string("abc")));

    assert_eq!(eval(r#"COUNTBLANK($D$1:$D$3)"#), Some(number(2.0)));
}

/// Measured from Excel (`probe-criteria.ps1`): over blank, "", 0, 1 and
/// "x", these are the counts `COUNTIF` gives.
#[test]
fn counts_blanks_the_way_excel_does() {
    let values = vec![Value::Blank, string(""), number(0.0), number(1.0), string("x")];
    let count = |criteria: Value| values.iter().filter(|value| criteria_holds(value, &criteria)).count();
    assert_eq!(count(number(0.0)), 1, "a numeric criterion skips blanks");
    assert_eq!(count(Value::Blank), 1, "an empty criterion cell is zero");
    assert_eq!(count(string("")), 2, "\"\" counts empty text and blanks");
    assert_eq!(count(string("<>x")), 4);
    assert_eq!(count(string(">0")), 1);
    assert_eq!(count(string("<1")), 1);
    assert_eq!(count(string("*")), 2, "a wildcard matches text only");
    assert_eq!(count(string("=")), 1, "an explicit = counts only empty text");
}
