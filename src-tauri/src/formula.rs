//! The formula language a workbook writes: tokens, a syntax tree, and enough of
//! an evaluator to answer with.
//!
//! Two callers ask questions of the same syntax. A conditional format's rule is
//! a formula whose references are measured from the rule's own anchor; a cell
//! whose value the file left for Excel to work out is a formula whose references
//! are the cells as written. They differ only in what `Context` answers, so the
//! parser, the tree and the evaluation live here and both of them share it.

use std::collections::HashSet;

use chrono::{Datelike, NaiveDate};

/// Excel's sheet bounds, which `OFFSET` has to stay inside.
const SHEET_ROWS: i64 = 1_048_576;
const SHEET_COLS: i64 = 16_384;

/// The value a cell holds, as far as a comparison is concerned. A cell the sheet
/// never mentions is `Blank` rather than missing: that is what an empty cell is
/// to a formula.
#[derive(Clone, Debug, PartialEq)]
pub(crate) enum Value {
    Number(f64),
    Text(String),
    Bool(bool),
    Blank,
    /// Something that has no value at all — a formula that reaches itself, say.
    /// Arithmetic over one has no answer, which is how the cell that carries it
    /// stays blank instead of being given a number the sheet never had.
    Error(&'static str),
}

/// What a formula is evaluated against: the cell it belongs to, the anchor its
/// relative references are measured from, and the values it can read.
pub(crate) trait Context {
    /// The cell being asked about — what `ROW()` and `COLUMN()` answer.
    fn here(&self) -> (u32, u32);
    /// Where a relative reference counts from. A rule's anchor is its own; a
    /// cell's formula counts from the cell, which makes `A1` mean A1.
    fn anchor(&self) -> (u32, u32);
    /// The value of a cell, on this formula's own sheet (`None`) or the one a
    /// reference names.
    fn value_in(&self, sheet: Option<&str>, row: u32, col: u32) -> Value;
    /// A rectangle of cells, row by row, both corners included. `from` and `to`
    /// are already in sheet order, whichever way the formula wrote them.
    fn area_in(&self, sheet: Option<&str>, from: (u32, u32), to: (u32, u32)) -> Vec<Value>;
    /// What `CELL("filename")` reports — the workbook's own path and the sheet
    /// named by the reference, or this formula's sheet when it names none.
    /// A call site with no workbook behind it has no name to give.
    fn filename(&self, _sheet: Option<&str>) -> Option<String> {
        None
    }
    /// How many rows and columns a sheet uses, when the call site can tell.
    /// A whole-column reference is clamped to it: the cells past the end are
    /// empty, and walking a million of them answers what walking none does.
    fn used_bounds(&self, _sheet: Option<&str>) -> Option<(u32, u32)> {
        None
    }
}

/// A cell with nothing to read beside it: the formula is evaluated for where it
/// stands, and every reference it takes comes back `Blank`. This is what a
/// call site that cannot resolve references yet uses — the conditional format
/// rules bring their own context, and the workbook's own values grow out of
/// this one once the references can be followed.
pub(crate) struct At {
    pub row: u32,
    pub col: u32,
}

impl Context for At {
    fn here(&self) -> (u32, u32) {
        (self.row, self.col)
    }
    fn anchor(&self) -> (u32, u32) {
        (self.row, self.col)
    }
    fn value_in(&self, _sheet: Option<&str>, _row: u32, _col: u32) -> Value {
        Value::Blank
    }
    fn area_in(&self, _sheet: Option<&str>, _from: (u32, u32), _to: (u32, u32)) -> Vec<Value> {
        // Nothing can be read, so a rectangle has no cells to offer: the range
        // functions then see an empty set, which is what a sheet with nothing
        // in it would give them.
        Vec::new()
    }
}

// ---------------------------------------------------------------------------
// The formula
// ---------------------------------------------------------------------------

/// One corner of a reference, as the formula spells it. An absolute row or
/// column addresses the sheet directly; a relative one is the distance from the
/// anchor the context gives.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct Ref {
    pub row: i64,
    pub col: i64,
    pub row_absolute: bool,
    pub col_absolute: bool,
}

#[derive(Clone, Debug)]
pub(crate) enum Formula {
    Number(f64),
    Text(String),
    Bool(bool),
    /// A cell reference, and the sheet it names when it names one.
    Cell(Option<Box<str>>, Ref),
    /// A rectangle: `A1:B2`, both corners as written, and the sheet it names.
    Area(Option<Box<str>>, Ref, Ref),
    /// An argument that is not there: `IF(a,b,)` names an empty third one,
    /// which Excel reads as zero.
    Missing,
    Call(String, Vec<Formula>),
    Negate(Box<Formula>),
    Binary(Op, Box<Formula>, Box<Formula>),
}

#[derive(Clone, Copy, PartialEq, Debug)]
pub(crate) enum Op {
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,
    Concat,
    Equal,
    NotEqual,
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
}

impl Formula {
    pub(crate) fn parse(text: &str) -> Option<Formula> {
        let tokens = tokenize(text)?;
        let mut parser = Parser { tokens, at: 0 };
        let formula = parser.expression()?;
        (parser.at == parser.tokens.len()).then_some(formula)
    }

    /// Every column this can read, given that a relative reference moves with
    /// the cell it is evaluated for. A rectangle is taken to reach every column
    /// there is: only the rules ask, and a rule spanning a range is rare enough
    /// that reading the whole sheet is the cheaper answer.
    pub(crate) fn columns(&self, width: u32, out: &mut HashSet<u32>) {
        match self {
            Formula::Cell(_, at) => add_columns(at, width, out),
            Formula::Area(..) => {
                for col in 0..width {
                    out.insert(col);
                }
            }
            Formula::Call(_, args) => {
                for arg in args {
                    arg.columns(width, out);
                }
            }
            Formula::Negate(inner) => inner.columns(width, out),
            Formula::Binary(_, left, right) => {
                left.columns(width, out);
                right.columns(width, out);
            }
            _ => {}
        }
    }

    /// Whether this reads another cell's value — what a formula cannot be
    /// answered without once its references can be followed.
    pub(crate) fn reads_a_cell(&self) -> bool {
        match self {
            Formula::Cell(..) | Formula::Area(..) => true,
            Formula::Call(_, args) => args.iter().any(Formula::reads_a_cell),
            Formula::Negate(inner) => inner.reads_a_cell(),
            Formula::Binary(_, left, right) => left.reads_a_cell() || right.reads_a_cell(),
            _ => false,
        }
    }

    pub(crate) fn eval(&self, context: &dyn Context) -> Option<Value> {
        match self {
            Formula::Number(value) => Some(Value::Number(*value)),
            Formula::Text(text) => Some(Value::Text(text.clone())),
            Formula::Bool(value) => Some(Value::Bool(*value)),
            // An omitted argument is a zero, as it is in Excel.
            Formula::Missing => Some(Value::Number(0.0)),
            Formula::Cell(sheet, at) => {
                let (row, col) = locate(at, context)?;
                Some(context.value_in(sheet.as_deref(), row, col))
            }
            // A rectangle is not a value: only a function takes one, and it asks
            // for the cells rather than for this.
            Formula::Area(..) => None,
            Formula::Negate(inner) => Some(Value::Number(-number(&inner.eval(context)?)?)),
            Formula::Binary(op, left, right) => binary(*op, left.eval(context)?, right.eval(context)?),
            Formula::Call(name, args) => call(name, args, context),
        }
    }
}

fn add_columns(at: &Ref, width: u32, out: &mut HashSet<u32>) {
    if at.col_absolute {
        if at.col >= 0 {
            out.insert(at.col as u32);
        }
    } else {
        for step in 0..width as i64 {
            if at.col + step >= 0 {
                out.insert((at.col + step) as u32);
            }
        }
    }
}

/// Where a reference points, with a relative row and column laid on the anchor.
fn locate(at: &Ref, context: &dyn Context) -> Option<(u32, u32)> {
    let (here_row, here_col) = context.here();
    let (anchor_row, anchor_col) = context.anchor();
    Some((
        address(at.row, at.row_absolute, here_row, anchor_row)?,
        address(at.col, at.col_absolute, here_col, anchor_col)?,
    ))
}

/// The values an argument stands for: a rectangle's cells, or the single value
/// anything else evaluates to.
fn spread(args: &[Formula], index: usize, context: &dyn Context) -> Option<Vec<Value>> {
    match args.get(index)? {
        Formula::Area(sheet, from, to) => {
            let (r0, c0) = locate(from, context)?;
            let (r1, c1) = locate(to, context)?;
            Some(context.area_in(sheet.as_deref(), (r0.min(r1), c0.min(c1)), (r0.max(r1), c0.max(c1))))
        }
        other => Some(vec![other.eval(context)?]),
    }
}

fn address(reference: i64, absolute: bool, at: u32, anchor: u32) -> Option<u32> {
    let value = if absolute {
        reference
    } else {
        at as i64 + reference - anchor as i64
    };
    u32::try_from(value).ok()
}

fn binary(op: Op, a: Value, b: Value) -> Option<Value> {
    // An error on either side is the answer: nothing can be worked out of it.
    if let Value::Error(code) = &a {
        return Some(Value::Error(code));
    }
    if let Value::Error(code) = &b {
        return Some(Value::Error(code));
    }
    match op {
        Op::Add | Op::Subtract | Op::Multiply | Op::Divide | Op::Power => {
            let (a, b) = (number(&a)?, number(&b)?);
            if op == Op::Divide && b == 0.0 {
                return Some(Value::Error("#DIV/0!"));
            }
            if op == Op::Power && a == 0.0 && b < 0.0 {
                return Some(Value::Error("#DIV/0!"));
            }
            let value = match op {
                Op::Add => a + b,
                Op::Subtract => a - b,
                Op::Multiply => a * b,
                Op::Divide => a / b,
                _ => a.powf(b),
            };
            // A result that is not a number is Excel's error, and `ISERROR`
            // has to see it as one.
            if value.is_finite() {
                Some(Value::Number(value))
            } else {
                Some(Value::Error("#NUM!"))
            }
        }
        Op::Concat => Some(Value::Text(format!("{}{}", text(&a), text(&b)))),
        Op::Equal => Some(Value::Bool(compare(&a, &b).is_some_and(|order| order.is_eq()))),
        Op::NotEqual => Some(Value::Bool(!compare(&a, &b).is_some_and(|order| order.is_eq()))),
        // Two values with no order between them — text against a number — leave
        // the rule undecided, and a rule that cannot be decided does not fire.
        Op::Less | Op::LessOrEqual | Op::Greater | Op::GreaterOrEqual => {
            let order = compare(&a, &b)?;
            Some(Value::Bool(match op {
                Op::Less => order.is_lt(),
                Op::LessOrEqual => order.is_le(),
                Op::Greater => order.is_gt(),
                _ => order.is_ge(),
            }))
        }
    }
}

mod functions;
mod parse;

#[cfg(test)]
mod tests;

pub use functions::*;
pub use parse::*;
