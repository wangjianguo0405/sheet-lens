use super::*;

#[derive(Clone, Debug, PartialEq)]
pub enum Token {
    Number(f64),
    Text(String),
    /// A cell, and the sheet it names when it names one.
    Cell(Option<String>, Ref),
    /// A rectangle, `A1:B2`, both corners as written.
    Area(Option<String>, Ref, Ref),
    Name(String),
    Op(Op),
    Open,
    Close,
    Comma,
}

/// Everything a rule's formula may be made of. Anything else — another sheet
/// (`Sheet1!A1`), a range, an array — gives up here, which drops the rule.
pub fn tokenize(source: &str) -> Option<Vec<Token>> {
    let chars: Vec<char> = source.trim().chars().collect();
    // Excel's dialog box shows a formula with a leading `=`, which the file
    // itself does not write.
    let mut at = usize::from(chars.first() == Some(&'='));
    let mut out = Vec::new();

    while at < chars.len() {
        let ch = chars[at];
        if ch.is_whitespace() {
            at += 1;
            continue;
        }
        if ch == '"' {
            let mut text = String::new();
            at += 1;
            loop {
                let ch = *chars.get(at)?;
                at += 1;
                if ch == '"' {
                    // A doubled quote is one quote inside the string.
                    if chars.get(at) == Some(&'"') {
                        text.push('"');
                        at += 1;
                        continue;
                    }
                    break;
                }
                text.push(ch);
            }
            out.push(Token::Text(text));
            continue;
        }
        // A sheet prefix belongs to the reference that follows it, and a
        // reference followed by `:` takes a second one into a rectangle.
        let prefix = sheet_name(&chars, at);
        let start = prefix.as_ref().map_or(at, |(_, next)| *next);
        if let Some((from, next)) = reference(&chars, start) {
            let sheet = prefix.map(|(name, _)| name);
            if chars.get(next) == Some(&':') {
                if let Some((to, end)) = reference(&chars, next + 1) {
                    out.push(Token::Area(sheet, from, to));
                    at = end;
                    continue;
                }
            }
            out.push(Token::Cell(sheet, from));
            at = next;
            continue;
        }
        // `C:C` names whole columns: the rectangle is as tall as the sheet,
        // and a caller that reads it clamps it to what the sheet uses.
        if let Some((from, to, end)) = column_area(&chars, start) {
            out.push(Token::Area(prefix.map(|(name, _)| name), from, to));
            at = end;
            continue;
        }
        if ch.is_ascii_digit() || ch == '.' {
            let start = at;
            while chars.get(at).is_some_and(|ch| ch.is_ascii_digit() || *ch == '.') {
                at += 1;
            }
            if matches!(chars.get(at), Some('e' | 'E')) {
                at += 1;
                if matches!(chars.get(at), Some('+' | '-')) {
                    at += 1;
                }
                while chars.get(at).is_some_and(|ch| ch.is_ascii_digit()) {
                    at += 1;
                }
            }
            let text: String = chars[start..at].iter().collect();
            out.push(Token::Number(text.parse().ok()?));
            continue;
        }
        if ch.is_ascii_alphabetic() || ch == '_' {
            let start = at;
            while chars.get(at).is_some_and(|ch| ch.is_ascii_alphanumeric() || *ch == '_') {
                at += 1;
            }
            out.push(Token::Name(chars[start..at].iter().collect::<String>().to_uppercase()));
            continue;
        }
        at += 1;
        match ch {
            '(' => out.push(Token::Open),
            ')' => out.push(Token::Close),
            ',' => out.push(Token::Comma),
            '<' => {
                let op = match chars.get(at) {
                    Some('>') => {
                        at += 1;
                        Op::NotEqual
                    }
                    Some('=') => {
                        at += 1;
                        Op::LessOrEqual
                    }
                    _ => Op::Less,
                };
                out.push(Token::Op(op));
            }
            '>' => {
                let op = match chars.get(at) {
                    Some('=') => {
                        at += 1;
                        Op::GreaterOrEqual
                    }
                    _ => Op::Greater,
                };
                out.push(Token::Op(op));
            }
            '=' => out.push(Token::Op(Op::Equal)),
            '+' => out.push(Token::Op(Op::Add)),
            '-' => out.push(Token::Op(Op::Subtract)),
            '*' => out.push(Token::Op(Op::Multiply)),
            '/' => out.push(Token::Op(Op::Divide)),
            '^' => out.push(Token::Op(Op::Power)),
            '&' => out.push(Token::Op(Op::Concat)),
            _ => return None,
        }
    }
    Some(out)
}

/// A run of whole columns as a rectangle — `$C:$C`, `C:D` — reaching the
/// sheet's full height. Whoever reads the cells clamps it to the used range.
pub fn column_area(chars: &[char], at: usize) -> Option<(Ref, Ref, usize)> {
    let (from, next) = column_only(chars, at)?;
    if chars.get(next) != Some(&':') {
        return None;
    }
    let (mut to, end) = column_only(chars, next + 1)?;
    // The second corner is the sheet's last row, not its first.
    to.row = SHEET_ROWS - 1;
    Some((from, to, end))
}

/// One column name as a reference spells it without a row: `C`, `$C`.
pub fn column_only(chars: &[char], at: usize) -> Option<(Ref, usize)> {
    let mut cursor = at;
    let col_absolute = chars.get(cursor) == Some(&'$');
    if col_absolute {
        cursor += 1;
    }
    let letters = cursor;
    while chars.get(cursor).is_some_and(|ch| ch.is_ascii_alphabetic()) {
        cursor += 1;
        if cursor - letters > 3 {
            return None;
        }
    }
    if cursor == letters {
        return None;
    }
    // A digit or a `$` after the letters makes it a cell, which `reference`
    // has already read.
    if chars.get(cursor).is_some_and(|ch| ch.is_ascii_digit() || *ch == '$') {
        return None;
    }
    let name: String = chars[letters..cursor].iter().collect();
    let col = column_index(&name)?;
    if col >= SHEET_COLS {
        return None;
    }
    Some((
        Ref {
            row: 0,
            col,
            row_absolute: true,
            col_absolute,
        },
        cursor,
    ))
}

/// Reads `$G8`, `G$8`, `$G$8` or `G8` at `at`, and says where it ended.
///
/// Letters alone are a name — `MOD`, `TRUE` — so a cell is only a cell when a
/// row number follows it and no `(` does.
pub fn reference(chars: &[char], at: usize) -> Option<(Ref, usize)> {
    let mut cursor = at;
    let col_absolute = chars.get(cursor) == Some(&'$');
    if col_absolute {
        cursor += 1;
    }
    let letters = cursor;
    while chars.get(cursor).is_some_and(|ch| ch.is_ascii_alphabetic()) {
        cursor += 1;
    }
    if cursor == letters || cursor - letters > 3 {
        return None;
    }
    let row_absolute = chars.get(cursor) == Some(&'$');
    if row_absolute {
        cursor += 1;
    }
    let digits = cursor;
    while chars.get(cursor).is_some_and(|ch| ch.is_ascii_digit()) {
        cursor += 1;
    }
    // No row number: a name, unless a function call follows.
    if cursor == digits || chars.get(cursor) == Some(&'(') {
        return None;
    }
    let letters: String = chars[letters..if row_absolute { digits - 1 } else { digits }]
        .iter()
        .collect();
    let row: i64 = chars[digits..cursor].iter().collect::<String>().parse().ok()?;
    if row < 1 {
        return None;
    }
    Some((
        Ref {
            // Stored zero based, so an absolute reference is already the sheet's
            // own coordinate and a relative one is already an offset.
            row: row - 1,
            col: column_index(&letters)?,
            row_absolute,
            col_absolute,
        },
        cursor,
    ))
}

/// A sheet name followed by `!`, as `Sheet1!` or `'A sheet'!` — the doubled
/// quote inside the quoted form standing for one quote.
pub fn sheet_name(chars: &[char], at: usize) -> Option<(String, usize)> {
    let (name, cursor) = if chars.get(at) == Some(&'\'') {
        let mut cursor = at + 1;
        let mut name = String::new();
        loop {
            let ch = *chars.get(cursor)?;
            cursor += 1;
            if ch == '\'' {
                if chars.get(cursor) == Some(&'\'') {
                    name.push('\'');
                    cursor += 1;
                    continue;
                }
                break;
            }
            name.push(ch);
        }
        (name, cursor)
    } else {
        let mut cursor = at;
        while chars
            .get(cursor)
            .is_some_and(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.' | '-'))
        {
            cursor += 1;
        }
        (chars[at..cursor].iter().collect(), cursor)
    };
    if name.is_empty() || chars.get(cursor) != Some(&'!') {
        return None;
    }
    // Only a reference can follow the `!`: `A1!=1` is a comparison, not a sheet.
    let after = *chars.get(cursor + 1)?;
    (after.is_ascii_alphabetic() || after == '$').then_some((name, cursor + 1))
}

pub fn column_index(letters: &str) -> Option<i64> {
    let mut index: i64 = 0;
    for ch in letters.chars() {
        let letter = ch.to_ascii_uppercase() as u8;
        if !letter.is_ascii_uppercase() {
            return None;
        }
        index = index * 26 + (letter - b'A' + 1) as i64;
    }
    (index > 0).then_some(index - 1)
}

pub struct Parser {
    pub tokens: Vec<Token>,
    pub at: usize,
}

impl Parser {
    pub fn peek(&self) -> Option<&Token> {
        self.tokens.get(self.at)
    }

    pub fn eat(&mut self, token: &Token) -> bool {
        if self.peek() == Some(token) {
            self.at += 1;
            return true;
        }
        false
    }

    pub fn is_op(&self, wanted: &[Op]) -> Option<Op> {
        match self.peek() {
            Some(Token::Op(op)) if wanted.contains(op) => Some(*op),
            _ => None,
        }
    }

    /// The lowest precedence first, as Excel's own operator table has it.
    pub fn expression(&mut self) -> Option<Formula> {
        let mut left = self.comparison()?;
        while let Some(op) = self.is_op(&[Op::Concat]) {
            self.at += 1;
            let right = self.comparison()?;
            left = Formula::Binary(op, Box::new(left), Box::new(right));
        }
        Some(left)
    }

    pub fn comparison(&mut self) -> Option<Formula> {
        const OPS: [Op; 6] = [
            Op::Equal,
            Op::NotEqual,
            Op::Less,
            Op::LessOrEqual,
            Op::Greater,
            Op::GreaterOrEqual,
        ];
        let mut left = self.sum()?;
        while let Some(op) = self.is_op(&OPS) {
            self.at += 1;
            let right = self.sum()?;
            left = Formula::Binary(op, Box::new(left), Box::new(right));
        }
        Some(left)
    }

    pub fn sum(&mut self) -> Option<Formula> {
        let mut left = self.product()?;
        while let Some(op) = self.is_op(&[Op::Add, Op::Subtract]) {
            self.at += 1;
            let right = self.product()?;
            left = Formula::Binary(op, Box::new(left), Box::new(right));
        }
        Some(left)
    }

    pub fn product(&mut self) -> Option<Formula> {
        let mut left = self.power()?;
        while let Some(op) = self.is_op(&[Op::Multiply, Op::Divide]) {
            self.at += 1;
            let right = self.power()?;
            left = Formula::Binary(op, Box::new(left), Box::new(right));
        }
        Some(left)
    }

    /// Right associative, which is how Excel reads `2^3^2`.
    pub fn power(&mut self) -> Option<Formula> {
        let left = self.unary()?;
        if self.eat(&Token::Op(Op::Power)) {
            let right = self.power()?;
            return Some(Formula::Binary(Op::Power, Box::new(left), Box::new(right)));
        }
        Some(left)
    }

    pub fn unary(&mut self) -> Option<Formula> {
        if self.eat(&Token::Op(Op::Subtract)) {
            return Some(Formula::Negate(Box::new(self.unary()?)));
        }
        if self.eat(&Token::Op(Op::Add)) {
            return self.unary();
        }
        self.primary()
    }

    pub fn primary(&mut self) -> Option<Formula> {
        let token = self.peek()?.clone();
        self.at += 1;
        match token {
            Token::Number(value) => Some(Formula::Number(value)),
            Token::Text(text) => Some(Formula::Text(text)),
            Token::Cell(sheet, at) => Some(Formula::Cell(sheet.map(String::into_boxed_str), at)),
            Token::Area(sheet, from, to) => Some(Formula::Area(sheet.map(String::into_boxed_str), from, to)),
            Token::Name(name) if name == "TRUE" => Some(Formula::Bool(true)),
            Token::Name(name) if name == "FALSE" => Some(Formula::Bool(false)),
            Token::Name(name) => {
                self.eat(&Token::Open).then_some(())?;
                let mut args = Vec::new();
                if !self.eat(&Token::Close) {
                    loop {
                        // An argument may be left out: `IF(a,b,)` has three,
                        // the last of them empty.
                        if matches!(self.peek(), Some(Token::Comma) | Some(Token::Close)) {
                            args.push(Formula::Missing);
                        } else {
                            args.push(self.expression()?);
                        }
                        if self.eat(&Token::Comma) {
                            continue;
                        }
                        self.eat(&Token::Close).then_some(())?;
                        break;
                    }
                }
                Some(Formula::Call(name, args))
            }
            Token::Open => {
                let inner = self.expression()?;
                self.eat(&Token::Close).then_some(inner)
            }
            _ => None,
        }
    }
}
