use super::*;

pub fn load(path: &str) -> Result<Book, String> {
    let mut workbook = open_workbook_auto(path).map_err(|e| e.to_string())?;
    let names = workbook.sheet_names();

    let mut sheets = HashMap::with_capacity(names.len());
    let mut infos = Vec::with_capacity(names.len());
    // One pass over the zip for every sheet's tab colour, up front: the tab
    // strip draws them all at once and a sheet's own layout is read lazily.
    let tab_colors = layout::tab_colors(path);
    // Same pass, same reason: which view the workbook opens in is decided from
    // this before anything is drawn.
    let print_areas = layout::print_area_sheets(path);
    // And which sheets the file keeps off the tab strip, which the strip needs
    // before it draws a single tab.
    let hidden = layout::hidden_sheets(path);
    // And how each sheet was left — the view, the selected tab and the cursor —
    // which decides what the workbook opens on.
    let states = layout::sheet_states(path);
    // And whether Excel would recalculate the whole workbook at open, which
    // makes the values cached beside its formulas stale.
    let recalculate = layout::recalculates_on_load(path);

    for name in names {
        let range = workbook.worksheet_range(&name).map_err(|e| format!("{name}: {e}"))?;
        let (rows, cols) = range.get_size();
        let origin = range.start().unwrap_or((0, 0));
        infos.push(SheetInfo {
            name: name.clone(),
            rows: rows as u32,
            cols: cols as u32,
            tab_color: tab_colors.get(&name).cloned(),
            hidden: hidden.contains(&name),
            print_area: print_areas.contains(&name),
            state: states.get(&name).cloned().unwrap_or_default(),
        });
        sheets.insert(name, Sheet { range, origin });
    }

    let file_name = Path::new(path)
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_else(|| path.to_owned());

    Ok(Book {
        info: WorkbookInfo {
            path: path.to_owned(),
            file_name,
            sheets: infos,
            theme_colors: layout::theme_colors(path),
        },
        sheets,
        layouts: HashMap::new(),
        layout_cache: layout::Cache::default(),
        recalculate,
    })
}

impl Book {
    pub fn layout(&mut self, sheet: &str) -> Result<SheetLayout, String> {
        if let Some(cached) = self.layouts.get(sheet) {
            return Ok(cached.clone());
        }
        let path = self.info.path.clone();
        let parsed = layout::read_cached(&mut self.layout_cache, &path, sheet)?;
        self.layouts.insert(sheet.to_owned(), parsed.clone());
        Ok(parsed)
    }

    pub fn has_layout(&self, sheet: &str) -> bool {
        self.layouts.contains_key(sheet)
    }

    /// Used by the background warmer, which parses with its own cache and then
    /// hands the finished result over.
    pub fn put_layout(&mut self, sheet: String, layout: SheetLayout) {
        self.layouts.insert(sheet, layout);
    }
}

impl Book {
    /// Reads the layouts of the other sheets this one's formulas name.
    ///
    /// A formula here may take its value from another sheet, and what it finds
    /// there may be another formula the file left empty — which only the other
    /// sheet's layout knows. Parsed up front, so evaluating one sheet's cells
    /// never needs a layout the book has not read yet.
    pub fn load_formula_sheets(&mut self, sheet: &str) {
        let Some(layout) = self.layouts.get(sheet) else {
            return;
        };
        // `INDIRECT` names its sheet only when it runs — the name comes out of
        // a cell — so a sheet that uses one may read any of them, and all of
        // their layouts are read here. A sheet without one names its sheets in
        // the formulas themselves.
        let named: HashSet<String> = if layout
            .formulas
            .values()
            .any(|text| text.to_ascii_uppercase().contains("INDIRECT("))
        {
            self.info.sheets.iter().map(|info| info.name.clone()).collect()
        } else {
            layout.formulas.values().flat_map(|text| sheets_named(text)).collect()
        };
        if named.is_empty() {
            return;
        }
        let path = self.info.path.clone();
        for name in named {
            if self.layouts.contains_key(&name) {
                continue;
            }
            if let Ok(parsed) = layout::read_cached(&mut self.layout_cache, &path, &name) {
                self.layouts.insert(name, parsed);
            }
        }
    }
}

/// The sheets a formula text names, taken from the `Sheet!` prefixes in it.
pub fn sheets_named(formula: &str) -> Vec<String> {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = Vec::new();
    let mut at = 0;
    while at < chars.len() {
        match crate::formula::sheet_name(&chars, at) {
            Some((name, next)) => {
                out.push(name);
                at = next;
            }
            None => at += 1,
        }
    }
    out
}

/// The rows a filter looks over and the criteria on the other columns — the
/// Rust side of the front end's `FilterScope`.
#[derive(Clone, Copy)]
pub struct FilterScope<'a> {
    pub sheet: &'a str,
    pub first_row: u32,
    pub last_row: u32,
    pub criteria: &'a [(u32, Vec<String>)],
}

impl Book {
    /// A window of cells, addressed by zero-based offset from the sheet's top-left.
    pub fn cells(&mut self, sheet: &str, row: u32, col: u32, rows: u32, cols: u32) -> Result<Vec<Vec<Cell>>, String> {
        self.load_formula_sheets(sheet);
        let height_width = self
            .sheets
            .get(sheet)
            .ok_or_else(|| format!("sheet not found: {sheet}"))?;
        let (height, width) = height_width.range.get_size();
        let (origin_row, origin_col) = height_width.origin;

        // The grid asks for a block by its absolute position on the sheet and
        // reads the reply back at that same position, so the window has to be
        // the requested one laid over the used range rather than an offset
        // into it. Adding the origin here shifted every value by the distance
        // from A1 to the first used cell — invisible on a sheet that starts at
        // A1, but a document whose content begins at B2 came out a row up and
        // a column left of its own styling.
        //
        // The window reaches as far as the layout says the sheet does, not
        // only as far as calamine's values go: a sheet whose rows continue
        // past its last value — a styled row, a formula the file shipped
        // empty — still has cells out there, and stopping at the last value
        // left them unreachable.
        let layout = self.layouts.get(sheet);
        let used_rows = origin_row
            .saturating_add(height as u32)
            .max(layout.map_or(0, |found| found.rows));
        let used_cols = origin_col
            .saturating_add(width as u32)
            .max(layout.map_or(0, |found| found.cols));
        let row_end = row.saturating_add(rows).min(used_rows);
        let col_end = col.saturating_add(cols).min(used_cols);

        // The number format lives in the layout, which the grid loads before
        // it asks for any cells.
        let known: RefCell<HashMap<(String, u32, u32), Value>> = RefCell::new(HashMap::new());
        let open: RefCell<HashSet<(String, u32, u32)>> = RefCell::new(HashSet::new());
        let depth = std::cell::Cell::new(0);
        let values = CellValues {
            book: self,
            sheet: sheet.to_owned(),
            here: std::cell::Cell::new((0, 0)),
            known: &known,
            open: &open,
            depth: &depth,
            recalculate: self.recalculate,
        };
        let mut out = Vec::with_capacity(row_end.saturating_sub(row) as usize);
        for r in row..row_end {
            let mut line = Vec::with_capacity(col_end.saturating_sub(col) as usize);
            for c in col..col_end {
                let value = height_width.range.get_value((r, c));
                let format = layout.and_then(|found| found.format_at(r, c));
                let width = layout.map(|found| {
                    found
                        .col_widths_chars
                        .get(&c)
                        .copied()
                        .unwrap_or(found.default_col_width_chars)
                });
                let family = layout.and_then(|found| {
                    found
                        .style_index(r, c)
                        .and_then(|index| found.styles.get(index as usize))
                        .and_then(|style| style.family.as_deref())
                        .or(found.font_family.as_deref())
                });
                // A workbook Excel recalculates at open has no trustworthy
                // cached value, so the formula is worked out even where the
                // file shipped one. Everywhere else only a cell the file left
                // without a value needs it.
                let worked = layout
                    .and_then(|found| found.formulas.get(&(r, c)))
                    .filter(|_| self.recalculate || value.is_none_or(|value| matches!(value, Data::Empty)))
                    .and_then(|text| {
                        values.here.set((r, c));
                        Formula::parse(text).and_then(|formula| formula.eval(&values))
                    })
                    // A formula that comes back with a blank cell in hand —
                    // `=A1` over an empty A1, or INDIRECT naming one — shows a
                    // zero in Excel, not an empty cell.
                    .map(|value| match value {
                        Value::Blank => Value::Number(0.0),
                        other => other,
                    });
                if let Some(worked) = worked {
                    line.push(worked_cell(&worked, format, width, family));
                    continue;
                }
                let formatted = value
                    .zip(format)
                    .and_then(|(value, code)| numfmt::rendered(value, code));
                line.push(match formatted {
                    Some(rendered) => Cell {
                        kind: if format.is_some_and(numfmt::is_date_code) {
                            "date"
                        } else {
                            "number"
                        },
                        text: fill_text(rendered.text, &rendered.fills, width, family),
                    },
                    None => cell_at(value),
                });
            }
            out.push(line);
        }
        Ok(out)
    }

    /// Excel's current region: the block reachable from a cell without crossing
    /// a wholly blank row or column.
    ///
    /// The two scans it starts from — up and down the anchor's column, then left
    /// and right along the anchor's row — are only the beginning, because a
    /// column reached along that row can carry the block further up again. What
    /// Excel returns is the closure of the two, so the edges are walked to a
    /// fixed point rather than once each.
    pub fn current_region(&self, sheet: &str, row: u32, col: u32) -> Result<Block, String> {
        let stored = self
            .sheets
            .get(sheet)
            .ok_or_else(|| format!("sheet not found: {sheet}"))?;
        let (height, width) = stored.range.get_size();
        let (origin_row, origin_col) = stored.origin;
        let end_row = origin_row + height as u32;
        let end_col = origin_col + width as u32;

        let filled = |r: u32, c: u32| cell_at(stored.range.get_value((r, c))).kind != "empty";

        // A blank cell is a region of its own, which is what Excel gives for
        // Ctrl+A out in the empty part of a sheet — and an anchor off the stored
        // range cannot be walked outwards from at all.
        if row >= end_row || col >= end_col || !filled(row, col) {
            return Ok(Block {
                row,
                col,
                rows: 1,
                cols: 1,
            });
        }

        let (mut top, mut bottom) = (row, row);
        let (mut left, mut right) = (col, col);
        loop {
            let before = (top, bottom, left, right);
            while top > origin_row && (left..=right).any(|c| filled(top - 1, c)) {
                top -= 1;
            }
            while bottom + 1 < end_row && (left..=right).any(|c| filled(bottom + 1, c)) {
                bottom += 1;
            }
            while left > origin_col && (top..=bottom).any(|r| filled(r, left - 1)) {
                left -= 1;
            }
            while right + 1 < end_col && (top..=bottom).any(|r| filled(r, right + 1)) {
                right += 1;
            }
            if (top, bottom, left, right) == before {
                break;
            }
        }

        Ok(Block {
            row: top,
            col: left,
            rows: bottom - top + 1,
            cols: right - left + 1,
        })
    }

    /// Where Ctrl+arrow lands, in Excel's own rule.
    ///
    /// From a filled cell it is the far end of the contiguous run of filled
    /// cells in that direction; from a blank one it is the nearest filled cell,
    /// which is the near edge of the run beyond the blank. That is what makes
    /// the presses walk: the first leaves a block at its bottom, the next takes
    /// the cursor off the block to the top of the one below it.
    ///
    /// `None` means there was nothing ahead at all, which Excel answers with the
    /// sheet's last row or column — a number only the caller knows, since the
    /// stored range stops at the last cell the file mentions.
    pub fn edge_cell(&self, sheet: &str, row: u32, col: u32, dir: &str) -> Result<Option<CellPos>, String> {
        let stored = self
            .sheets
            .get(sheet)
            .ok_or_else(|| format!("sheet not found: {sheet}"))?;
        let (height, width) = stored.range.get_size();
        let (origin_row, origin_col) = stored.origin;
        let end_row = origin_row + height as u32;
        let end_col = origin_col + width as u32;
        if height == 0 || width == 0 {
            return Ok(None);
        }

        let filled = |r: u32, c: u32| cell_at(stored.range.get_value((r, c))).kind != "empty";

        let (drow, dcol): (i64, i64) = match dir {
            "up" => (-1, 0),
            "down" => (1, 0),
            "left" => (0, -1),
            "right" => (0, 1),
            other => return Err(format!("unknown direction: {other}")),
        };

        // The walk runs along one axis with the other coordinate held, so a line
        // whose held coordinate lies off the stored range holds nothing at all —
        // a row past the sheet's last one has no cells in any column.
        let horizontal = drow == 0;
        let held_ok = if horizontal {
            row >= origin_row && row < end_row
        } else {
            col >= origin_col && col < end_col
        };
        if !held_ok {
            return Ok(None);
        }
        let step: i64 = if horizontal { dcol } else { drow };
        let axis = if horizontal { col } else { row } as i64;
        let (near, far) = if horizontal {
            (origin_col as i64, end_col as i64 - 1)
        } else {
            (origin_row as i64, end_row as i64 - 1)
        };

        // The cursor may stand outside the stored range entirely — in the blank
        // area past the last column of a table, say — and the walk still has to
        // run towards it to find the data's edge. So only passing the far end of
        // the range in the direction of travel ends the walk; merely being
        // beyond the range to begin with does not.
        let at = |n: i64| -> Option<(u32, u32)> {
            let along = axis + step * n;
            if (step > 0 && along > far) || (step < 0 && along < near) {
                return None;
            }
            Some(if horizontal {
                (row, along as u32)
            } else {
                (along as u32, col)
            })
        };

        // A filled cell runs to the end of its own run. A blank one — and a
        // filled one whose neighbour is blank, which is how the next press
        // leaves a block — takes the nearest filled cell instead, so a press
        // from a blank row drops onto the block's near edge rather than flying
        // over it to the far one.
        if filled(row, col) {
            let mut last = None;
            let mut n = 1;
            while let Some((r, c)) = at(n) {
                if !filled(r, c) {
                    break;
                }
                last = Some((r, c));
                n += 1;
            }
            if let Some((r, c)) = last {
                return Ok(Some(CellPos { row: r, col: c }));
            }
        }

        let mut n = 1;
        while let Some((r, c)) = at(n) {
            if filled(r, c) {
                return Ok(Some(CellPos { row: r, col: c }));
            }
            n += 1;
        }
        Ok(None)
    }

    /// Distinct display values in one column, most common first, counted over
    /// the rows the other columns' filters leave visible.
    ///
    /// That is the list Excel's drop-down offers: a column's own criterion is
    /// not applied to it — the list is how the criterion gets changed, and a
    /// list narrowed by its own filter could never offer back what was turned
    /// off — while every other column's is.
    pub fn column_values(
        &self,
        scope: &FilterScope,
        col: u32,
        query: Option<&str>,
        limit: usize,
    ) -> Result<Vec<ValueCount>, String> {
        let FilterScope {
            sheet,
            first_row,
            last_row,
            criteria,
        } = *scope;
        let data = self
            .sheets
            .get(sheet)
            .ok_or_else(|| format!("sheet not found: {sheet}"))?;
        let (height, width) = data.range.get_size();
        let (origin_row, origin_col) = data.origin;
        // Absolute coordinates, as the grid names them — see `cells`.
        if col < origin_col || col >= origin_col.saturating_add(width as u32) {
            return Ok(Vec::new());
        }
        let start = first_row.max(origin_row);
        let end = last_row.saturating_add(1).min(origin_row.saturating_add(height as u32));
        let needle = query.map(str::to_lowercase);
        let wanted: Vec<(u32, HashSet<String>)> = criteria
            .iter()
            .filter(|(criterion_col, _)| *criterion_col != col)
            .map(|(criterion_col, values)| {
                (
                    *criterion_col,
                    values.iter().map(|value| value.to_lowercase()).collect(),
                )
            })
            .collect();

        let mut counts: HashMap<String, u32> = HashMap::new();
        let mut text = String::new();
        'rows: for r in start..end {
            for (criterion_col, accepted) in &wanted {
                write_text(data.range.get_value((r, *criterion_col)), &mut text);
                if !accepted.contains(&text.to_lowercase()) {
                    continue 'rows;
                }
            }
            write_text(data.range.get_value((r, col)), &mut text);
            if let Some(needle) = &needle
                && !text.to_lowercase().contains(needle)
            {
                continue;
            }
            *counts.entry(text.clone()).or_insert(0) += 1;
        }

        let mut out: Vec<ValueCount> = counts
            .into_iter()
            .map(|(value, count)| ValueCount { value, count })
            .collect();
        // Frequency first so the useful values survive the truncation, then
        // alphabetical so the list does not reshuffle between calls.
        out.sort_by(|a, b| b.count.cmp(&a.count).then_with(|| a.value.cmp(&b.value)));
        out.truncate(limit);
        Ok(out)
    }

    /// Rows where every criterion matches on its column's display text.
    /// An empty criterion list matches everything.
    pub fn filter_rows(&self, scope: &FilterScope, limit: usize) -> Result<Vec<u32>, String> {
        let FilterScope {
            sheet,
            first_row,
            last_row,
            criteria,
        } = *scope;
        let data = self
            .sheets
            .get(sheet)
            .ok_or_else(|| format!("sheet not found: {sheet}"))?;
        let (height, _) = data.range.get_size();
        let (origin_row, _) = data.origin;
        // Absolute coordinates, as the grid names them — see `cells`.
        let start = first_row.max(origin_row);
        let end = last_row.saturating_add(1).min(origin_row.saturating_add(height as u32));

        // Excel's filter does not distinguish case, so neither do we.
        let wanted: Vec<(u32, HashSet<String>)> = criteria
            .iter()
            .map(|(col, values)| (*col, values.iter().map(|value| value.to_lowercase()).collect()))
            .collect();

        let mut out = Vec::new();
        let mut text = String::new();
        'rows: for r in start..end {
            for (col, accepted) in &wanted {
                write_text(data.range.get_value((r, *col)), &mut text);
                if !accepted.contains(&text.to_lowercase()) {
                    continue 'rows;
                }
            }
            out.push(r);
            if out.len() >= limit {
                break;
            }
        }
        Ok(out)
    }

    pub fn search(&self, sheet: Option<&str>, matcher: &Matcher) -> Vec<Hit> {
        let mut hits = Vec::new();
        let mut text = String::new();

        for info in &self.info.sheets {
            if sheet.is_some_and(|only| only != info.name) {
                continue;
            }
            // A hidden sheet is not searched: Excel cannot take you to one, and
            // a hit is a place the grid is about to put the cursor.
            if info.hidden {
                continue;
            }
            let Some(data) = self.sheets.get(&info.name) else {
                continue;
            };
            let (height, width) = data.range.get_size();
            let (origin_row, origin_col) = data.origin;

            // Walked in absolute coordinates so the positions in the hits are
            // the ones the grid jumps to — see `cells`.
            for r in origin_row..origin_row + height as u32 {
                for c in origin_col..origin_col + width as u32 {
                    write_text(data.range.get_value((r, c)), &mut text);
                    if text.is_empty() || !matcher.is_match(&text) {
                        continue;
                    }
                    hits.push(Hit {
                        sheet: info.name.clone(),
                        row: r,
                        col: c,
                        text: preview(&text),
                    });
                    if hits.len() >= MAX_HITS {
                        return hits;
                    }
                }
            }
        }
        hits
    }
}

pub fn cell_at(value: Option<&Data>) -> Cell {
    let kind = match value {
        None | Some(Data::Empty) => "empty",
        Some(Data::String(_)) => "text",
        Some(Data::Int(_) | Data::Float(_)) => "number",
        Some(Data::Bool(_)) => "bool",
        Some(Data::DateTime(_) | Data::DateTimeIso(_) | Data::DurationIso(_)) => "date",
        Some(Data::Error(_)) => "error",
    };
    let mut text = String::new();
    write_text(value, &mut text);
    Cell { kind, text }
}

pub fn write_text(value: Option<&Data>, out: &mut String) {
    out.clear();
    match value {
        None | Some(Data::Empty) => {}
        Some(Data::String(s)) => out.push_str(s),
        Some(Data::Int(i)) => {
            let _ = write!(out, "{i}");
        }
        Some(Data::Float(f)) => write_float(*f, out),
        Some(Data::Bool(b)) => out.push_str(if *b { "TRUE" } else { "FALSE" }),
        Some(Data::DateTime(dt)) => write_datetime(dt, out),
        Some(Data::DateTimeIso(s) | Data::DurationIso(s)) => out.push_str(s),
        Some(Data::Error(e)) => {
            let _ = write!(out, "{e:?}");
        }
    }
}

pub fn write_float(f: f64, out: &mut String) {
    if f.fract() == 0.0 && f.abs() < 1e15 {
        let _ = write!(out, "{}", f as i64);
    } else {
        let _ = write!(out, "{f}");
    }
}

/// How deep a chain of formulas may reach before it is given up on, and how
/// many cells one rectangle may cover. Both exist so a malformed or hostile
/// workbook cannot turn one screen of cells into an endless walk.
pub const FORMULA_DEPTH: u32 = 512;
pub const FORMULA_AREA: u64 = 200_000;

/// The cells a sheet's formulas can read: its own, and whichever other sheet a
/// reference names.
///
/// Values are worked out once and kept for as long as the call that asked for
/// them lasts. A generated sheet counts its rows off the row above — a whole
/// column is one chain of references — so without the memo every cell would
/// walk the column again and the cost would be the square of its length.
pub struct CellValues<'a> {
    pub book: &'a Book,
    /// The sheet the formula being worked out sits on, which is the one a
    /// reference without a sheet names.
    pub sheet: String,
    /// The cell being worked out: what `ROW()` and `COLUMN()` answer, and the
    /// anchor a relative reference counts from. A cell, not a field, so one of
    /// these can serve a whole window of cells.
    pub here: std::cell::Cell<(u32, u32)>,
    pub known: &'a RefCell<HashMap<(String, u32, u32), Value>>,
    pub open: &'a RefCell<HashSet<(String, u32, u32)>>,
    pub depth: &'a std::cell::Cell<u32>,
    /// The workbook recalculates at open, so a formula is worth more than the
    /// value cached beside it.
    pub recalculate: bool,
}

impl CellValues<'_> {
    pub fn read(&self, sheet: &str, row: u32, col: u32) -> Value {
        let key = (sheet.to_owned(), row, col);
        if let Some(value) = self.known.borrow().get(&key).cloned() {
            return value;
        }
        // A formula that reaches itself, directly or round a ring of cells,
        // stops here rather than running forever.
        let entered = self.open.borrow_mut().insert(key.clone());
        if !entered || self.depth.get() >= FORMULA_DEPTH {
            // Not a zero and not a blank: a value that is not there, so every
            // formula that leans on this one is left unanswered as well.
            return Value::Error("#CIRCULAR");
        }
        self.depth.set(self.depth.get() + 1);
        let value = self.work_out(sheet, row, col);
        self.depth.set(self.depth.get() - 1);
        self.open.borrow_mut().remove(&key);
        self.known.borrow_mut().insert(key, value.clone());
        value
    }

    pub fn work_out(&self, sheet: &str, row: u32, col: u32) -> Value {
        let Some(found) = self.book.sheets.get(sheet) else {
            return Value::Blank;
        };
        let stored = match found.range.get_value((row, col)) {
            Some(value) if !matches!(value, Data::Empty) => Some(held(value)),
            _ => None,
        };
        let layout = self.book.layouts.get(sheet);
        // A workbook that recalculates at open shows the formula's answer, not
        // the value the file cached beside it; anywhere else the cached value
        // is what Excel shows, and only a cell without one needs the formula.
        if (self.recalculate || stored.is_none())
            && let Some(text) = layout.and_then(|found| found.formulas.get(&(row, col)))
            && let Some(formula) = Formula::parse(text)
        {
            let nested = CellValues {
                book: self.book,
                sheet: sheet.to_owned(),
                here: std::cell::Cell::new((row, col)),
                known: self.known,
                open: self.open,
                depth: self.depth,
                recalculate: self.recalculate,
            };
            if let Some(value) = formula.eval(&nested) {
                // An error travels with the value it came from, so a
                // formula that leans on a broken one stays blank rather
                // than counting it as zero. A blank answer is a zero:
                // the formula points at an empty cell.
                return match value {
                    Value::Blank => Value::Number(0.0),
                    other => other,
                };
            }
        }
        stored.unwrap_or(Value::Blank)
    }
}

impl crate::formula::Context for CellValues<'_> {
    fn here(&self) -> (u32, u32) {
        self.here.get()
    }
    fn anchor(&self) -> (u32, u32) {
        self.here.get()
    }
    fn value_in(&self, sheet: Option<&str>, row: u32, col: u32) -> Value {
        let name = sheet.unwrap_or(&self.sheet).to_owned();
        self.read(&name, row, col)
    }
    fn area_in(&self, sheet: Option<&str>, from: (u32, u32), to: (u32, u32)) -> Vec<Value> {
        let name = sheet.unwrap_or(&self.sheet).to_owned();
        // A whole-column reference reaches the sheet's full height; the cells
        // past what it uses are empty, and reading them answers nothing.
        let to = match self.used_bounds(Some(&name)) {
            Some((rows, cols)) => (to.0.min(rows.saturating_sub(1)), to.1.min(cols.saturating_sub(1))),
            None => to,
        };
        if from.0 > to.0 || from.1 > to.1 {
            return Vec::new();
        }
        let rows = to.0 - from.0 + 1;
        let cols = to.1 - from.1 + 1;
        if u64::from(rows) * u64::from(cols) > FORMULA_AREA {
            return Vec::new();
        }
        let mut out = Vec::with_capacity((rows * cols) as usize);
        for row in from.0..=to.0 {
            for col in from.1..=to.1 {
                out.push(self.read(&name, row, col));
            }
        }
        out
    }
    fn used_bounds(&self, sheet: Option<&str>) -> Option<(u32, u32)> {
        let name = sheet.unwrap_or(&self.sheet);
        let found = self.book.sheets.get(name)?;
        let (height, width) = found.range.get_size();
        let layout = self.book.layouts.get(name);
        Some((
            found
                .origin
                .0
                .saturating_add(height as u32)
                .max(layout.map_or(0, |found| found.rows)),
            found
                .origin
                .1
                .saturating_add(width as u32)
                .max(layout.map_or(0, |found| found.cols)),
        ))
    }
    fn filename(&self, sheet: Option<&str>) -> Option<String> {
        let path = Path::new(&self.book.info.path);
        let file = path.file_name().map(|name| name.to_string_lossy().into_owned())?;
        let mut shown = path.parent().map(Path::to_path_buf).unwrap_or_default();
        shown.push(format!("[{file}]{}", sheet.unwrap_or(&self.sheet)));
        Some(shown.to_string_lossy().into_owned())
    }
}

/// A stored value as a formula sees it. A date in a formula is its serial
/// number, which is what arithmetic on one means.
pub fn held(value: &Data) -> Value {
    match value {
        Data::Float(number) => Value::Number(*number),
        Data::Int(number) => Value::Number(*number as f64),
        Data::String(text) => Value::Text(text.clone()),
        Data::Bool(flag) => Value::Bool(*flag),
        Data::DateTime(when) => Value::Number(when.as_f64()),
        // An error the file cached is still an error to a formula: `ISERROR`
        // has to see it as one.
        Data::Error(error) => Value::Error(error_code(error)),
        _ => Value::Blank,
    }
}

pub fn error_code(error: &calamine::CellErrorType) -> &'static str {
    use calamine::CellErrorType;
    match error {
        CellErrorType::Div0 => "#DIV/0!",
        CellErrorType::NA => "#N/A",
        CellErrorType::Name => "#NAME?",
        CellErrorType::Null => "#NULL!",
        CellErrorType::Num => "#NUM!",
        CellErrorType::Ref => "#REF!",
        CellErrorType::Value => "#VALUE!",
        CellErrorType::GettingData => "#DATA!",
    }
}

/// A formula's answer as the cell that carries it shows it: through the cell's
/// own date format when it has one, the same rendering a cached date goes
/// through, and otherwise as the plain value.
pub fn worked_cell(value: &Value, format: Option<&str>, width: Option<f64>, family: Option<&str>) -> Cell {
    let mut cell = cell_at(None);
    if let (Value::Number(number), Some(code)) = (value, format) {
        let when = ExcelDateTime::new(*number, calamine::ExcelDateTimeType::DateTime, false);
        if let Some(rendered) = numfmt::rendered(&Data::DateTime(when), code) {
            cell.kind = if numfmt::is_date_code(code) { "date" } else { "number" };
            cell.text = fill_text(rendered.text, &rendered.fills, width, family);
            return cell;
        }
    }
    write_formula(value, &mut cell);
    cell
}

/// Excel's `*x` fills the cell's remaining width with x. The width is measured
/// in the default font's digit widths, and how many fill characters fit is a
/// matter of the cell font's own widths — these two ratios were read off
/// MS PGothic and Calibri at 11pt (`probe-fill.ps1`), and bracket the fonts
/// the corpus uses.
pub fn fill_text(text: String, fills: &[(usize, char)], width: Option<f64>, family: Option<&str>) -> String {
    let Some(width) = width else {
        return text;
    };
    let Some(&(at, fill)) = fills.first() else {
        return text;
    };
    let (text_unit, fill_unit) = if japanese_font(family) {
        (0.83, 0.63)
    } else {
        (0.72, 0.377)
    };
    // The stored width includes the cell's own edge padding.
    let usable = width - 0.6;
    let used: f64 = text.chars().map(|ch| if wide(ch) { 2.0 } else { text_unit }).sum();
    let count = ((usable - used) / fill_unit).round().max(0.0) as usize;
    if count == 0 {
        return text;
    }
    let mut out = String::with_capacity(text.len() + count);
    for (index, ch) in text.chars().enumerate() {
        if index == at {
            out.extend(std::iter::repeat_n(fill, count));
        }
        out.push(ch);
    }
    if at >= text.chars().count() {
        out.extend(std::iter::repeat_n(fill, count));
    }
    out
}

pub fn japanese_font(family: Option<&str>) -> bool {
    let Some(family) = family else {
        return false;
    };
    [
        "ＭＳ",
        "MS P",
        "PGothic",
        "ゴシック",
        "明朝",
        "Meiryo",
        "メイリオ",
        "Yu ",
        "游",
        "Hiragino",
        "Noto Sans JP",
        "Noto Serif JP",
    ]
    .iter()
    .any(|name| family.contains(name))
}

/// Whether a character takes two of Excel's column-width units.
pub fn wide(ch: char) -> bool {
    matches!(ch,
        '\u{1100}'..='\u{115F}'
            | '\u{2E80}'..='\u{A4CF}'
            | '\u{AC00}'..='\u{D7A3}'
            | '\u{F900}'..='\u{FAFF}'
            | '\u{FE30}'..='\u{FE4F}'
            | '\u{FF00}'..='\u{FF60}'
            | '\u{FFE0}'..='\u{FFE6}'
            | '\u{1F300}'..='\u{1F64F}'
            | '\u{1F900}'..='\u{1F9FF}'
            | '\u{20000}'..='\u{3FFFD}')
}

/// A formula's answer, as the cell that carries it shows it.
pub fn write_formula(value: &Value, cell: &mut Cell) {
    match value {
        Value::Number(number) if number.is_finite() => {
            write_float(*number, &mut cell.text);
            cell.kind = "number";
        }
        Value::Text(text) if !text.is_empty() => {
            cell.text = text.clone();
            cell.kind = "text";
        }
        Value::Bool(flag) => {
            cell.text = if *flag { "TRUE" } else { "FALSE" }.to_owned();
            cell.kind = "bool";
        }
        // A blank, an unreadable value or an error leaves the cell as the file
        // carried it: the viewer does not invent numbers Excel never computed.
        _ => {}
    }
}

pub fn write_datetime(dt: &ExcelDateTime, out: &mut String) {
    let Some(datetime) = dt.as_datetime() else {
        let _ = write!(out, "{dt}");
        return;
    };
    let date = datetime.date();
    let time = datetime.time();
    if format!("{time}") == "00:00:00" {
        let _ = write!(out, "{date}");
    } else {
        let _ = write!(out, "{date} {time}");
    }
}

pub fn preview(text: &str) -> String {
    if text.chars().count() <= HIT_PREVIEW_CHARS {
        return text.to_owned();
    }
    let mut out: String = text.chars().take(HIT_PREVIEW_CHARS).collect();
    out.push('…');
    out
}
