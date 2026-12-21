use super::*;

fn sample() -> Option<Book> {
    let path = concat!(env!("CARGO_MANIFEST_DIR"), "/../samples/sample-design.xlsx");
    if !Path::new(path).exists() {
        eprintln!("skipping: {path} not found");
        return None;
    }
    Some(load(path).expect("sample workbook should load"))
}

/// Where the time goes between clicking a sheet and seeing it.
#[test]
#[ignore]
fn profile_switch() {
    let Ok(path) = std::env::var("SHEETLENS_XLSX") else {
        return;
    };
    let sheet = std::env::var("SHEETLENS_SHEET").unwrap_or_else(|_| "Sheet1".into());

    let started = std::time::Instant::now();
    let mut book = load(&path).expect("workbook should load");
    println!("open            : {:?}", started.elapsed());

    let started = std::time::Instant::now();
    let layout = book.layout(&sheet).expect("layout");
    println!(
        "layout, cold    : {:?}   payload {} KB",
        started.elapsed(),
        serde_json::to_string(&layout).map(|j| j.len() / 1024).unwrap_or(0)
    );

    let started = std::time::Instant::now();
    let _ = book.layout(&sheet).expect("layout");
    println!("layout, cached  : {:?}", started.elapsed());

    for (row, col) in [(0u32, 0u32), (128, 0), (256, 0)] {
        let started = std::time::Instant::now();
        let block = book.cells(&sheet, row, col, 128, 32).expect("cells");
        let built = started.elapsed();
        let started = std::time::Instant::now();
        let json = serde_json::to_string(&block).expect("json");
        let serialise = started.elapsed();
        let filled = block.iter().flatten().filter(|cell| !cell.text.is_empty()).count();
        println!(
            "cells r{row:<3} c{col} : {built:?} build, {serialise:?} json, {} lines, {filled} filled, payload {} KB",
            block.len(),
            json.len() / 1024
        );
    }

    // How much of a viewport-sized window draws nothing at all — no text,
    // no fill and no border — which is the share the grid could leave out
    // instead of committing a div for every one.
    let window = book.cells(&sheet, 0, 0, 60, 70).expect("window");
    let mut blank = 0usize;
    let mut total = 0usize;
    for (row, line) in window.iter().enumerate() {
        for (col, cell) in line.iter().enumerate() {
            total += 1;
            let style = layout
                .style_index(row as u32, col as u32)
                .and_then(|index| layout.styles.get(index as usize));
            let draws = !cell.text.is_empty() || style.is_some_and(|s| s.fill.is_some() || s.border.is_some());
            if !draws {
                blank += 1;
            }
        }
    }
    println!(
        "blank cells in a 60x70 window: {blank} of {total} ({:.0}% skippable)",
        100.0 * blank as f64 / (total.max(1)) as f64
    );
}

/// Writes a workbook's real parser output to JSON, for the browser harness.
///
/// The grid can be driven outside the Tauri shell — `pnpm dev` serves the
/// same UI — but `invoke` has to come from somewhere, and hand-made payloads
/// hide exactly the things worth testing: widths, merges, print areas and
/// shapes all come off the parser. So this dumps what the parser actually
/// returned and the harness answers `open_workbook`/`sheet_layout`/`get_cells`
/// out of it.
///
/// `SHEETLENS_XLSX` names the workbook and `SHEETLENS_OUT` the JSON file to
/// write; `SHEETLENS_SHEETS` restricts it to some of the sheets, since a
/// design document can be several hundred thousand cells.
#[test]
#[ignore]
fn dump_web_fixture() {
    let Ok(path) = std::env::var("SHEETLENS_XLSX") else {
        return;
    };
    let Ok(out) = std::env::var("SHEETLENS_OUT") else {
        eprintln!("set SHEETLENS_OUT to the file to write");
        return;
    };
    let only: Option<Vec<String>> = std::env::var("SHEETLENS_SHEETS")
        .ok()
        .map(|list| list.split(',').map(|s| s.trim().to_owned()).collect());
    // The whole point of a sweep over hundreds of workbooks is the page
    // layout; serialising every cell as well turns it into gigabytes.
    let layout_only = std::env::var("SHEETLENS_LAYOUT_ONLY").is_ok();
    // The reader's short date, for the cells whose format is the built-in
    // one — a fixture dumped without it gets the American pattern.
    if let Ok(pattern) = std::env::var("SHEETLENS_SHORT_DATE") {
        crate::layout::set_short_date(pattern);
    }
    // The reader's language decides what the locale-dependent built-in ids
    // 27–36 and 50–58 mean; a fixture dumped without it gets the Japanese
    // readings.
    if let Ok(tag) = std::env::var("SHEETLENS_LOCALE") {
        crate::apply_reader_locale(&tag);
    }

    let mut book = load(&path).expect("workbook should load");
    let mut sheets = serde_json::Map::new();
    for info in book.info.sheets.clone() {
        if let Some(names) = &only
            && !names.iter().any(|n| n == &info.name)
        {
            continue;
        }
        let layout = book.layout(&info.name).expect("layout");
        if layout_only {
            sheets.insert(info.name.clone(), serde_json::json!({ "layout": layout }));
            continue;
        }
        let rows = layout.rows.max(info.rows);
        let cols = layout.cols.max(info.cols);
        let cells = book.cells(&info.name, 0, 0, rows, cols).expect("cells");
        // Padded out to the layout's own extent: `cells` stops where
        // calamine's range does, and everything past it is blank anyway.
        let mut grid: Vec<Vec<Cell>> = cells;
        grid.resize(rows as usize, Vec::new());
        for line in grid.iter_mut() {
            line.resize(
                cols as usize,
                Cell {
                    kind: "empty",
                    text: String::new(),
                },
            );
        }
        eprintln!("{}: {rows}×{cols}, {} shapes", info.name, layout.drawings.len());
        sheets.insert(
            info.name.clone(),
            serde_json::json!({ "layout": layout, "cells": grid }),
        );
    }

    let payload = serde_json::json!({ "info": book.info, "sheets": sheets });
    std::fs::write(&out, serde_json::to_vec(&payload).expect("json")).expect("write fixture");
    eprintln!("wrote {out}");
}

#[test]
fn lists_every_sheet_with_its_size() {
    let Some(book) = sample() else { return };
    let names: Vec<_> = book.info.sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(
        names,
        [
            "Summary",
            "Query",
            "Logic",
            "History",
            "Styles",
            "View",
            "HiddenData",
            "Rules",
            "Drawing",
            "Print",
            "Icons",
            "MergedFilter",
            "Combos",
            "Formulas"
        ]
    );

    let logic = book.info.sheets.iter().find(|s| s.name == "Logic").unwrap();
    assert_eq!((logic.rows, logic.cols), (12001, 4));

    let styles = book.info.sheets.iter().find(|s| s.name == "Styles").unwrap();
    assert_eq!((styles.rows, styles.cols), (162, 10));
    assert_eq!(styles.tab_color.as_deref(), Some("#7F7F7F"));

    let view = book.info.sheets.iter().find(|s| s.name == "View").unwrap();
    assert_eq!((view.rows, view.cols), (20, 7));
    assert!(view.tab_color.is_some(), "the theme tab colour should resolve");

    let hidden = book.info.sheets.iter().find(|s| s.name == "HiddenData").unwrap();
    assert_eq!((hidden.rows, hidden.cols), (3, 2));
    assert!(hidden.hidden);

    let rules = book.info.sheets.iter().find(|s| s.name == "Rules").unwrap();
    assert_eq!((rules.rows, rules.cols), (14, 17));
    assert_eq!(rules.tab_color.as_deref(), Some("#00B050"));

    let drawing = book.info.sheets.iter().find(|s| s.name == "Drawing").unwrap();
    assert_eq!((drawing.rows, drawing.cols), (2, 2));
    assert_eq!(drawing.tab_color.as_deref(), Some("#7030A0"));

    let print = book.info.sheets.iter().find(|s| s.name == "Print").unwrap();
    assert_eq!((print.rows, print.cols), (40, 12));
    assert_eq!(print.state.view.as_deref(), Some("pageBreakPreview"));

    let icons = book.info.sheets.iter().find(|s| s.name == "Icons").unwrap();
    assert_eq!((icons.rows, icons.cols), (11, 17));

    let merged = book.info.sheets.iter().find(|s| s.name == "MergedFilter").unwrap();
    assert_eq!((merged.rows, merged.cols), (21, 5));

    let combos = book.info.sheets.iter().find(|s| s.name == "Combos").unwrap();
    assert_eq!((combos.rows, combos.cols), (27, 12));

    let formulas = book.info.sheets.iter().find(|s| s.name == "Formulas").unwrap();
    assert_eq!((formulas.rows, formulas.cols), (63, 5));
}

/// Ctrl+A's first stage. Checked against the invariants rather than one
/// document's shape, since the sample is the only workbook a test may open.
#[test]
fn evaluates_the_formulas_sheet() {
    let Some(mut book) = sample() else { return };
    book.layout("Formulas").expect("the formulas layout should load");
    let rows = book
        .cells("Formulas", 2, 0, 61, 3)
        .expect("the formulas sheet should read");
    let mut checked = 0;
    for row in &rows {
        let label = row[0].text.as_str();
        if label.is_empty() {
            continue;
        }
        // The sheet puts the formula in B and the value the engine should
        // produce in C, so the whole block checks itself.
        assert_eq!(row[1].text, row[2].text, "{label}");
        checked += 1;
    }
    assert_eq!(checked, 61, "every formula row should be checked");

    let cell_text = |label: &str| -> &str {
        rows.iter()
            .find(|row| row[0].text == label)
            .map(|row| row[1].text.as_str())
            .unwrap_or_else(|| panic!("{label} should be in the sheet"))
    };
    assert_eq!(cell_text("cross sheet"), "1");
    assert_eq!(cell_text("whole column"), "15");
    assert_eq!(cell_text("COUNTBLANK"), "5");
    // Error values are left blank by the viewer's own convention.
    let divide = rows.iter().find(|row| row[0].text == "divide by zero").unwrap();
    assert_eq!(divide[1].kind, "empty");
}

#[test]
fn a_current_region_is_bounded_by_blank_rows_and_columns() {
    let Some(mut book) = sample() else { return };
    for sheet in ["Summary", "Logic", "History"] {
        for (row, col) in [(0, 0), (2, 1), (17, 3), (500, 0), (11999, 3)] {
            let region = book.current_region(sheet, row, col).expect("sheet exists");
            assert!(region.rows >= 1 && region.cols >= 1, "{sheet}");
            // The cell asked about is inside what came back.
            assert!(
                row >= region.row && row < region.row + region.rows,
                "{sheet}: row {row} outside {region:?}"
            );
            assert!(
                col >= region.col && col < region.col + region.cols,
                "{sheet}: col {col} outside {region:?}"
            );

            // An empty reply means the position is off the stored range,
            // which is the scan's own boundary rather than a blank cell.
            let mut blank = |r: u32, c: u32| -> Option<bool> {
                let line = book.cells(sheet, r, c, 1, 1).ok()?.pop()?;
                Some(line.into_iter().next()?.kind == "empty")
            };
            // A region ends where a wholly blank row or column begins, which
            // is the whole point of it — an arbitrary rectangle would not.
            if region.row > 0 {
                for c in region.col..region.col + region.cols {
                    if let Some(empty) = blank(region.row - 1, c) {
                        assert!(empty, "{sheet}: ({},{c}) above the region is not blank", region.row - 1);
                    }
                }
            }
            if region.col > 0 {
                for r in region.row..region.row + region.rows {
                    if let Some(empty) = blank(r, region.col - 1) {
                        assert!(
                            empty,
                            "{sheet}: ({r},{}) before the region is not blank",
                            region.col - 1
                        );
                    }
                }
            }
            for c in region.col..region.col + region.cols {
                if let Some(empty) = blank(region.row + region.rows, c) {
                    assert!(
                        empty,
                        "{sheet}: ({},{c}) below the region is not blank",
                        region.row + region.rows
                    );
                }
            }
        }
    }
}

#[test]
fn reads_cells_by_offset_and_keeps_numbers_typed() {
    let Some(mut book) = sample() else { return };

    // Row 0 is the merged title, so the header row is row 1.
    let title = book.cells("Summary", 0, 0, 1, 1).unwrap();
    assert_eq!(title[0][0].text, "Summary");

    let head = book.cells("Summary", 1, 0, 2, 2).unwrap();
    assert_eq!(head[0][0].text, "項目");
    assert_eq!(head[0][1].text, "内容");
    assert_eq!(head[1][1].text, "サンプル機能A");

    // Row 0 holds the header, so row 3 is the record whose "行" is 3.
    let logic = book.cells("Logic", 3, 0, 1, 4).unwrap();
    assert_eq!(logic[0][0].kind, "number");
    assert_eq!(logic[0][0].text, "3");
    assert_eq!(logic[0][1].text, "Step 3");
    assert_eq!(logic[0][2].text, "処理説明 3");
    assert_eq!(logic[0][3].kind, "number");
    assert_eq!(logic[0][3].text, "4.5");
}

/// A one-sheet book whose content starts at B2 rather than A1.
///
/// calamine positions its range at the first used cell while the grid
/// addresses cells by their place on the sheet, so this is the shape where
/// those two conventions come apart. Every other fixture here starts at
/// A1, which is why none of them caught it.
fn offset_sample() -> Book {
    let range: Range<Data> = Range::from_sparse(vec![
        calamine::Cell::new((1, 1), Data::String("先頭".to_owned())),
        calamine::Cell::new((2, 1), Data::String("次".to_owned())),
    ]);
    let origin = range.start().unwrap_or((0, 0));
    let (rows, cols) = range.get_size();
    Book {
        info: WorkbookInfo {
            path: "fixture".to_owned(),
            file_name: "fixture".to_owned(),
            theme_colors: Vec::new(),
            sheets: vec![SheetInfo {
                name: "Sheet1".to_owned(),
                rows: rows as u32,
                cols: cols as u32,
                tab_color: None,
                hidden: false,
                print_area: false,
                state: layout::SheetState::default(),
            }],
        },
        sheets: HashMap::from([("Sheet1".to_owned(), Sheet { range, origin })]),
        layouts: HashMap::new(),
        layout_cache: layout::Cache::default(),
        recalculate: false,
    }
}

#[test]
fn addresses_cells_where_the_grid_draws_them_not_where_the_range_starts() {
    let mut book = offset_sample();

    // B2 is row 1, column 1, so the window comes back with it in slot
    // [1][1] — adding the range's origin put it in [0][0], one row up and
    // one column left of the styling that belonged to it.
    let block = book.cells("Sheet1", 0, 0, 4, 2).unwrap();
    assert_eq!(block[0][0].text, "");
    assert_eq!(block[1][1].text, "先頭");
    assert_eq!(block[2][1].text, "次");

    // Asking for one cell by its own address finds it.
    let cell = book.cells("Sheet1", 1, 1, 1, 1).unwrap();
    assert_eq!(cell[0][0].text, "先頭");

    // And a hit points at the cell it was found in.
    let hits = book.search(None, &Matcher::new("次", true, true, false));
    assert_eq!((hits[0].row, hits[0].col), (2, 1));
}

/// A small sheet whose content starts at A3 and reaches column D, with a
/// blank row splitting column A in two — the shapes Ctrl+arrow has to get
/// right, including the blank area past the data it can be pressed from.
fn gapped_sheet() -> Book {
    let holds = [(2u32, 0u32), (3, 0), (4, 0), (6, 0), (7, 0), (8, 0), (8, 3)];
    let range: Range<Data> = Range::from_sparse(
        holds
            .into_iter()
            .map(|(row, col)| calamine::Cell::new((row, col), Data::String("x".to_owned())))
            .collect(),
    );
    let origin = range.start().unwrap_or((0, 0));
    let (rows, cols) = range.get_size();
    Book {
        info: WorkbookInfo {
            path: "fixture".to_owned(),
            file_name: "fixture".to_owned(),
            theme_colors: Vec::new(),
            sheets: vec![SheetInfo {
                name: "Sheet1".to_owned(),
                rows: rows as u32,
                cols: cols as u32,
                tab_color: None,
                hidden: false,
                print_area: false,
                state: layout::SheetState::default(),
            }],
        },
        sheets: HashMap::from([("Sheet1".to_owned(), Sheet { range, origin })]),
        layouts: HashMap::new(),
        layout_cache: layout::Cache::default(),
        recalculate: false,
    }
}

#[test]
#[ignore]
fn dump_edges() {
    let Ok(path) = std::env::var("SHEETLENS_XLSX") else {
        return;
    };
    let book = load(&path).expect("workbook should load");
    let sheet = std::env::var("SHEETLENS_SHEET").unwrap_or_else(|_| "Sheet1".into());
    for info in &book.info.sheets {
        println!("sheet {} {}x{}", info.name, info.rows, info.cols);
    }
    let stored = &book.sheets[&sheet];
    let (height, width) = stored.range.get_size();
    let (origin_row, origin_col) = stored.origin;
    let end_row = origin_row as i64 + height as i64;
    let end_col = origin_col as i64 + width as i64;

    // Spread over the used range and a little past both of its edges: the
    // blank area beyond the data is where a jump inwards has to work from.
    let spread = |from: i64, to: i64| -> Vec<u32> {
        let mut out = vec![from, from + 1, to - 1, to, to + 1, to + 3];
        for i in 0..6 {
            out.push(from + (to - from) * i / 5);
        }
        out.into_iter().filter(|v| *v >= 0).map(|v| v as u32).collect()
    };
    let rows = spread(origin_row as i64, end_row);
    let cols = spread(origin_col as i64, end_col);
    for r in &rows {
        for c in &cols {
            println!("P {r} {c}");
        }
    }
    for r in &rows {
        for c in &cols {
            for dir in ["up", "down", "left", "right"] {
                match book.edge_cell(&sheet, *r, *c, dir).expect("sheet exists") {
                    Some(pos) => println!("R {r} {c} {dir} {} {}", pos.row, pos.col),
                    None => println!("R {r} {c} {dir} - -"),
                }
            }
        }
    }
}

#[test]
fn ctrl_arrow_is_the_edge_of_the_run_then_the_next_cell_past_a_gap() {
    let book = gapped_sheet();
    let sheet = "Sheet1";
    let at = |row, col| CellPos { row, col };

    // From inside a run it is the last filled cell before the blank one: the
    // end of the *run*, which the probe against Excel's own `Range.End`
    // confirms — from A1 of `A1:A5` it is A5, not the A10 that lies beyond
    // the following gap.
    assert_eq!(book.edge_cell(sheet, 2, 0, "down"), Ok(Some(at(4, 0))));
    // Standing on the last cell of a run, the next press leaves it for the
    // top of the one past the gap rather than staying put.
    assert_eq!(book.edge_cell(sheet, 4, 0, "down"), Ok(Some(at(6, 0))));
    assert_eq!(book.edge_cell(sheet, 5, 0, "down"), Ok(Some(at(6, 0))));
    // From the gap itself, the nearest cell either way.
    assert_eq!(book.edge_cell(sheet, 5, 0, "up"), Ok(Some(at(4, 0))));
    assert_eq!(book.edge_cell(sheet, 6, 0, "up"), Ok(Some(at(4, 0))));
    // The far end of the lower run, asked upwards, is its own top.
    assert_eq!(book.edge_cell(sheet, 7, 0, "up"), Ok(Some(at(6, 0))));
    // Above the data, and still on the sheet: the nearest filled cell below
    // is the data's own top. A walk bounded by the range's near edge cannot
    // answer this — its first step lands outside the range altogether.
    assert_eq!(book.edge_cell(sheet, 0, 0, "down"), Ok(Some(at(2, 0))));
    assert_eq!(book.edge_cell(sheet, 1, 0, "up"), Ok(None));
    assert_eq!(book.edge_cell(sheet, 8, 0, "down"), Ok(None));

    // Left from the blank columns past the data crosses C and B to reach D,
    // which is what a walk that stopped at the range's own edge got wrong:
    // it gave up at once and left the grid to fall back to column A. Excel
    // answers the same shape as B1 — `D1.End(xlToLeft)` on the probe sheet.
    assert_eq!(book.edge_cell(sheet, 8, 4, "left"), Ok(Some(at(8, 3))));
    assert_eq!(book.edge_cell(sheet, 8, 7, "left"), Ok(Some(at(8, 3))));
    // A filled cell whose neighbour is blank leaves its own run for the
    // nearest cell beyond the gap, rather than flying to the sheet's edge.
    assert_eq!(book.edge_cell(sheet, 8, 3, "left"), Ok(Some(at(8, 0))));
    // Across a row whose only content is at column A.
    assert_eq!(book.edge_cell(sheet, 2, 4, "left"), Ok(Some(at(2, 0))));
    // Nothing to the right of the data at all, so the walk ends there and
    // the caller answers with the sheet's own last column.
    assert_eq!(book.edge_cell(sheet, 8, 3, "right"), Ok(None));
    assert_eq!(book.edge_cell(sheet, 2, 0, "right"), Ok(None));
}

#[test]
fn paging_clamps_at_the_last_row() {
    let Some(mut book) = sample() else { return };
    let tail = book.cells("History", 2, 0, 128, 32).unwrap();
    assert_eq!(tail.len(), 1);
    assert_eq!(tail[0][2].text, "サンプル日付項目 の条件を追加");
}

#[test]
fn search_covers_japanese_text_across_sheets() {
    let Some(book) = sample() else { return };
    let hits = book.search(None, &Matcher::new("サンプル日付項目", false, false, false));
    assert!(hits.iter().any(|h| h.sheet == "Query"));
    assert!(hits.iter().any(|h| h.sheet == "History"));

    let scoped = book.search(Some("History"), &Matcher::new("サンプル日付項目", false, false, false));
    assert!(scoped.iter().all(|h| h.sheet == "History"));

    assert!(book.search(None, &Matcher::new("", false, false, false)).is_empty());
}

/// The pattern mode: a match anywhere unless the whole-cell switch asks for
/// one covering the value, case folded unless the case switch says not to,
/// and a pattern the engine refuses simply finds nothing.
#[test]
fn search_regex_reads_patterns() {
    let Some(book) = sample() else { return };
    let loose = book.search(Some("Query"), &Matcher::new("0400", false, false, true));
    assert!(loose.iter().any(|hit| hit.text == "TBL_0400"));

    let anchored = book.search(Some("Query"), &Matcher::new("0400", false, true, true));
    assert!(anchored.is_empty());

    let folded = book.search(Some("Query"), &Matcher::new("tbl_0399", false, false, true));
    assert!(folded.iter().any(|hit| hit.text == "TBL_0399"));
    let exact = book.search(Some("Query"), &Matcher::new("tbl_0399", true, false, true));
    assert!(exact.is_empty());

    assert!(
        book.search(Some("Query"), &Matcher::new("(", false, false, true))
            .is_empty()
    );
}

/// A hidden sheet is not searched. Excel cannot put the cursor on one — the
/// sheet cannot even be activated — and a hit is exactly a place the grid is
/// about to go.
#[test]
fn search_leaves_the_hidden_sheets_alone() {
    let range = |text: &str| -> Range<Data> {
        Range::from_sparse(vec![calamine::Cell::new((0, 0), Data::String(text.to_owned()))])
    };
    let info = |name: &str, hidden: bool| SheetInfo {
        name: name.to_owned(),
        rows: 1,
        cols: 1,
        tab_color: None,
        hidden,
        print_area: false,
        state: layout::SheetState::default(),
    };
    let book = Book {
        info: WorkbookInfo {
            path: "fixture".to_owned(),
            file_name: "fixture".to_owned(),
            theme_colors: Vec::new(),
            sheets: vec![info("表示", false), info("非表示", true)],
        },
        sheets: HashMap::from([
            (
                "表示".to_owned(),
                Sheet {
                    range: range("さがす"),
                    origin: (0, 0),
                },
            ),
            (
                "非表示".to_owned(),
                Sheet {
                    range: range("さがす"),
                    origin: (0, 0),
                },
            ),
        ]),
        layouts: HashMap::new(),
        layout_cache: layout::Cache::default(),
        recalculate: false,
    };

    let hits = book.search(None, &Matcher::new("さがす", false, false, false));
    assert_eq!(hits.len(), 1);
    assert_eq!(hits[0].sheet, "表示");
    // Named outright it is still not read: the search panel can be pointed
    // at a sheet, and the answer is not a cursor on a hidden one.
    assert!(
        book.search(Some("非表示"), &Matcher::new("さがす", false, false, false))
            .is_empty()
    );
}

/// The "Query" sheet's autofilter covers A1:E401, so data rows are 1..=400.
fn query_scope(criteria: &[(u32, Vec<String>)]) -> FilterScope<'_> {
    FilterScope {
        sheet: "Query",
        first_row: 1,
        last_row: 400,
        criteria,
    }
}

#[test]
fn lists_distinct_column_values_by_frequency() {
    let Some(book) = sample() else { return };

    let values = book.column_values(&query_scope(&[]), 4, None, 50).unwrap();
    let flagged = values
        .iter()
        .find(|entry| entry.value == "要確認")
        .expect("要確認 should appear");
    // Every 11th row, 11..=396.
    assert_eq!(flagged.count, 36);

    let filtered = book.column_values(&query_scope(&[]), 4, Some("要確"), 50).unwrap();
    assert_eq!(filtered.len(), 1);
    assert_eq!(filtered[0].value, "要確認");
}

#[test]
fn column_values_follow_the_other_columns_filters() {
    let Some(book) = sample() else { return };
    let criteria = [(4, vec!["要確認".to_owned()])];

    // Another column lists only the rows the filter leaves — 36 of them.
    let ids = book.column_values(&query_scope(&criteria), 0, None, 500).unwrap();
    assert_eq!(ids.iter().map(|entry| entry.count).sum::<u32>(), 36);

    // The filtered column keeps its own full list: its criterion is how the
    // list gets changed, so it must not narrow it.
    let own = book.column_values(&query_scope(&criteria), 4, None, 50).unwrap();
    let flagged = own
        .iter()
        .find(|entry| entry.value == "要確認")
        .expect("要確認 should appear");
    assert_eq!(flagged.count, 36);
    assert!(own.len() > 1, "the column's other values stay reachable");
}

#[test]
fn filters_rows_by_column_value() {
    let Some(book) = sample() else { return };

    let matching = book
        .filter_rows(&query_scope(&[(4, vec!["要確認".to_owned()])]), 1000)
        .unwrap();
    assert_eq!(matching.len(), 36);
    assert_eq!(matching[0], 11);
    assert_eq!(matching[35], 396);

    // An empty criterion list matches every row in range.
    let all = book.filter_rows(&query_scope(&[]), 1000).unwrap();
    assert_eq!(all.len(), 400);

    // Two criteria must both hold, so nothing survives here.
    let none = book
        .filter_rows(
            &query_scope(&[(4, vec!["要確認".to_owned()]), (0, vec!["999".to_owned()])]),
            1000,
        )
        .unwrap();
    assert!(none.is_empty());
}

/// The formulas a file leaves for Excel to work out: values are read off
/// the cells around them, one is built on another, and a pair that names
/// each other stops instead of running forever.
#[test]
fn works_out_the_formulas_the_file_left_for_excel() {
    let range: Range<Data> = Range::from_sparse(vec![
        calamine::Cell::new((0, 0), Data::Float(2.0)),
        calamine::Cell::new((1, 0), Data::Float(3.0)),
        calamine::Cell::new((4, 0), Data::String("x".to_owned())),
    ]);
    let origin = range.start().unwrap_or((0, 0));
    let mut layout = SheetLayout::empty();
    layout.rows = 6;
    layout.cols = 3;
    layout.formulas.insert((0, 1), "SUM(A1:A2)".to_owned());
    layout.formulas.insert((1, 1), "B1*2".to_owned());
    layout.formulas.insert((2, 1), "COUNTA(A1:A3)".to_owned());
    layout.formulas.insert((3, 1), "IF(A1>1,\"big\",\"small\")".to_owned());
    // A cell that holds nothing counts as zero in arithmetic, as it does in
    // Excel.
    layout.formulas.insert((4, 1), "A3+1".to_owned());
    // Two cells that name each other.
    layout.formulas.insert((0, 2), "C2+1".to_owned());
    layout.formulas.insert((1, 2), "C1+1".to_owned());
    // A formula that points at an empty cell shows a zero, while one that
    // works out to an empty string shows nothing.
    layout.formulas.insert((5, 1), "A3".to_owned());
    layout.formulas.insert((5, 0), "\"\"".to_owned());
    let mut book = Book {
        info: WorkbookInfo {
            path: "fixture".to_owned(),
            file_name: "fixture".to_owned(),
            theme_colors: Vec::new(),
            sheets: vec![SheetInfo {
                name: "Sheet1".to_owned(),
                rows: 6,
                cols: 3,
                tab_color: None,
                hidden: false,
                print_area: false,
                state: layout::SheetState::default(),
            }],
        },
        sheets: HashMap::from([("Sheet1".to_owned(), Sheet { range, origin })]),
        layouts: HashMap::from([("Sheet1".to_owned(), layout)]),
        layout_cache: layout::Cache::default(),
        recalculate: false,
    };
    let cells = book.cells("Sheet1", 0, 0, 6, 3).unwrap();
    assert_eq!(cells[0][1].text, "5", "SUM over A1:A2");
    assert_eq!(cells[1][1].text, "10", "B1*2, read off the formula above");
    assert_eq!(cells[2][1].text, "2", "COUNTA counts what holds a value");
    assert_eq!(cells[3][1].text, "big", "a text result shows its text");
    assert_eq!(cells[4][1].text, "1", "a blank counts as zero");
    assert_eq!(cells[0][2].kind, "empty", "a cycle stops");
    assert_eq!(cells[1][2].kind, "empty", "a cycle stops");
    assert_eq!(cells[5][1].text, "0", "a reference to an empty cell is a zero");
    assert_eq!(cells[5][0].kind, "empty", "an empty string draws nothing");
}

/// Measured from Excel (`probe-fill.ps1`): `$` on the left, the number on
/// the right, and the spaces between scaled to the column's width.
#[test]
fn fills_a_cell_to_its_width_the_way_excel_does() {
    let base = " $1,234.50 ".to_owned();
    let filled = |spaces: usize| format!(" ${}1,234.50 ", " ".repeat(spaces));
    assert_eq!(
        fill_text(base.clone(), &[(2, ' ')], Some(14.625), Some("MS PGothic")),
        filled(8)
    );
    assert_eq!(
        fill_text(base.clone(), &[(2, ' ')], Some(20.625), Some("MS PGothic")),
        filled(17)
    );
    assert_eq!(
        fill_text(base.clone(), &[(2, ' ')], Some(40.625), Some("MS PGothic")),
        filled(49)
    );
    assert_eq!(
        fill_text(base.clone(), &[(2, ' ')], Some(14.625), Some("Calibri")),
        filled(16)
    );
    assert_eq!(
        fill_text(base.clone(), &[(2, ' ')], Some(20.625), Some("Calibri")),
        filled(32)
    );
    assert_eq!(fill_text(base, &[(2, ' ')], Some(40.625), Some("Calibri")), filled(85));
}

/// A workbook that recalculates at open does not show the values cached
/// beside its formulas: Excel works every formula out again when it opens
/// it, and the cached values are the ones its author knew were stale.
#[test]
fn a_workbook_that_recalculates_ignores_the_values_it_cached() {
    let range: Range<Data> = Range::from_sparse(vec![
        calamine::Cell::new((0, 0), Data::Float(2.0)),
        calamine::Cell::new((0, 1), Data::Float(99.0)),
    ]);
    let origin = range.start().unwrap_or((0, 0));
    let mut layout = SheetLayout::empty();
    layout.rows = 1;
    layout.cols = 2;
    layout.formulas.insert((0, 1), "A1*10".to_owned());
    let mut book = Book {
        info: WorkbookInfo {
            path: "fixture".to_owned(),
            file_name: "fixture".to_owned(),
            theme_colors: Vec::new(),
            sheets: vec![SheetInfo {
                name: "Sheet1".to_owned(),
                rows: 1,
                cols: 2,
                tab_color: None,
                hidden: false,
                print_area: false,
                state: layout::SheetState::default(),
            }],
        },
        sheets: HashMap::from([("Sheet1".to_owned(), Sheet { range, origin })]),
        layouts: HashMap::from([("Sheet1".to_owned(), layout)]),
        layout_cache: layout::Cache::default(),
        recalculate: true,
    };
    let cells = book.cells("Sheet1", 0, 0, 1, 2).unwrap();
    assert_eq!(cells[0][1].text, "20", "the formula, not the 99 the file cached");

    // The same cells read as an ordinary workbook keep the cached value.
    book.recalculate = false;
    let cells = book.cells("Sheet1", 0, 0, 1, 2).unwrap();
    assert_eq!(cells[0][1].text, "99");
}
