use super::*;

/// Turns one row's styled cells into runs and files them.
///
/// Sorted and merged exactly as the whole-sheet pass this replaced did: adjacent
/// columns sharing a style become one run, and the sort is what keeps the runs
/// ordered when a file writes its cells out of order. Only that row is held, so
/// nothing here scales with the sheet.
pub fn collect_runs(layout: &mut SheetLayout, row: u32, cells: &mut Vec<(u32, u32)>) {
    if cells.is_empty() {
        return;
    }
    cells.sort_unstable();
    let mut runs: Vec<[u32; 3]> = Vec::with_capacity(cells.len());
    for &(col, style) in cells.iter() {
        match runs.last_mut() {
            Some(last) if last[2] == style && last[1] + 1 == col => last[1] = col,
            _ => runs.push([col, col, style]),
        }
    }
    layout.cell_runs.insert(row, runs);
    cells.clear();
}

/// How many rows an autofilter covers, measured the way Excel measures it.
///
/// What the file stores is where the filter starts — very often its header row
/// alone. Excel opens it over the rows below that continue the table: it walks
/// down one row at a time from the row after the reference and stops at the
/// first row with no value in any of the reference's columns. Only values
/// count — a blank cell with a fill is still blank to it — and it never widens
/// the columns or reaches back up.
///
/// Measured 2026-11-05 against Excel itself, on a WBS whose stored reference
/// was `O4:ET4` and whose open filter was `O4:ET82`, plus ten probe workbooks
/// for the edges.
pub fn filter_rows(filled: &HashMap<u32, (u32, u32)>, filter: &AutoFilter) -> u32 {
    // A blank row ends the table. A reference that already spans one keeps the
    // rows it names and does not reach the data below it.
    let end_col = filter.col + filter.cols;
    let mut row = filter.row + filter.rows;
    while let Some((first, last)) = filled.get(&row) {
        if *first < end_col && *last >= filter.col {
            row += 1;
        } else {
            break;
        }
    }
    row - filter.row
}

pub fn parse_sheet<R: BufRead>(
    reader: R,
    styles: &Styles,
    rich: &[Option<Vec<RichRun>>],
) -> Result<SheetLayout, String> {
    let mut xml = XmlReader::from_reader(reader);
    let mut layout = SheetLayout::empty();
    let mut buf = Vec::new();
    let mut filter_col: Option<u32> = None;
    // `<autoFilter>` is not only the sheet's own: a custom view carries the
    // filter it was saved with, and an extension block can too. The schema puts
    // the sheet's own before either of those, but they were each overwriting it
    // as they went past, so the last one won — a WBS whose filter is `M1:FC66`
    // got the row a saved view had been looking at instead, and its filter
    // button landed seven rows down. Counting the nesting is what tells them
    // apart.
    let mut borrowed_filters: u32 = 0;
    let mut declared_default_col: Option<f64> = None;
    let mut base_col_width: Option<f64> = None;
    let mut declared_default_row: Option<f64> = None;
    // Outline groups: the level each row sits at, and where a closed group's
    // summary row is. Collected as the sheet streams; the renderer turns them
    // into bands and buttons.
    let mut outline_rows: Vec<OutlineRow> = Vec::new();
    let mut outline_cols: Vec<OutlineCol> = Vec::new();
    let mut outline_summary_below = true;
    let mut outline_summary_right = true;
    let mut extent_rows: u32 = 0;
    let mut extent_cols: u32 = 0;
    // Distinct styles seen so far, so each is stored once.
    let mut style_ids: HashMap<CellStyle, u32> = HashMap::new();
    // Runs are built one row at a time as the sheet streams past, so nothing is
    // held for the sheet as a whole and the buffer never holds more than the row
    // being read. The whole-sheet map this replaces could promise neither, which
    // is why it needed a cap — and the cap silently dropped the style of every
    // cell past it, which on a document that fills its sheet means the borders
    // from that row down.
    let mut pending_row: u32 = u32::MAX;
    let mut pending: Vec<(u32, u32)> = Vec::new();
    // Cells only carry a size when their font differs from this.
    let default_font_px = styles
        .fonts
        .first()
        .and_then(|font| font.size_pt)
        .map(points_to_font_px)
        .unwrap_or_else(|| points_to_font_px(STOCK_FONT_PT));

    // The cell whose shared string is streaming past, and whether its `<v>` is
    // the thing the text now belongs to. A rich-text cell is identified by the
    // shared-string index in that value, not by the text it spells out.
    let mut rich_cell: Option<(u32, u32)> = None;
    let mut in_cell_value = false;
    // Rows holding a value, and the columns each contains one in. Excel widens
    // an autofilter's range over them once the sheet has been read; a row with
    // no entry here is one with nothing in it at all.
    let mut filled_rows: HashMap<u32, (u32, u32)> = HashMap::new();
    // Whether the text streaming past is an inline string's own content.
    let mut in_cell_text = false;

    // The rule being read, and which of its `<formula1>`/`<formula2>` the text
    // now belongs to — the formulas are element text, not attributes.
    let mut validation: Option<DataValidation> = None;
    let mut formula_slot: Option<u8> = None;

    // Which `<brk>` list is being read. Both carry bare `<brk>` children, so
    // the container is the only thing that says whether an id names a row or a
    // column.
    let mut in_row_breaks = false;
    let mut in_col_breaks = false;

    // The cell being read, and whether anything has said it holds a value.
    let mut cell_place: Option<(u32, u32)> = None;
    let mut cell_start = false;
    let mut cell_value_seen = false;
    // The formula the cell states. A generator that leaves `<v/>` empty hands
    // the viewer a formula and nothing to draw; the formula is kept either way.
    let mut cell_formula: Option<String> = None;
    let mut in_cell_formula = false;
    // A shared formula states its text on the first cell of a run; the cells
    // after it name the run by `si` and state nothing else. The run is filled
    // in once the sheet has been read, since a sibling may be seen first.
    let mut shared_formulas: HashMap<u32, ((u32, u32), String)> = HashMap::new();
    let mut shared_siblings: Vec<((u32, u32), u32)> = Vec::new();
    let mut cell_shared_si: Option<u32> = None;

    loop {
        buf.clear();
        let event = xml.read_event_into(&mut buf);
        // Whether the tag that arrives closes itself. A `<v/>` carries no value
        // and an `<f/>` states no formula — only its `si` for a shared one —
        // and neither gets an end tag to tell us so later.
        let self_closed = matches!(&event, Ok(Event::Empty(_)));
        match event {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"sheetFormatPr" => {
                        declared_default_col = attr(&element, b"defaultColWidth").and_then(|v| v.parse::<f64>().ok());
                        base_col_width = attr(&element, b"baseColWidth").and_then(|v| v.parse::<f64>().ok());
                        declared_default_row = attr(&element, b"defaultRowHeight").and_then(|v| v.parse::<f64>().ok());
                    }
                    // Which side of a group its summary row sits on. The
                    // defaults are below and right; Excel writes the attribute
                    // only when the author asked for the other side.
                    b"outlinePr" => {
                        outline_summary_below = flag_attr(&element, b"summaryBelow").unwrap_or(true);
                        outline_summary_right = flag_attr(&element, b"summaryRight").unwrap_or(true);
                    }
                    b"sheetView" => {
                        // Absent means the default, which is on.
                        if let Some(value) = attr(&element, b"showGridLines") {
                            layout.show_grid_lines = value != "0" && value != "false";
                        }
                        if let Some(value) = attr(&element, b"showRowColHeaders") {
                            layout.show_headings = value != "0" && value != "false";
                        }
                        // Where the sheet is left: Excel opens it at this zoom
                        // and scrolled to this cell, not at 100% and A1.
                        if let Some(value) = attr(&element, b"zoomScale").and_then(|v| v.parse::<u16>().ok()) {
                            layout.zoom_scale = Some(value);
                        }
                        if let Some((row, col)) = attr(&element, b"topLeftCell").and_then(|cell| parse_cell(&cell)) {
                            layout.view_top_left = Some([row, col]);
                        }
                    }
                    // A frozen view holds the rows above the split and the
                    // columns to its left still while the rest scrolls. The
                    // split counts are authoritative; `topLeftCell` names the
                    // scrolling region's first cell, which is the same count
                    // when a writer leaves them out.
                    //
                    // Each custom sheet view keeps a pane of its own, and those
                    // are somebody's saved views rather than the one the file
                    // opens at — a workbook of thirteen of them left the grid
                    // frozen and scrolled to the last one's corner.
                    b"pane" => {
                        if borrowed_filters == 0 {
                            let state = attr(&element, b"state").unwrap_or_else(|| "split".to_owned());
                            if state == "frozen" || state == "frozenSplit" {
                                let split = |name: &[u8]| {
                                    attr(&element, name)
                                        .and_then(|value| value.parse::<u32>().ok())
                                        .unwrap_or(0)
                                };
                                layout.frozen_rows = split(b"ySplit");
                                layout.frozen_cols = split(b"xSplit");
                                if layout.frozen_rows == 0 && layout.frozen_cols == 0 {
                                    if let Some((row, col)) =
                                        attr(&element, b"topLeftCell").and_then(|cell| parse_cell(&cell))
                                    {
                                        layout.frozen_rows = row;
                                        layout.frozen_cols = col;
                                    }
                                }
                                // A frozen pane's `topLeftCell` is the scrolling
                                // region's first cell — where the sheet is left.
                                if let Some((row, col)) =
                                    attr(&element, b"topLeftCell").and_then(|cell| parse_cell(&cell))
                                {
                                    layout.view_top_left = Some([row, col]);
                                }
                            } else if state == "split" {
                                // A split pane's `xSplit`/`ySplit` are positions
                                // in 1/20 pt, not counts; the renderer turns
                                // them into a column and row boundary.
                                let twips = |name: &[u8]| {
                                    attr(&element, name)
                                        .and_then(|value| value.parse::<f64>().ok())
                                        .unwrap_or(0.0)
                                };
                                let x = twips(b"xSplit");
                                let y = twips(b"ySplit");
                                if x > 0.0 || y > 0.0 {
                                    layout.split = Some(SplitPane {
                                        x_twips: x,
                                        y_twips: y,
                                        top_left: attr(&element, b"topLeftCell")
                                            .and_then(|cell| parse_cell(&cell))
                                            .map(|(row, col)| [row, col]),
                                    });
                                }
                            }
                        }
                    }
                    // How the sheet prints. Page Break Preview draws from
                    // this: the paper decides how many columns fit across,
                    // the margins how much of it may be used, and the manual
                    // breaks where a page ends regardless.
                    b"pageMargins" => {
                        let m = &mut layout.page_setup.margins;
                        if let Some(v) = num_attr(&element, b"left") {
                            m.left = v;
                        }
                        if let Some(v) = num_attr(&element, b"right") {
                            m.right = v;
                        }
                        if let Some(v) = num_attr(&element, b"top") {
                            m.top = v;
                        }
                        if let Some(v) = num_attr(&element, b"bottom") {
                            m.bottom = v;
                        }
                        if let Some(v) = num_attr(&element, b"header") {
                            m.header = v;
                        }
                        if let Some(v) = num_attr(&element, b"footer") {
                            m.footer = v;
                        }
                    }
                    b"pageSetup" => {
                        let setup = &mut layout.page_setup;
                        if let Some(v) = attr(&element, b"paperSize").and_then(|v| v.parse::<u16>().ok()) {
                            setup.paper_size = v;
                        }
                        if let Some(v) = attr(&element, b"orientation") {
                            setup.landscape = v == "landscape";
                        }
                        if let Some(v) = attr(&element, b"scale").and_then(|v| v.parse::<u16>().ok()) {
                            setup.scale = v;
                        }
                        if let Some(v) = attr(&element, b"fitToWidth").and_then(|v| v.parse::<u16>().ok()) {
                            setup.fit_to_width = v;
                        }
                        if let Some(v) = attr(&element, b"fitToHeight").and_then(|v| v.parse::<u16>().ok()) {
                            setup.fit_to_height = v;
                        }
                        setup.page_order_over_then_down =
                            attr(&element, b"pageOrder").as_deref() == Some("overThenDown");
                    }
                    // What turns `scale` off: fit-to-page lives on
                    // `<pageSetUpPr>` under `<sheetPr>`, not on `<pageSetup>`.
                    b"pageSetUpPr" => {
                        layout.page_setup.fit_to_page = flag_attr(&element, b"fitToPage").unwrap_or(false);
                    }
                    b"printOptions" => {
                        let options = &mut layout.page_setup.print_options;
                        options.horizontal_centered = flag_attr(&element, b"horizontalCentered").unwrap_or(false);
                        options.vertical_centered = flag_attr(&element, b"verticalCentered").unwrap_or(false);
                        options.headings = flag_attr(&element, b"headings").unwrap_or(false);
                        options.grid_lines = flag_attr(&element, b"gridLines").unwrap_or(false);
                    }
                    b"rowBreaks" => in_row_breaks = true,
                    b"colBreaks" => in_col_breaks = true,
                    // Manual breaks only. Automatic ones are not in the file —
                    // Excel works them out from the paper — and a stale
                    // `man="0"` entry would add a second line where the paper
                    // already breaks.
                    b"brk" if in_row_breaks || in_col_breaks => {
                        if flag_attr(&element, b"man").unwrap_or(false) {
                            if let Some(id) = attr(&element, b"id").and_then(|v| v.parse::<u32>().ok()) {
                                let list = if in_row_breaks {
                                    &mut layout.page_setup.row_breaks
                                } else {
                                    &mut layout.page_setup.col_breaks
                                };
                                list.push(id.saturating_sub(1));
                            }
                        }
                    }
                    b"col" => {
                        let min = attr(&element, b"min").and_then(|v| v.parse::<u32>().ok()).unwrap_or(1);
                        let max = attr(&element, b"max")
                            .and_then(|v| v.parse::<u32>().ok())
                            .unwrap_or(min);
                        if min == 0 || max < min {
                            continue;
                        }
                        let last = max.min(min.saturating_add(MAX_EXPANDED_COLUMNS - 1));

                        // Outline level and the closed-group marker, which
                        // may sit on a column that carries no width at all.
                        let level = attr(&element, b"outlineLevel")
                            .and_then(|v| v.parse::<u8>().ok())
                            .unwrap_or(0)
                            .min(7);
                        let collapsed = flag_attr(&element, b"collapsed").unwrap_or(false);
                        if level > 0 || collapsed {
                            outline_cols.push(OutlineCol {
                                from: min - 1,
                                to: last - 1,
                                level,
                                collapsed,
                            });
                        }

                        // A column run carries its default style in `style`,
                        // which is not the `s` a cell uses.
                        if let Some(index) = attr(&element, b"style").and_then(|v| v.parse::<usize>().ok()) {
                            if let Some(style) = styles.cell_style(index, default_font_px) {
                                let style = intern(&mut layout.styles, &mut style_ids, style);
                                layout.col_styles.push(ColumnStyle {
                                    from: min - 1,
                                    to: last - 1,
                                    style,
                                });
                            }
                        }

                        // Excel writes `width="0"` on a hidden column as well,
                        // so it already takes no room; the flag is what lets the
                        // renderer skip its letter and put a width back if the
                        // reader asks to see it.
                        if attr(&element, b"hidden").is_some_and(|v| v == "1" || v == "true") {
                            for column in min..=last {
                                layout.hidden_cols.push(column - 1);
                            }
                        }

                        let Some(width) = attr(&element, b"width").and_then(|v| v.parse::<f64>().ok()) else {
                            continue;
                        };
                        // A bare `<col min="1" max="16384" width="8.43"/>` just
                        // restates the default; expanding it would be waste.
                        let custom = attr(&element, b"customWidth").is_some_and(|v| v == "1" || v == "true");
                        if max - min + 1 > MAX_EXPANDED_COLUMNS && !custom {
                            continue;
                        }
                        for column in min..=last {
                            layout.col_widths_chars.insert(column - 1, width);
                        }
                    }
                    b"row" => {
                        // Whatever is pending belongs to the row that just ended.
                        collect_runs(&mut layout, pending_row, &mut pending);
                        let Some(row) = attr(&element, b"r").and_then(|v| v.parse::<u32>().ok()) else {
                            continue;
                        };
                        if row == 0 {
                            continue;
                        }
                        // A hidden row keeps no height of its own, so without
                        // this the reader sees a row Excel does not draw at all.
                        if attr(&element, b"hidden").is_some_and(|v| v == "1" || v == "true") {
                            layout.hidden_rows.push(row - 1);
                        }
                        // The row's place in the outline. A detail row carries
                        // the level; the summary row beside a closed group
                        // carries `collapsed` and no level at all.
                        let level = attr(&element, b"outlineLevel")
                            .and_then(|v| v.parse::<u8>().ok())
                            .unwrap_or(0)
                            .min(7);
                        let collapsed = flag_attr(&element, b"collapsed").unwrap_or(false);
                        if level > 0 || collapsed {
                            outline_rows.push(OutlineRow {
                                row: row - 1,
                                level,
                                collapsed,
                            });
                        }
                        // Rows can carry a style for the cells in them that have
                        // none of their own — how a filled row reads as solid.
                        // The id only counts when `customFormat` says so; Excel
                        // writes the flag on every row it styles (10,655 rows
                        // across 40 workbooks, none without it), so this only
                        // tells other writers' output apart.
                        if flag_attr(&element, b"customFormat").unwrap_or(false) {
                            if let Some(index) = attr(&element, b"s").and_then(|v| v.parse::<usize>().ok()) {
                                if let Some(style) = styles.cell_style(index, default_font_px) {
                                    let style = intern(&mut layout.styles, &mut style_ids, style);
                                    layout.row_styles.insert(row - 1, style);
                                }
                            }
                        }
                        if let Some(height) = attr(&element, b"ht").and_then(|v| v.parse::<f64>().ok()) {
                            layout.row_heights_px.insert(row - 1, points_to_px(height));
                        }
                        extent_rows = extent_rows.max(row);
                    }
                    // A cell's value: for a shared string it is the index into
                    // the table, which is what identifies the runs.
                    b"v" => {
                        in_cell_value = rich_cell.is_some();
                        cell_value_seen = true;
                    }
                    // Inline strings carry their text as element content.
                    b"is" => {
                        in_cell_text = true;
                    }
                    // A cell's own formula. A shared one carries `t="shared"`:
                    // the first cell of its run states the text, and the cells
                    // after it are `<f/>` naming the run by `si`.
                    b"f" if cell_place.is_some() => {
                        let shared = attr(&element, b"t").as_deref() == Some("shared");
                        let si = attr(&element, b"si").and_then(|value| value.parse::<u32>().ok());
                        if self_closed {
                            if shared {
                                cell_shared_si = si;
                            }
                        } else {
                            in_cell_formula = true;
                            cell_formula.get_or_insert_with(String::new);
                            if shared {
                                cell_shared_si = si;
                            }
                        }
                    }
                    b"c" => {
                        // Cell display values come from calamine; this pass only
                        // recovers the style, and only when it says something.
                        let Some((row, col)) = attr(&element, b"r").and_then(|r| parse_cell(&r)) else {
                            continue;
                        };
                        cell_place = Some((row, col));
                        cell_value_seen = attr(&element, b"t").as_deref() == Some("str");
                        cell_start = true;
                        cell_formula = None;
                        cell_shared_si = None;
                        // A shared-string cell names its string by number; the
                        // runs are looked up by that number when `<v>` arrives,
                        // because two cells may spell the same text with
                        // different runs.
                        rich_cell = (attr(&element, b"t").as_deref() == Some("s")).then_some((row, col));
                        // The sheet's extent is where its cells are, styled or
                        // not: a conditional format has to reach an unstyled
                        // cell, and it is clamped to this extent.
                        extent_rows = extent_rows.max(row + 1);
                        extent_cols = extent_cols.max(col + 1);
                        let Some(index) = attr(&element, b"s").and_then(|v| v.parse::<usize>().ok()) else {
                            continue;
                        };
                        let Some(style) = styles.cell_style(index, default_font_px) else {
                            continue;
                        };
                        // Rows arrive in order, but a file is free to write its
                        // cells out of order or spread a row over several
                        // elements, so the buffer follows the cell's own row
                        // rather than where the cell appeared.
                        if row != pending_row {
                            collect_runs(&mut layout, pending_row, &mut pending);
                            pending_row = row;
                        }
                        pending.push((col, intern(&mut layout.styles, &mut style_ids, style)));
                    }
                    b"mergeCell" => {
                        if layout.merges.len() >= MAX_MERGES {
                            continue;
                        }
                        if let Some(reference) = attr(&element, b"ref") {
                            if let Some(rect) = parse_range(&reference) {
                                extent_rows = extent_rows.max(rect.row + rect.rows);
                                extent_cols = extent_cols.max(rect.col + rect.cols);
                                layout.merges.push(rect);
                            }
                        }
                    }
                    b"customSheetViews" | b"extLst" => borrowed_filters += 1,
                    b"autoFilter" => {
                        if borrowed_filters == 0 {
                            if let Some(rect) = attr(&element, b"ref").and_then(|r| parse_range(&r)) {
                                layout.auto_filter = Some(AutoFilter {
                                    row: rect.row,
                                    col: rect.col,
                                    rows: rect.rows,
                                    cols: rect.cols,
                                    applied: HashMap::new(),
                                    custom: Vec::new(),
                                    hidden_buttons: Vec::new(),
                                });
                            }
                        }
                    }
                    // The sheet only points at its shapes; the part itself is read
                    // once the sheet's own extent is known.
                    b"drawing" => layout.drawing_rel = attr(&element, b"id"),
                    // Notes live in a legacy VML part, not in the drawing.
                    b"legacyDrawing" => layout.legacy_rel = attr(&element, b"id"),
                    b"filterColumn" => {
                        // A custom sheet view's filter is relative to a range
                        // of its own; reading its columns as this filter's
                        // would hide buttons on columns Excel still shows.
                        let offset = (borrowed_filters == 0)
                            .then(|| attr(&element, b"colId").and_then(|v| v.parse::<u32>().ok()))
                            .flatten();
                        // ECMA-376 defaults `showButton` to true; "0" is the
                        // file saying Excel draws no drop-down on that column
                        // — a merged header's covered columns are written that
                        // way, so only the region's right edge carries one.
                        if let (Some(offset), Some(filter)) = (offset, layout.auto_filter.as_mut()) {
                            let shown = match attr(&element, b"showButton") {
                                Some(value) => value != "0" && value != "false",
                                None => true,
                            };
                            let column = filter.col + offset;
                            if !shown && !filter.hidden_buttons.contains(&column) {
                                filter.hidden_buttons.push(column);
                            }
                        }
                        filter_col = offset;
                    }
                    b"customFilter" => {
                        // A condition — "greater than 20" — rather than a value
                        // list. What it keeps is the file's own cached `hidden`
                        // answer; the column is recorded only so the filter
                        // button draws Excel's funnel instead of its caret.
                        if let (Some(offset), Some(filter)) = (filter_col, layout.auto_filter.as_mut()) {
                            let column = filter.col + offset;
                            if !filter.custom.contains(&column) {
                                filter.custom.push(column);
                            }
                        }
                    }
                    b"filter" => {
                        // `<filter val="…"/>` only carries a value when the file
                        // was saved with that column filtered.
                        if let (Some(offset), Some(value)) = (filter_col, attr(&element, b"val")) {
                            if let Some(filter) = layout.auto_filter.as_mut() {
                                filter.applied.entry(filter.col + offset).or_default().push(value);
                            }
                        }
                    }
                    b"dataValidation" => {
                        let flag = |name: &[u8]| attr(&element, name).is_some_and(|v| v == "1" || v == "true");
                        validation = Some(DataValidation {
                            ranges: attr(&element, b"sqref")
                                .map(|refs| refs.split_whitespace().filter_map(parse_range).collect())
                                .unwrap_or_default(),
                            kind: attr(&element, b"type").unwrap_or_else(|| "none".to_owned()),
                            formula1: None,
                            formula2: None,
                            allow_blank: flag(b"allowBlank"),
                            // Excel's own quirk: `InCellDropdown = False`
                            // writes `showDropDown="1"`.
                            hide_dropdown: flag(b"showDropDown"),
                            show_input: flag(b"showInputMessage"),
                            show_error: flag(b"showErrorMessage"),
                            prompt_title: attr(&element, b"promptTitle"),
                            prompt: attr(&element, b"prompt"),
                            error_title: attr(&element, b"errorTitle"),
                            error: attr(&element, b"error"),
                        });
                    }
                    b"formula1" if validation.is_some() => formula_slot = Some(1),
                    b"formula2" if validation.is_some() => formula_slot = Some(2),
                    _ => {}
                }
            }
            Ok(Event::End(element)) => {
                match element.local_name().as_ref() {
                    b"filterColumn" => filter_col = None,
                    b"rowBreaks" => in_row_breaks = false,
                    b"colBreaks" => in_col_breaks = false,
                    b"v" => in_cell_value = false,
                    b"is" => in_cell_text = false,
                    b"c" => {
                        rich_cell = None;
                        // A cell only widens the autofilter's range when it
                        // holds something; the style alone does not count.
                        if cell_start && cell_value_seen {
                            if let Some((row, col)) = cell_place {
                                let span = filled_rows.entry(row).or_insert((col, col));
                                span.0 = span.0.min(col);
                                span.1 = span.1.max(col);
                            }
                        }
                        // The formula is kept whether or not the file shipped a
                        // value beside it: a workbook that recalculates on load
                        // carries cached values known to be out of date, and
                        // `cells` decides which of the two to show.
                        let formula = cell_formula.take().map(|text| text.trim().to_owned());
                        if let (Some(place), Some(formula)) = (cell_place, formula.filter(|text| !text.is_empty())) {
                            if let Some(si) = cell_shared_si.take() {
                                shared_formulas.insert(si, (place, formula.clone()));
                            }
                            layout.formulas.insert(place, formula);
                        } else if let (Some(place), Some(si)) = (cell_place, cell_shared_si.take()) {
                            shared_siblings.push((place, si));
                        }
                        cell_place = None;
                        cell_start = false;
                        cell_value_seen = false;
                        in_cell_formula = false;
                    }
                    b"f" => in_cell_formula = false,
                    b"formula1" | b"formula2" => {
                        // The text arrives in pieces when the file escapes its
                        // characters as entity references, so it is trimmed
                        // once, here, rather than per fragment.
                        if let Some(rule) = validation.as_mut() {
                            let slot = if formula_slot == Some(1) {
                                &mut rule.formula1
                            } else {
                                &mut rule.formula2
                            };
                            let trimmed = slot.as_deref().map(str::trim).unwrap_or("");
                            *slot = (!trimmed.is_empty()).then(|| trimmed.to_owned());
                        }
                        formula_slot = None;
                    }
                    b"dataValidation" => {
                        if let Some(rule) = validation.take() {
                            layout.validations.push(rule);
                        }
                    }
                    b"customSheetViews" | b"extLst" => borrowed_filters = borrowed_filters.saturating_sub(1),
                    _ => {}
                }
            }
            // A formula's text, which the file may split into entity-escaped
            // pieces the same way it splits a validation's.
            Ok(Event::Text(text)) if in_cell_formula => {
                if let (Some(slot), Ok(content)) = (cell_formula.as_mut(), text.xml_content(XmlVersion::default())) {
                    slot.push_str(&content);
                }
            }
            // `&` between two references arrives as its own event: without this
            // the formula is stored with the concatenations missing, and what
            // is left cannot be parsed at all.
            Ok(Event::GeneralRef(reference)) if in_cell_formula => {
                if let (Some(slot), Some(ch)) = (cell_formula.as_mut(), entity_text(&reference)) {
                    slot.push(ch);
                }
            }
            Ok(Event::Text(text)) if in_cell_value => {
                if let (Some((row, col)), Ok(value)) = (rich_cell, text.xml_content(XmlVersion::default())) {
                    if let Some(Some(runs)) = value.trim().parse::<usize>().ok().and_then(|index| rich.get(index)) {
                        layout.rich_cells.push(RichCell {
                            row,
                            col,
                            runs: runs.clone(),
                        });
                    }
                }
                in_cell_value = false;
            }
            // An inline string's text is its cell's content.
            Ok(Event::Text(_)) if in_cell_text => cell_value_seen = true,
            Ok(Event::Text(text)) if formula_slot.is_some() => {
                if let (Some(rule), Ok(content)) = (validation.as_mut(), text.xml_content(XmlVersion::default())) {
                    let slot = if formula_slot == Some(1) {
                        &mut rule.formula1
                    } else {
                        &mut rule.formula2
                    };
                    slot.get_or_insert_with(String::new).push_str(&content);
                }
            }
            // A character the file writes as an entity (`&#23550;`) arrives as
            // its own event: without this the list of values breaks at the
            // first such character and the rule reads as next to empty.
            Ok(Event::GeneralRef(reference)) if formula_slot.is_some() => {
                if let (Some(rule), Some(ch)) = (validation.as_mut(), entity_text(&reference)) {
                    let slot = if formula_slot == Some(1) {
                        &mut rule.formula1
                    } else {
                        &mut rule.formula2
                    };
                    slot.get_or_insert_with(String::new).push(ch);
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(e.to_string()),
            _ => {}
        }
    }

    // Fill each shared formula's run: the text is written once, on the run's
    // first cell, and every cell that names the run moves with its references
    // the way Excel filled the rest of the run in.
    for (place, si) in shared_siblings {
        let Some(((from_row, from_col), text)) = shared_formulas.get(&si) else {
            continue;
        };
        if (*from_row, *from_col) == place {
            continue;
        }
        if let Some(shifted) = shift_formula(text, (*from_row, *from_col), place) {
            layout.formulas.entry(place).or_insert(shifted);
        }
    }

    // `baseColWidth` is what Excel writes for an untouched sheet, and it is the
    // width every undeclared column really has — falling back to something
    // wider would silently disagree with Excel.
    layout.default_col_width_chars = declared_default_col
        .or(base_col_width)
        .unwrap_or(STOCK_COL_WIDTH_CHARS)
        .max(1.0);
    layout.default_row_height_px = points_to_px(declared_default_row.unwrap_or(STOCK_ROW_HEIGHT_PT).max(1.0));

    layout.rows = extent_rows.min(MAX_SHEET_ROWS);
    layout.cols = extent_cols.min(MAX_SHEET_COLS);
    // A file writes its rows in order, but nothing makes it, and the payload is
    // compared byte for byte when a change is checked.
    layout.hidden_rows.sort_unstable();
    layout.hidden_cols.sort_unstable();

    if !outline_rows.is_empty() || !outline_cols.is_empty() {
        outline_rows.sort_by_key(|entry| entry.row);
        outline_cols.sort_by_key(|entry| entry.from);
        layout.outline = Some(Outline {
            rows: outline_rows,
            cols: outline_cols,
            summary_below: outline_summary_below,
            summary_right: outline_summary_right,
        });
    }

    // The last row is ended by the end of the sheet rather than by a `<row>`.
    collect_runs(&mut layout, pending_row, &mut pending);

    // Excel stores an autofilter's anchor, not its extent: the reference is
    // often the header row alone (`O4:ET4`) with the table below it, and what
    // the filter really covers is worked out when the file is opened. Leaving
    // it at one row made the drop-down count nothing and the filter hide
    // nothing.
    if let Some(filter) = layout.auto_filter.as_mut() {
        filter.rows = filter_rows(&filled_rows, filter);
        // Excel's used range grows with the filter it opens: a stored header
        // row alone still shades and jumps to the table below.
        layout.rows = layout.rows.max(filter.row + filter.rows);
    }

    // The workbook's first font entry is the "Normal" style, so it is what
    // every unstyled cell inherits.
    if let Some(normal) = styles.fonts.first() {
        layout.font_family = normal.name.clone();
        if let Some(size) = normal.size_pt {
            layout.font_size_px = points_to_font_px(size.max(1.0));
        }
    }

    Ok(layout)
}

/// Parses an A1 range such as `A1:C1` or a single cell such as `B7`.
pub fn parse_range(reference: &str) -> Option<MergeRect> {
    let (start, end) = reference.split_once(':').unwrap_or((reference, reference));
    let (row1, col1) = parse_cell(start)?;
    let (row2, col2) = parse_cell(end)?;
    if row2 < row1 || col2 < col1 {
        return None;
    }
    Some(MergeRect {
        row: row1,
        col: col1,
        rows: row2 - row1 + 1,
        cols: col2 - col1 + 1,
    })
}

/// Parses `B7` into zero-based `(row, col)`, tolerating `$` anchors.
pub fn parse_cell(reference: &str) -> Option<(u32, u32)> {
    let mut col = 0u32;
    let mut digits = String::new();
    for ch in reference.chars() {
        match ch {
            '$' => {}
            'A'..='Z' | 'a'..='z' => {
                if !digits.is_empty() {
                    return None;
                }
                col = col * 26 + (ch.to_ascii_uppercase() as u32 - 'A' as u32 + 1);
            }
            '0'..='9' => digits.push(ch),
            _ => return None,
        }
    }
    let row: u32 = digits.parse().ok()?;
    if row == 0 || col == 0 {
        return None;
    }
    Some((row - 1, col - 1))
}

pub fn read_entry<R: Read + Seek>(zip: &mut ZipArchive<R>, name: &str) -> Result<String, String> {
    let mut entry = zip.by_name(name).map_err(|e| format!("{name}: {e}"))?;
    let mut out = String::new();
    entry.read_to_string(&mut out).map_err(|e| e.to_string())?;
    Ok(out)
}

/// Moves a shared formula from the cell that states it to one that only names
/// it, the way Excel fills the run: a reference without a `$` follows the
/// move, a `$` pins its row or column, and anything inside a string literal or
/// a quoted sheet name is text rather than a reference.
pub fn shift_formula(text: &str, from: (u32, u32), to: (u32, u32)) -> Option<String> {
    let down = i64::from(to.0) - i64::from(from.0);
    let right = i64::from(to.1) - i64::from(from.1);
    if down == 0 && right == 0 {
        return Some(text.to_owned());
    }
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::with_capacity(text.len() + 8);
    let mut index = 0;
    while index < chars.len() {
        let ch = chars[index];
        // A string or a quoted sheet name runs to its closing quote; a doubled
        // quote inside it is an escaped one rather than the end.
        if ch == '"' || ch == '\'' {
            out.push(ch);
            index += 1;
            while index < chars.len() {
                let inside = chars[index];
                out.push(inside);
                index += 1;
                if inside == ch {
                    if chars.get(index) == Some(&ch) {
                        out.push(ch);
                        index += 1;
                    } else {
                        break;
                    }
                }
            }
            continue;
        }
        if let Some((end, reference)) = shifted_reference(&chars, index, down, right) {
            out.push_str(&reference);
            index = end;
            continue;
        }
        out.push(ch);
        index += 1;
    }
    Some(out)
}

/// One `A1`/`$A$1` token starting at `start`, moved by the two offsets, as the
/// index just past it and the text to write in its place. Anything that only
/// looks like a reference — a name, a function, a sheet name before `!` — is
/// left for the caller to copy through.
pub fn shifted_reference(chars: &[char], start: usize, down: i64, right: i64) -> Option<(usize, String)> {
    let word = |ch: char| ch.is_ascii_alphanumeric() || ch == '_' || ch == '.';
    if start > 0 && word(chars[start - 1]) {
        return None;
    }
    let mut index = start;
    let col_absolute = chars.get(index) == Some(&'$');
    if col_absolute {
        index += 1;
    }
    let letters = index;
    while chars.get(index).is_some_and(|ch| ch.is_ascii_uppercase()) {
        index += 1;
        if index - letters > 3 {
            return None;
        }
    }
    if index == letters {
        return None;
    }
    let mut col = 0i64;
    for ch in &chars[letters..index] {
        col = col * 26 + i64::from(*ch as u8 - b'A' + 1);
    }
    let row_absolute = chars.get(index) == Some(&'$');
    if row_absolute {
        index += 1;
    }
    let digits = index;
    while chars.get(index).is_some_and(|ch| ch.is_ascii_digit()) {
        index += 1;
        if index - digits > 7 {
            return None;
        }
    }
    if index == digits {
        return None;
    }
    let mut row = 0i64;
    for ch in &chars[digits..index] {
        row = row * 10 + i64::from(*ch as u8 - b'0');
    }
    if !(1..=16384).contains(&col) || !(1..=1_048_576).contains(&row) {
        return None;
    }
    // A longer word is a name; `LOG10(` is a function and `A1!` a sheet name.
    if chars.get(index).is_some_and(|ch| word(*ch)) {
        return None;
    }
    let mut after = index;
    while chars.get(after) == Some(&' ') {
        after += 1;
    }
    if matches!(chars.get(after), Some('(') | Some('!')) {
        return None;
    }
    let moved_col = if col_absolute { col } else { col + right };
    let moved_row = if row_absolute { row } else { row + down };
    if !(1..=16384).contains(&moved_col) || !(1..=1_048_576).contains(&moved_row) {
        return Some((index, "#REF!".to_owned()));
    }
    let mut reference = String::new();
    if col_absolute {
        reference.push('$');
    }
    reference.push_str(&column_name(moved_col));
    if row_absolute {
        reference.push('$');
    }
    reference.push_str(&moved_row.to_string());
    Some((index, reference))
}

pub fn column_name(mut col: i64) -> String {
    let mut out = String::new();
    while col > 0 {
        let rest = (col - 1) % 26;
        out.insert(0, (b'A' + rest as u8) as char);
        col = (col - 1) / 26;
    }
    out
}

/// First attribute matching `name`, ignoring any namespace prefix.
///
/// The value is decoded from XML: a format code holding `&quot;` — which every
/// custom date format with quoted text does — would otherwise be read as those
/// six characters, and a sheet named `R&amp;D` as the text the file uses to
/// escape it.
pub fn attr(element: &BytesStart, name: &[u8]) -> Option<String> {
    element.attributes().flatten().find_map(|attribute| {
        if attribute.key.local_name().as_ref() != name {
            return None;
        }
        let raw = String::from_utf8_lossy(&attribute.value);
        Some(
            quick_xml::escape::unescape(&raw)
                .map(|value| value.into_owned())
                .unwrap_or_else(|_| raw.into_owned()),
        )
    })
}

pub fn num_attr(element: &BytesStart, name: &[u8]) -> Option<f64> {
    attr(element, name).and_then(|value| value.trim().parse::<f64>().ok())
}

/// Every `<element>` in `xml`, as lower-cased attribute name/value pairs.
pub fn scan(xml: &str, element: &[u8]) -> Vec<HashMap<String, String>> {
    let mut reader = XmlReader::from_str(xml);
    let mut out = Vec::new();
    let mut buf = Vec::new();

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                if e.local_name().as_ref() == element {
                    out.push(
                        e.attributes()
                            .flatten()
                            .map(|attribute| {
                                (
                                    String::from_utf8_lossy(attribute.key.local_name().as_ref()).to_lowercase(),
                                    String::from_utf8_lossy(&attribute.value).into_owned(),
                                )
                            })
                            .collect(),
                    );
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}
