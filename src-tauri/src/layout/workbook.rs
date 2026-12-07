use super::*;

/// Every sheet's saved view state, keyed by name. A workbook whose sheet parts
/// cannot be read simply reports nothing and opens the old way.
pub fn sheet_states(path: &str) -> HashMap<String, SheetState> {
    let mut states = HashMap::new();
    let Ok(file) = File::open(path) else {
        return states;
    };
    let Ok(mut zip) = ZipArchive::new(BufReader::new(file)) else {
        return states;
    };
    let Ok(workbook) = read_entry(&mut zip, "xl/workbook.xml") else {
        return states;
    };
    let Ok(rels) = read_entry(&mut zip, "xl/_rels/workbook.xml.rels") else {
        return states;
    };
    for element in scan(&workbook, b"sheet") {
        let Some(name) = element.get("name") else {
            continue;
        };
        let Ok(part) = sheet_part(&workbook, &rels, name) else {
            continue;
        };
        let Ok(entry) = zip.by_name(&part) else {
            continue;
        };
        let mut head = Vec::new();
        if entry.take(SHEET_HEAD_BYTES).read_to_end(&mut head).is_err() {
            continue;
        }
        states.insert(name.clone(), sheet_state(&String::from_utf8_lossy(&head)));
    }
    states
}

/// The rules, split out from the zip read so they can be tested on XML alone.
pub fn sheet_state(xml: &str) -> SheetState {
    // Only `<sheetViews>` is the sheet's own view: `<customSheetViews>` holds
    // somebody's saved views, with panes and selections of their own, and
    // letting those stand in once opened a WBS at the wrong corner (§1.5h).
    let own = xml.find("</sheetViews>").map_or(xml, |end| &xml[..end]);
    let views = scan(own, b"sheetView");
    let view_element = views.first();
    let selected = view_element
        .and_then(|view| view.get("tabselected"))
        .is_some_and(|value| value == "1" || value == "true");
    let view = view_element
        .and_then(|view| view.get("view"))
        .filter(|value| value.as_str() != "normal")
        .cloned();
    // Several `<selection>` elements appear when the window is split, one per
    // pane. Excel's own `Selection` is the active pane's, and the file says
    // which that is; without the hint the first one is the top-left pane.
    let selections = scan(own, b"selection");
    let active_pane = scan(own, b"pane")
        .first()
        .and_then(|pane| pane.get("activepane"))
        .cloned();
    let picked = active_pane
        .as_deref()
        .and_then(|pane| {
            selections
                .iter()
                .find(|selection| selection.get("pane").map(|value| value.as_str()) == Some(pane))
        })
        .or_else(|| selections.first());
    let selection = picked.and_then(|selection| {
        let active = selection.get("activecell").and_then(|cell| parse_cell(cell))?;
        let areas = selection
            .get("sqref")
            .map(|sqref| sqref.split_whitespace().filter_map(parse_range).collect())
            .unwrap_or_default();
        Some(SavedSelection {
            active: [active.0, active.1],
            areas,
        })
    });
    SheetState {
        selected,
        view,
        selection,
    }
}

pub fn hidden_sheets(path: &str) -> HashSet<String> {
    let Ok(file) = File::open(path) else {
        return HashSet::new();
    };
    let Ok(mut zip) = ZipArchive::new(BufReader::new(file)) else {
        return HashSet::new();
    };
    let Ok(workbook) = read_entry(&mut zip, "xl/workbook.xml") else {
        return HashSet::new();
    };
    hidden_in_workbook(&workbook)
}

/// The names `workbook.xml` marks as hidden. Split out from the read so the rule
/// can be tested on the XML alone.
pub fn hidden_in_workbook(xml: &str) -> HashSet<String> {
    let mut hidden = HashSet::new();
    for element in scan(xml, b"sheet") {
        let (Some(name), Some(state)) = (element.get("name"), element.get("state")) else {
            continue;
        };
        if state != "visible" {
            hidden.insert(name.clone());
        }
    }
    hidden
}

/// Every sheet's tab colour, keyed by sheet name.
///
/// Read once at open, before any layout: the tab strip draws all of them at
/// once, and the colour lives in each sheet's own part rather than in
/// `workbook.xml`. A workbook whose colour cannot be read simply has none.
/// The ten colours a workbook's palette grid is built from, in the order Excel
/// lays the grid out: the two backgrounds and two texts, then the six accents.
/// A file with no theme part (an older format, or an `.ods`) answers none, and
/// the reader falls back to the stock theme.
pub fn theme_colors(path: &str) -> Vec<String> {
    let Ok(file) = File::open(path) else {
        return Vec::new();
    };
    let Ok(mut zip) = ZipArchive::new(BufReader::new(file)) else {
        return Vec::new();
    };
    theme_slots(&read_theme(&mut zip))
        .into_iter()
        .take(10)
        .map(|color| color.unwrap_or_default())
        .collect()
}

pub fn tab_colors(path: &str) -> HashMap<String, String> {
    let mut colors = HashMap::new();
    let Ok(file) = File::open(path) else {
        return colors;
    };
    let Ok(mut zip) = ZipArchive::new(BufReader::new(file)) else {
        return colors;
    };
    let Ok(workbook) = read_entry(&mut zip, "xl/workbook.xml") else {
        return colors;
    };
    let Ok(rels) = read_entry(&mut zip, "xl/_rels/workbook.xml.rels") else {
        return colors;
    };
    let theme = theme_slots(&read_theme(&mut zip));
    let indexed = read_entry(&mut zip, "xl/styles.xml")
        .map(|xml| indexed_palette(&xml))
        .unwrap_or_default();
    let palette = Palette {
        theme: &theme,
        indexed: &indexed,
    };

    for element in scan(&workbook, b"sheet") {
        let Some(name) = element.get("name") else {
            continue;
        };
        let Ok(part) = sheet_part(&workbook, &rels, name) else {
            continue;
        };
        let Ok(entry) = zip.by_name(&part) else {
            continue;
        };
        let mut head = Vec::new();
        if entry.take(SHEET_HEAD_BYTES).read_to_end(&mut head).is_err() {
            continue;
        }
        // The byte run is a document cut off mid-element, which `scan` is
        // already happy with: it keeps what it read and stops.
        if let Some(color) = tab_color(&String::from_utf8_lossy(&head), palette) {
            colors.insert(name.clone(), color);
        }
    }
    colors
}

/// `<sheetPr><tabColor rgb="FF00B050"/></sheetPr>`, resolved the way a cell's
/// colour is: `rgb`, `theme` and `indexed` are all three in use.
pub fn tab_color(head: &str, palette: Palette) -> Option<String> {
    let mut element = BytesStart::new("color");
    for (key, value) in scan(head, b"tabColor").first()? {
        element.push_attribute((key.as_str(), value.as_str()));
    }
    color_of(&element, palette)
}

/// Every `_xlnm.Print_Area` in `workbook.xml`, keyed by the sheet it belongs to.
///
/// The sheet a name belongs to is its `localSheetId` — an index into the
/// workbook's own sheet order — and that is the sheet Excel applies it to. The
/// formula usually names that sheet as well, and in all 291 workbooks of the
/// corpus that set a print area the two agree; where they do not, the scope is
/// the one to believe. A defined name rewritten without its formula, or a sheet
/// named with a `!` in it — which the formula splits on and cannot escape —
/// are the two ways they come apart.
pub fn print_area_names(workbook: &str) -> HashMap<String, String> {
    defined_names(workbook, "_xlnm.Print_Area")
}

/// Every `<definedName>` in `workbook.xml`: the sheet it is scoped to (`None`
/// for a workbook-wide name), its name, and its formula.
pub fn defined_name_entries(workbook: &str) -> Vec<(Option<usize>, String, String)> {
    let mut out = Vec::new();
    let mut reader = XmlReader::from_str(workbook);
    let mut buf = Vec::new();
    let mut open = false;
    let mut scope: Option<usize> = None;
    let mut name = String::new();
    let mut formula = String::new();

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) if element.local_name().as_ref() == b"definedName" => {
                open = true;
                scope = attr(&element, b"localSheetId").and_then(|v| v.parse::<usize>().ok());
                name = attr(&element, b"name").unwrap_or_default();
                formula.clear();
            }
            Ok(Event::Text(text)) if open => {
                if let Ok(content) = text.xml_content(XmlVersion::default()) {
                    formula.push_str(&content);
                }
            }
            // An escaped character arrives as its own event, as it does in a
            // shared string, so the formula has to be stitched back together.
            Ok(Event::GeneralRef(reference)) if open => {
                if let Some(ch) = entity_text(&reference) {
                    formula.push(ch);
                }
            }
            Ok(Event::End(element)) if element.local_name().as_ref() == b"definedName" => {
                open = false;
                out.push((scope.take(), name.trim().to_owned(), formula.trim().to_owned()));
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

/// Every defined name called `which` in `workbook.xml`, keyed by the sheet it
/// belongs to. The scope is `localSheetId`, an index into the workbook's own
/// sheet order; a formula that names the sheet as well usually agrees with it.
pub fn defined_names(workbook: &str, which: &str) -> HashMap<String, String> {
    let sheets: Vec<String> = scan(workbook, b"sheet")
        .iter()
        .filter_map(|element| element.get("name").cloned())
        .collect();

    let mut out = HashMap::new();
    for (scope, name, formula) in defined_name_entries(workbook) {
        if name != which {
            continue;
        }
        // `<sheet>!<range>`, the sheet name quoted only when it must be — and a
        // local name may leave the sheet out altogether, since the scope
        // already says which it is.
        let (named, range) = match formula.split_once('!') {
            Some((owner, range)) => (Some(owner.trim_matches('\'')), range.trim()),
            None => (None, formula.as_str()),
        };
        let owner = scope
            .and_then(|index| sheets.get(index).cloned())
            .or_else(|| named.map(str::to_owned));
        if let Some(owner) = owner {
            out.insert(owner, range.to_owned());
        }
    }
    out
}

/// The names one sheet can see: the workbook-wide ones, plus those scoped to
/// it, which win — the order Excel resolves them in.
///
/// A data-validation list may name one of these instead of writing out a range
/// (`<formula1>対象</formula1>`, with `対象` defined as `LIST!$H$2:$H$23`),
/// which is what a sheet that keeps its choices on a hidden list does.
pub fn visible_names(workbook: &str, sheet: &str) -> HashMap<String, String> {
    let sheets: Vec<String> = scan(workbook, b"sheet")
        .iter()
        .filter_map(|element| element.get("name").cloned())
        .collect();
    let sheet_index = sheets.iter().position(|candidate| candidate == sheet);

    let mut out = HashMap::new();
    for (scope, name, formula) in defined_name_entries(workbook) {
        match scope {
            Some(owner) if Some(owner) == sheet_index => {
                out.insert(name, formula);
            }
            None => {
                out.entry(name).or_insert(formula);
            }
            _ => {}
        }
    }
    out
}

/// The sheet's `_xlnm.Print_Area`, if it has one.
pub fn print_area(workbook: &str, sheet_name: &str) -> Option<MergeRect> {
    print_area_names(workbook)
        .get(sheet_name)
        .and_then(|range| parse_range(range))
}

/// The sheet's `_xlnm.Print_Titles`: the rows and columns repeated at the top
/// and left of every printed page.
///
/// The formula lists the ranges separated by commas — `Sheet!$A:$C` for the
/// repeating columns, `Sheet!$1:$2` for the repeating rows, in either order.
pub fn print_titles(workbook: &str, sheet_name: &str) -> Option<PrintTitles> {
    let formula = defined_names(workbook, "_xlnm.Print_Titles").remove(sheet_name)?;
    let mut titles = PrintTitles { rows: None, cols: None };
    for part in formula.split(',') {
        // A local name may leave the sheet out; the scope already says which.
        let range = part.rsplit_once('!').map_or(part, |(_, tail)| tail).trim();
        match title_axis(range) {
            Some((true, first, last)) => titles.rows = Some([first, last]),
            Some((false, first, last)) => titles.cols = Some([first, last]),
            None => {}
        }
    }
    (titles.rows.is_some() || titles.cols.is_some()).then_some(titles)
}

/// A `$A:$C` or `$1:$2` range, as zero-based inclusive bounds and which axis
/// it lies on — `true` for rows.
pub fn title_axis(range: &str) -> Option<(bool, u32, u32)> {
    let (start, end) = range.split_once(':')?;
    if let (Some(first), Some(last)) = (column_index(start), column_index(end)) {
        return Some((false, first, last));
    }
    if let (Some(first), Some(last)) = (row_index(start), row_index(end)) {
        return Some((true, first, last));
    }
    None
}

pub fn column_index(text: &str) -> Option<u32> {
    let mut value = 0u32;
    for ch in text.chars() {
        match ch {
            '$' => {}
            'A'..='Z' | 'a'..='z' => value = value * 26 + (ch.to_ascii_uppercase() as u32 - 'A' as u32 + 1),
            _ => return None,
        }
    }
    (value > 0).then(|| value - 1)
}

pub fn row_index(text: &str) -> Option<u32> {
    let digits: String = text.chars().filter(|ch| *ch != '$').collect();
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    digits.parse::<u32>().ok().filter(|row| *row > 0).map(|row| row - 1)
}

/// The sheets that define a `_xlnm.Print_Area` of their own.
///
/// Read at open, alongside the tab colours, because the answer decides which
/// view the workbook opens in: Excel's Page Break Preview shades around the
/// print area and boxes it, and a workbook where nobody ever set one belongs in
/// the ordinary view rather than in a page the app guessed at.
///
/// `print_area` above cannot answer this — it falls back to the used range, so
/// by the time a layout exists *every* sheet has an area. This walks
/// `workbook.xml` itself, where the difference is still visible.
pub fn print_area_sheets(path: &str) -> HashSet<String> {
    let Ok(file) = File::open(path) else {
        return HashSet::new();
    };
    let Ok(mut zip) = ZipArchive::new(BufReader::new(file)) else {
        return HashSet::new();
    };
    let Ok(workbook) = read_entry(&mut zip, "xl/workbook.xml") else {
        return HashSet::new();
    };
    print_area_names(&workbook).into_keys().collect()
}

/// Whether Excel has to work every formula out again when it opens this
/// workbook.
///
/// `<calcPr fullCalcOnLoad="1"/>` is the generator saying its cached values
/// are not current; Excel recalculates on open, so what it shows is not what
/// the file cached.
pub fn recalculates_on_load(path: &str) -> bool {
    let Ok(file) = File::open(path) else {
        return false;
    };
    let Ok(mut zip) = ZipArchive::new(BufReader::new(file)) else {
        return false;
    };
    let Ok(workbook) = read_entry(&mut zip, "xl/workbook.xml") else {
        return false;
    };
    full_calc_on_load(&workbook)
}

pub fn full_calc_on_load(workbook: &str) -> bool {
    scan(workbook, b"calcPr").iter().any(|element| {
        element
            .get("fullcalconload")
            .is_some_and(|value| value == "1" || value == "true")
    })
}

/// Resolves a sheet name to its part inside the zip via workbook relationships.
pub fn sheet_part(workbook: &str, rels: &str, sheet_name: &str) -> Result<String, String> {
    let mut targets = HashMap::new();
    for element in scan(rels, b"Relationship") {
        if let (Some(id), Some(target)) = (element.get("id"), element.get("target")) {
            targets.insert(id.clone(), target.clone());
        }
    }

    let rid = scan(workbook, b"sheet")
        .into_iter()
        .find(|element| element.get("name").is_some_and(|n| n == sheet_name))
        .and_then(|element| element.get("id").cloned())
        .ok_or_else(|| format!("sheet not found in workbook.xml: {sheet_name}"))?;

    let target = targets
        .get(&rid)
        .ok_or_else(|| format!("no relationship {rid} for sheet {sheet_name}"))?;

    let trimmed = target.trim_start_matches('/');
    Ok(if trimmed.starts_with("xl/") {
        trimmed.to_owned()
    } else {
        format!("xl/{trimmed}")
    })
}
