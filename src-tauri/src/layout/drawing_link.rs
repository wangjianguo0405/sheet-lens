use super::*;

/// Reads the sheet's drawing part, if it has one, and hangs its shapes on the
/// layout.
///
/// Every failure here is silent on purpose: a sheet whose shapes cannot be read
/// still shows its cells, and the cells are the part that matters.
pub fn read_drawings<R: Read + Seek>(zip: &mut ZipArchive<R>, cache: &Cache, part: &str, layout: &mut SheetLayout) {
    let Some(rel) = layout.drawing_rel.take() else {
        return;
    };
    let Some(drawing_part) = part_rels(zip, part).remove(&rel) else {
        return;
    };
    let Ok(xml) = read_entry(zip, &drawing_part) else {
        return;
    };

    // The shapes themselves carry only what the file anchors them by; this grid
    // is used solely below to stretch the sheet's extent over them, so its
    // approximate column widths never reach anything that is drawn.
    let col_widths_px: HashMap<u32, f64> = layout
        .col_widths_chars
        .iter()
        .map(|(col, chars)| (*col, chars_to_px(*chars)))
        .collect();
    let grid = drawing::Grid::new(
        layout.cols,
        &col_widths_px,
        chars_to_px(layout.default_col_width_chars),
        layout.rows,
        &layout.row_heights_px,
        layout.default_row_height_px,
    );
    let mut shapes = drawing::parse(
        &xml,
        &cache.theme,
        &cache.ln_widths,
        &cache.theme_fonts,
        &cache.fill_styles,
    );

    // A picture names its image by relationship id; resolve them all in one read.
    let media = part_rels(zip, &drawing_part);
    for shape in &mut shapes {
        if let Some(rel) = shape.media.take() {
            shape.media = media.get(&rel).cloned();
        }
    }

    // A shape can be anchored past the used range — a brace drawn below the last
    // row, say — and Excel scrolls to it, so the grid has to reach that far too.
    for shape in &shapes {
        let (to_col, to_row) = grid.reach(&shape.anchor);
        layout.cols = layout.cols.max(to_col + 1);
        layout.rows = layout.rows.max(to_row + 1);
    }
    layout.cols = layout.cols.min(MAX_SHEET_COLS);
    layout.rows = layout.rows.min(MAX_SHEET_ROWS);
    layout.drawings = shapes;
}

/// Every relationship a part declares, as `r:id` -> the target's part name.
pub fn part_rels<R: Read + Seek>(zip: &mut ZipArchive<R>, part: &str) -> HashMap<String, String> {
    let Some((dir, base)) = part.rsplit_once('/') else {
        return HashMap::new();
    };
    let Ok(rels) = read_entry(zip, &format!("{dir}/_rels/{base}.rels")) else {
        return HashMap::new();
    };
    scan(&rels, b"Relationship")
        .into_iter()
        .filter_map(|element| {
            let id = element.get("id")?.clone();
            let target = resolve_target(dir, element.get("target")?);
            Some((id, target))
        })
        .collect()
}

/// Resolves a relationship target against the folder its part lives in, so
/// `../drawings/drawing1.xml` from `xl/worksheets` is `xl/drawings/drawing1.xml`.
pub fn resolve_target(dir: &str, target: &str) -> String {
    let mut parts: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        dir.split('/').collect()
    };
    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            ".." => {
                parts.pop();
            }
            "" | "." => {}
            other => parts.push(other),
        }
    }
    parts.join("/")
}

/// The character an entity reference stands for.
///
/// quick-xml hands `&lt;` back as its own event rather than as part of the text
/// around it, so a parser that reads only `Event::Text` drops it silently — which
/// is how `<>` inside a label came out as nothing at all, and with it every
/// coloured run keyed by that label.
pub fn entity_text(reference: &BytesRef) -> Option<char> {
    if let Ok(Some(ch)) = reference.resolve_char_ref() {
        return Some(ch);
    }
    match reference.decode().ok()?.as_ref() {
        "lt" => Some('<'),
        "gt" => Some('>'),
        "amp" => Some('&'),
        "apos" => Some('\''),
        "quot" => Some('"'),
        _ => None,
    }
}

/// Reads a sheet's `<hyperlinks>`: where each linked cell or range leads.
///
/// An in-workbook jump reaches the file two ways. Excel writes a relationship
/// whose target is `#'Sheet name'!A1` — marked `TargetMode="External"`, oddly —
/// while other writers put that reference straight on the element as
/// `location`. A relationship naming anything else (an http address, a mail
/// link, a file) is an outside target.
pub fn read_hyperlinks<R: Read + Seek>(zip: &mut ZipArchive<R>, part: &str, sheet_xml: &str) -> Vec<Hyperlink> {
    let mut out = Vec::new();
    let mut relationships: Option<HashMap<String, String>> = None;
    for element in scanned_elements(sheet_xml, b"hyperlink") {
        let Some(rect) = element.get("ref").and_then(|value| parse_range(value)) else {
            continue;
        };
        let target = match element.get("location") {
            Some(location) => match location_target(location) {
                Some(target) => target,
                None => continue,
            },
            None => {
                let rels = relationships.get_or_insert_with(|| hyperlink_rels(zip, part));
                let Some(target) = element.get("id").and_then(|id| rels.get(id)) else {
                    continue;
                };
                match target.strip_prefix('#') {
                    Some(location) => match location_target(location) {
                        Some(target) => target,
                        None => continue,
                    },
                    None if target.trim().is_empty() => continue,
                    None => HyperlinkTarget::Url {
                        url: target.trim().to_owned(),
                    },
                }
            }
        };
        out.push(Hyperlink {
            row: rect.row,
            col: rect.col,
            rows: rect.rows,
            cols: rect.cols,
            target,
        });
    }
    out
}

/// The hyperlink relationships of a sheet, `r:id` -> the raw target. Unlike
/// `part_rels`, the target is not resolved as a part path: a jump keeps its
/// `#'Sheet'!A1` spelling, and a URL its scheme.
fn hyperlink_rels<R: Read + Seek>(zip: &mut ZipArchive<R>, part: &str) -> HashMap<String, String> {
    let Some((dir, base)) = part.rsplit_once('/') else {
        return HashMap::new();
    };
    let Ok(rels) = read_entry(zip, &format!("{dir}/_rels/{base}.rels")) else {
        return HashMap::new();
    };
    scanned_elements(&rels, b"Relationship")
        .into_iter()
        .filter(|element| element.get("type").is_some_and(|kind| kind.ends_with("/hyperlink")))
        .filter_map(|element| Some((element.get("id")?.clone(), element.get("target")?.clone())))
        .collect()
}

/// `'Sheet name'!$A$4`, `Sheet1!A4` or a bare `A4` (this sheet) into its sheet
/// and top-left cell. A doubled apostrophe inside the quotes is one apostrophe,
/// as Excel writes it.
fn location_target(location: &str) -> Option<HyperlinkTarget> {
    let location = location.trim();
    let location = location.strip_prefix('#').unwrap_or(location);
    let (sheet, address) = match location.rsplit_once('!') {
        Some((sheet, address)) => {
            let name = sheet
                .strip_prefix('\'')
                .and_then(|name| name.strip_suffix('\''))
                .unwrap_or(sheet);
            (Some(name.replace("''", "'")), address)
        }
        None => (None, location),
    };
    let rect = parse_range(address.trim())?;
    Some(HyperlinkTarget::Cell {
        sheet,
        row: rect.row,
        col: rect.col,
    })
}

/// Elements with a given local name, their attributes unescaped and keyed by
/// local name — `r:id` arrives as `id`, the way `scan` reads rels.
fn scanned_elements(xml: &str, element: &[u8]) -> Vec<HashMap<String, String>> {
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
                            .with_checks(false)
                            .flatten()
                            .filter_map(|attribute| {
                                let key = String::from_utf8_lossy(attribute.key.local_name().as_ref()).to_lowercase();
                                let value = attribute
                                    .decoded_and_normalized_value(XmlVersion::default(), reader.decoder())
                                    .ok()?
                                    .into_owned();
                                Some((key, value))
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
