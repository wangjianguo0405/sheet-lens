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

    // The shape pass works in pixels and cannot wait for the renderer's
    // measurement, so this is the one place left that converts — see
    // `chars_to_px` for what that costs and what it does not.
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
    let mut shapes = drawing::parse(&xml, &grid, &cache.theme, &cache.ln_widths, &cache.theme_fonts);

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
        layout.cols = layout.cols.max(shape.to_col + 1);
        layout.rows = layout.rows.max(shape.to_row + 1);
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
