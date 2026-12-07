use super::*;

/// Reads the sheet's legacy VML part: the notes on it, and the cells Excel
/// marks for them.
///
/// Notes are the only VML these documents use — the shape types a legacy form
/// control writes are not read. A note draws nothing much: a small red
/// triangle in its cell's top-right corner, which is also all that goes into
/// Excel's own picture of the range.
pub fn read_notes<R: Read + Seek>(zip: &mut ZipArchive<R>, part: &str, layout: &mut SheetLayout) {
    let Some(rel) = layout.legacy_rel.take() else {
        return;
    };
    let Some(vml_part) = part_rels(zip, part).remove(&rel) else {
        return;
    };
    let Ok(xml) = read_entry(zip, &vml_part) else {
        return;
    };
    let mut notes = parse_notes(&xml);
    // The wording is a part of its own; a note without one still gets its mark.
    if let Some(comments_part) = part_by_type(zip, part, "/comments") {
        if let Ok(comments) = read_entry(zip, &comments_part) {
            let by_cell = parse_comments(&comments);
            for note in notes.iter_mut() {
                if let Some((text, font)) = by_cell.get(&(note.row, note.col)) {
                    note.text = text.clone();
                    note.font = font.clone();
                }
            }
        }
    }
    layout.notes = notes;
}

/// Walks a VML drawing for its `<x:ClientData ObjectType="Note">` shapes. The
/// row and column are 0-based.
pub fn parse_notes(xml: &str) -> Vec<NoteCell> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut notes = Vec::new();
    let mut in_shape = false;
    let mut is_note = false;
    let mut row: Option<u32> = None;
    let mut col: Option<u32> = None;
    let mut number_slot: Option<bool> = None;
    let mut in_anchor = false;
    let mut anchor_text = String::new();

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"shape" => {
                    in_shape = true;
                    is_note = false;
                    row = None;
                    col = None;
                }
                b"ClientData" if in_shape => {
                    is_note = attr(&element, b"ObjectType").as_deref() == Some("Note");
                }
                b"Row" if in_shape => number_slot = Some(true),
                b"Column" if in_shape => number_slot = Some(false),
                b"Anchor" if in_shape => {
                    in_anchor = true;
                    anchor_text.clear();
                }
                _ => {}
            },
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"Row" | b"Column" => number_slot = None,
                b"Anchor" => in_anchor = false,
                b"shape" => {
                    if is_note {
                        if let (Some(row), Some(col)) = (row, col) {
                            notes.push(NoteCell {
                                row,
                                col,
                                text: String::new(),
                                font: None,
                                anchor: parse_anchor(&anchor_text, row, col),
                            });
                        }
                    }
                    in_shape = false;
                }
                _ => {}
            },
            Ok(Event::Text(content)) => {
                if let Some(is_row) = number_slot {
                    if let Ok(value) = content.xml_content(XmlVersion::default()) {
                        let parsed = value.trim().parse::<u32>().ok();
                        if is_row {
                            row = parsed;
                        } else {
                            col = parsed;
                        }
                    }
                } else if in_anchor {
                    if let Ok(value) = content.xml_content(XmlVersion::default()) {
                        anchor_text.push_str(&value);
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    notes
}

/// The eight anchor numbers, or a one-cell box on the note's own cell when the
/// file has none (or writes something unreadable).
pub fn parse_anchor(text: &str, row: u32, col: u32) -> [f64; 8] {
    let values: Vec<f64> = text
        .split(',')
        .filter_map(|value| value.trim().parse::<f64>().ok())
        .collect();
    if values.len() == 8 {
        let mut anchor = [0.0; 8];
        anchor.copy_from_slice(&values);
        return anchor;
    }
    [
        col as f64,
        0.0,
        row as f64,
        0.0,
        (col + 1) as f64,
        0.0,
        (row + 1) as f64,
        0.0,
    ]
}

/// `comments1.xml`: the wording of each note, by the cell it hangs on, with the
/// font its first run names.
pub fn parse_comments(xml: &str) -> HashMap<(u32, u32), (String, Option<NoteFont>)> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut out = HashMap::new();
    let mut current: Option<(u32, u32)> = None;
    let mut in_text = false;
    let mut text = String::new();
    let mut font: Option<RichFont> = None;
    let mut first_font: Option<RichFont> = None;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"comment" => {
                    current = attr(&element, b"ref").and_then(|reference| parse_cell(&reference));
                    text.clear();
                    first_font = None;
                }
                b"text" if current.is_some() => in_text = true,
                b"rPr" if in_text => font = Some(RichFont::default()),
                b"rFont" | b"sz" | b"b" | b"i" | b"u" | b"strike" | b"vertAlign" if in_text => {
                    read_run_font(&element, font.as_mut());
                }
                _ => {}
            },
            Ok(Event::Empty(element)) => match element.local_name().as_ref() {
                b"rFont" | b"sz" | b"b" | b"i" | b"u" | b"strike" | b"vertAlign" if in_text => {
                    read_run_font(&element, font.as_mut());
                }
                _ => {}
            },
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"rPr" => {
                    if first_font.is_none() {
                        first_font = font.take();
                    } else {
                        font = None;
                    }
                }
                b"text" => in_text = false,
                b"comment" => {
                    if let Some(cell) = current.take() {
                        out.insert(
                            cell,
                            (
                                text.trim().to_owned(),
                                first_font.take().map(|font| NoteFont {
                                    family: font.family,
                                    size_px: font.size_px,
                                    bold: font.bold.unwrap_or(false),
                                    italic: font.italic.unwrap_or(false),
                                }),
                            ),
                        );
                    }
                    text.clear();
                }
                _ => {}
            },
            Ok(Event::Text(content)) if in_text => {
                if let Ok(value) = content.xml_content(XmlVersion::default()) {
                    text.push_str(&value);
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
    }
    out
}
