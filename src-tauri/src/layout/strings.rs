use super::*;

/// The shared strings in the order the sheets index them into.
///
/// A cell that carries a shared string holds its *number*, so anything that has
/// to compare a cell's text — a conditional format's formula — needs the table
/// itself and not just the runs above.
pub fn shared_strings(xml: &str) -> Vec<String> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut out: Vec<String> = Vec::new();
    let mut in_text = false;
    let mut in_phonetic = false;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) | Ok(Event::Empty(element)) => {
                match element.local_name().as_ref() {
                    b"si" => out.push(String::new()),
                    // A phonetic reading spells the same text out again in
                    // `<t>` elements of its own and is no part of the string.
                    b"rPh" => in_phonetic = true,
                    b"t" => in_text = true,
                    _ => {}
                }
            }
            Ok(Event::Text(text)) if in_text && !in_phonetic => {
                if let (Some(slot), Ok(text)) = (out.last_mut(), text.xml_content(XmlVersion::default())) {
                    slot.push_str(&text);
                }
            }
            Ok(Event::GeneralRef(reference)) if in_text && !in_phonetic => {
                if let (Some(slot), Some(ch)) = (out.last_mut(), entity_text(&reference)) {
                    slot.push(ch);
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"t" => in_text = false,
                b"rPh" => in_phonetic = false,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

/// Records a run's colour, which is written as `<color …/>` beside the font
/// properties of its `<rPr>`.
pub fn set_run_color(element: &BytesStart, run: Option<&mut RichRun>, palette: Palette) {
    if let (Some(run), Some(color)) = (run, color_of(element, palette)) {
        run.color = Some(color);
    }
}

/// Records one property of a run's `<rPr>` — the run's own font, as distinct from
/// the cell's. Unknown names are ignored, and so is a property that arrives with
/// no `<rPr>` open.
pub fn read_run_font(element: &BytesStart, font: Option<&mut RichFont>) {
    let Some(font) = font else { return };
    match element.local_name().as_ref() {
        b"rFont" => font.family = attr(element, b"val"),
        b"sz" => {
            font.size_px = attr(element, b"val")
                .and_then(|v| v.parse::<f64>().ok())
                .map(points_to_font_px);
        }
        b"b" | b"i" | b"strike" => {
            let on = !matches!(attr(element, b"val").as_deref(), Some("0" | "false"));
            match element.local_name().as_ref() {
                b"b" => font.bold = Some(on),
                b"i" => font.italic = Some(on),
                _ => font.strike = Some(on),
            }
        }
        b"u" => {
            // The two accounting forms draw the same line, spanning the cell
            // rather than the text; they land on single and double. An explicit
            // `none` is a value of its own — a run inside an underlined cell has
            // to be able to say that it draws no line.
            font.underline = Some(match attr(element, b"val").as_deref() {
                Some("none") => "none",
                Some("double" | "doubleAccounting") => "double",
                _ => "single",
            });
        }
        b"vertAlign" => {
            font.vert_align = match attr(element, b"val").as_deref() {
                Some("superscript") => Some("superscript"),
                Some("subscript") => Some("subscript"),
                _ => None,
            }
        }
        _ => {}
    }
}

/// The shared strings that are split into runs, one slot per `<si>` in the
/// order the sheet's cells index them.
///
/// A cell shows the concatenation of its runs either way, so the text is nothing
/// new; what a run adds is formatting for part of it — how one word inside a
/// sentence comes out red, or bold, or underlined. The slots line up with
/// `shared_strings`, which is what lets a cell's `<v>` index find its own runs:
/// two cells can spell the same text with different runs, so the text alone
/// cannot identify them.
///
/// Only strings whose runs really say something are kept. A run that merely
/// restates the cell's own colour draws exactly like the plain text, and keeping
/// those would put most of the workbook in the table.
pub fn rich_strings(xml: &str, palette: Palette) -> Vec<Option<Vec<RichRun>>> {
    let mut out: Vec<Option<Vec<RichRun>>> = Vec::new();
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    let mut runs: Option<Vec<RichRun>> = None;
    let mut run: Option<RichRun> = None;
    // The `<rPr>` being read, which belongs to the run that is open.
    let mut font: Option<RichFont> = None;
    let mut in_text = false;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"si" => {
                    runs = Some(Vec::new());
                    out.push(None);
                }
                b"r" => {
                    run = Some(RichRun {
                        text: String::new(),
                        color: None,
                        font: None,
                    });
                }
                b"rPr" => font = Some(RichFont::default()),
                b"t" => in_text = true,
                b"color" => set_run_color(&element, run.as_mut(), palette),
                _ => read_run_font(&element, font.as_mut()),
            },
            // A font property and a run's colour are written as empty elements,
            // which never get a start/end pair — but `<b></b>` is the same
            // property spelled the long way, hence both arms.
            Ok(Event::Empty(element)) => match element.local_name().as_ref() {
                b"si" => out.push(None),
                b"color" => set_run_color(&element, run.as_mut(), palette),
                _ => read_run_font(&element, font.as_mut()),
            },
            // An entity arrives as its own event, so the text around it has to be
            // stitched back together here or the run loses those characters and
            // stops matching the cell it belongs to.
            Ok(Event::GeneralRef(reference)) => {
                if let (Some(run), Some(ch)) = (run.as_mut(), entity_text(&reference)) {
                    run.text.push(ch);
                }
            }
            // Only text inside a `<r>` counts; a phonetic `<rPh>` sets the same
            // flag but has no run open, so its reading is left out.
            Ok(Event::Text(text)) if in_text => {
                if let (Some(run), Ok(text)) = (run.as_mut(), text.xml_content(XmlVersion::default())) {
                    run.text.push_str(&text);
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"t" => in_text = false,
                b"rPr" => {
                    if let (Some(run), Some(font)) = (run.as_mut(), font.take()) {
                        run.font = (!font.is_empty()).then_some(font);
                    }
                }
                b"r" => {
                    if let (Some(list), Some(run)) = (runs.as_mut(), run.take()) {
                        list.push(run);
                    }
                }
                b"si" => {
                    if let Some(list) = runs.take() {
                        if list.iter().any(|run| run.color.is_some() || run.font.is_some()) {
                            if let Some(slot) = out.last_mut() {
                                *slot = Some(list);
                            }
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

/// The runs of every cell that writes its string inline, as
/// `<c t="inlineStr"><is><r>…`.
///
/// The same formatting a shared string carries, stored on the cell instead of
/// in the workbook-wide table — Excel writes either form, and a workbook is
/// free to mix them. Without this pass those runs are dropped and the cell is
/// drawn in one colour: the text itself still arrives, because calamine reads
/// it from wherever it was written.
pub fn inline_rich_cells(xml: &str, palette: Palette) -> Vec<RichCell> {
    let mut out: Vec<RichCell> = Vec::new();
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();
    // The inline-string cell being read, while its `<is>` is open.
    let mut place: Option<(u32, u32)> = None;
    let mut inline = false;
    let mut runs: Option<Vec<RichRun>> = None;
    let mut run: Option<RichRun> = None;
    let mut font: Option<RichFont> = None;
    let mut in_text = false;

    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(element)) => match element.local_name().as_ref() {
                b"c" => {
                    let text = attr(&element, b"t").as_deref() == Some("inlineStr");
                    place = text
                        .then(|| attr(&element, b"r").and_then(|r| parse_cell(&r)))
                        .flatten();
                    inline = false;
                    runs = None;
                    run = None;
                    font = None;
                    in_text = false;
                }
                b"is" if place.is_some() => {
                    inline = true;
                    runs = Some(Vec::new());
                }
                b"r" if inline => {
                    run = Some(RichRun {
                        text: String::new(),
                        color: None,
                        font: None,
                    });
                }
                b"rPr" if inline => font = Some(RichFont::default()),
                b"t" if inline => in_text = true,
                b"color" if inline => set_run_color(&element, run.as_mut(), palette),
                _ if inline => read_run_font(&element, font.as_mut()),
                _ => {}
            },
            Ok(Event::Empty(element)) => {
                if inline {
                    match element.local_name().as_ref() {
                        b"color" => set_run_color(&element, run.as_mut(), palette),
                        _ => read_run_font(&element, font.as_mut()),
                    }
                }
            }
            // Entities arrive as their own event, exactly as they do in the
            // shared table; the text around them is stitched back together.
            Ok(Event::GeneralRef(reference)) => {
                if let (Some(run), Some(ch)) = (run.as_mut(), entity_text(&reference)) {
                    run.text.push(ch);
                }
            }
            // Only text inside a `<r>` counts; a phonetic `<rPh>` opens the same
            // flag with no run under it, so its reading is left out.
            Ok(Event::Text(text)) if in_text => {
                if let (Some(run), Ok(text)) = (run.as_mut(), text.xml_content(XmlVersion::default())) {
                    run.text.push_str(&text);
                }
            }
            Ok(Event::End(element)) => match element.local_name().as_ref() {
                b"t" if inline => in_text = false,
                b"rPr" if inline => {
                    if let (Some(run), Some(font)) = (run.as_mut(), font.take()) {
                        run.font = (!font.is_empty()).then_some(font);
                    }
                }
                b"r" if inline => {
                    if let (Some(list), Some(run)) = (runs.as_mut(), run.take()) {
                        list.push(run);
                    }
                }
                b"is" if inline => {
                    inline = false;
                    // Only runs that say something; one restating the cell's
                    // own colour draws exactly like the plain text.
                    if let Some(list) = runs.take() {
                        if let Some((row, col)) = place {
                            if list.iter().any(|run| run.color.is_some() || run.font.is_some()) {
                                out.push(RichCell { row, col, runs: list });
                            }
                        }
                    }
                }
                b"c" => {
                    place = None;
                    inline = false;
                    runs = None;
                    run = None;
                    font = None;
                    in_text = false;
                }
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}
